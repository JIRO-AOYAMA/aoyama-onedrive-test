from __future__ import annotations

import html
import mimetypes
import threading
import time
from datetime import datetime
from typing import Any
from urllib.parse import quote

import msal
import requests
import streamlit as st


APP_TITLE = "取引先カルテ OneDrive 接続テスト"
AUTHORITY = "https://login.microsoftonline.com/consumers"
GRAPH_BASE = "https://graph.microsoft.com/v1.0"
SCOPES = ["User.Read", "Files.ReadWrite"]
TEST_FOLDER = "取引先カルテ_テスト"
REQUEST_TIMEOUT = 60
AUTH_FLOW_TTL_SECONDS = 15 * 60


st.set_page_config(page_title=APP_TITLE, page_icon="☁️", layout="centered")


def read_onedrive_settings() -> tuple[str, str, str]:
    """Streamlit SecretsからOneDrive接続設定を読む。"""
    try:
        settings = st.secrets["onedrive"]
        client_id = str(settings.get("client_id", "")).strip()
        client_secret = str(settings.get("client_secret", "")).strip()
        redirect_uri = str(
            settings.get("redirect_uri", "http://localhost:8501")
        ).strip()
    except Exception:
        client_id = ""
        client_secret = ""
        redirect_uri = "http://localhost:8501"

    missing = []
    if not client_id:
        missing.append("client_id")
    if not client_secret or client_secret == "PASTE_SECRET_VALUE_HERE":
        missing.append("client_secret")
    if not redirect_uri:
        missing.append("redirect_uri")

    if missing:
        raise RuntimeError(
            ".streamlit/secrets.toml の [onedrive] に "
            + "、".join(missing)
            + " を設定してください。"
        )

    return client_id, client_secret, redirect_uri


def get_token_cache() -> msal.SerializableTokenCache:
    """認証情報をブラウザセッションごとに分離して保持する。"""
    cache = st.session_state.get("onedrive_token_cache")
    if not isinstance(cache, msal.SerializableTokenCache):
        cache = msal.SerializableTokenCache()
        st.session_state["onedrive_token_cache"] = cache
    return cache


def get_msal_app(client_id: str, client_secret: str) -> msal.ConfidentialClientApplication:
    """現在のブラウザセッション専用のMSALアプリを作る。"""
    return msal.ConfidentialClientApplication(
        client_id=client_id,
        authority=AUTHORITY,
        client_credential=client_secret,
        token_cache=get_token_cache(),
    )


@st.cache_resource(show_spinner=False)
def get_pending_auth_flow_store() -> dict[str, Any]:
    """Microsoftから戻るまでの認証フローだけをプロセス内で一時保持する。

    StreamlitのSession Stateは外部サイトへ移動すると失われるため、
    トークンではなく未完了の認証フローだけを、ランダムなstateを鍵にして保持する。
    """
    return {
        "lock": threading.RLock(),
        "flows": {},
    }


def cleanup_pending_auth_flows(store: dict[str, Any]) -> None:
    """期限切れの未完了認証フローを削除する。"""
    now = time.time()
    flows = store["flows"]
    expired = [
        state
        for state, entry in flows.items()
        if now - float(entry.get("created_at", 0)) > AUTH_FLOW_TTL_SECONDS
    ]
    for state in expired:
        flows.pop(state, None)


def save_pending_auth_flow(state: str, flow: dict[str, Any]) -> None:
    store = get_pending_auth_flow_store()
    with store["lock"]:
        cleanup_pending_auth_flows(store)
        store["flows"][state] = {
            "created_at": time.time(),
            "flow": flow,
        }


def pop_pending_auth_flow(state: str) -> dict[str, Any] | None:
    store = get_pending_auth_flow_store()
    with store["lock"]:
        cleanup_pending_auth_flows(store)
        entry = store["flows"].pop(state, None)
    if not isinstance(entry, dict):
        return None
    flow = entry.get("flow")
    return flow if isinstance(flow, dict) else None


def clear_auth_state() -> None:
    """現在のブラウザセッションのトークン情報だけを消す。"""
    st.session_state.pop("onedrive_token_cache", None)


def get_query_params() -> dict[str, str]:
    try:
        return {key: str(value) for key, value in st.query_params.items()}
    except Exception:
        legacy = st.experimental_get_query_params()
        return {
            key: str(value[0] if isinstance(value, list) and value else value)
            for key, value in legacy.items()
        }


def clear_query_params() -> None:
    try:
        st.query_params.clear()
    except Exception:
        st.experimental_set_query_params()


def start_sign_in(
    app: msal.ConfidentialClientApplication,
    redirect_uri: str,
) -> str:
    flow = app.initiate_auth_code_flow(SCOPES, redirect_uri=redirect_uri)
    if "auth_uri" not in flow or "state" not in flow:
        raise RuntimeError("MicrosoftのログインURLを作成できませんでした。")
    save_pending_auth_flow(str(flow["state"]), flow)
    return str(flow["auth_uri"])


def finish_sign_in_if_needed(
    app: msal.ConfidentialClientApplication,
) -> dict[str, Any] | None:
    params = get_query_params()
    if not params.get("code") and not params.get("error"):
        return None

    if params.get("error"):
        description = params.get("error_description") or params.get("error")
        clear_query_params()
        raise RuntimeError(f"Microsoftへのサインインが完了しませんでした：{description}")

    state = params.get("state", "")
    flow = pop_pending_auth_flow(state)
    if not flow:
        clear_query_params()
        raise RuntimeError(
            "認証の一時情報が見つかりません。ログイン開始から15分以上経過した可能性があります。もう一度サインインしてください。"
        )

    result = app.acquire_token_by_auth_code_flow(flow, params)
    clear_query_params()
    if "access_token" not in result:
        detail = result.get("error_description") or result.get("error") or "不明なエラー"
        raise RuntimeError(f"アクセストークンを取得できませんでした：{detail}")
    return result


def acquire_access_token(
    app: msal.ConfidentialClientApplication,
) -> dict[str, Any] | None:
    """キャッシュ済みアカウントから必要に応じてトークンを更新する。"""
    accounts = app.get_accounts()
    if not accounts:
        return None
    result = app.acquire_token_silent(SCOPES, account=accounts[0])
    if result and "access_token" in result:
        return result
    return None


def graph_request(
    method: str,
    path: str,
    access_token: str,
    *,
    expected: tuple[int, ...] = (200,),
    **kwargs: Any,
) -> requests.Response:
    headers = dict(kwargs.pop("headers", {}) or {})
    headers["Authorization"] = f"Bearer {access_token}"
    response = requests.request(
        method,
        f"{GRAPH_BASE}{path}",
        headers=headers,
        timeout=REQUEST_TIMEOUT,
        **kwargs,
    )
    if response.status_code not in expected:
        message = ""
        try:
            payload = response.json()
            message = str(payload.get("error", {}).get("message", "")).strip()
        except Exception:
            message = str(response.text or "").strip()
        if response.status_code == 401:
            message = message or "認証の有効期限が切れています。もう一度サインインしてください。"
        raise RuntimeError(
            f"Microsoft Graphでエラーが発生しました（{response.status_code}）"
            + (f"：{message}" if message else "")
        )
    return response


def get_profile(access_token: str) -> dict[str, Any]:
    return graph_request(
        "GET",
        "/me?$select=displayName,mail,userPrincipalName",
        access_token,
    ).json()


def get_drive(access_token: str) -> dict[str, Any]:
    return graph_request(
        "GET",
        "/me/drive?$select=id,driveType,webUrl,quota",
        access_token,
    ).json()


def get_test_folder(access_token: str) -> dict[str, Any] | None:
    encoded = quote(TEST_FOLDER, safe="")
    response = graph_request(
        "GET",
        f"/me/drive/root:/{encoded}?$select=id,name,webUrl,folder",
        access_token,
        expected=(200, 404),
    )
    if response.status_code == 404:
        return None
    return response.json()


def ensure_test_folder(access_token: str) -> dict[str, Any]:
    folder = get_test_folder(access_token)
    if folder:
        return folder

    response = graph_request(
        "POST",
        "/me/drive/root/children",
        access_token,
        expected=(200, 201),
        headers={"Content-Type": "application/json"},
        json={
            "name": TEST_FOLDER,
            "folder": {},
            "@microsoft.graph.conflictBehavior": "fail",
        },
    )
    return response.json()


def list_test_files(access_token: str) -> list[dict[str, Any]]:
    encoded = quote(TEST_FOLDER, safe="")
    response = graph_request(
        "GET",
        (
            f"/me/drive/root:/{encoded}:/children"
            "?$select=id,name,size,file,folder,lastModifiedDateTime,webUrl"
            "&$orderby=lastModifiedDateTime desc"
        ),
        access_token,
    )
    data = response.json()
    return list(data.get("value", []))


def upload_test_file(
    access_token: str,
    filename: str,
    content: bytes,
    content_type: str,
) -> dict[str, Any]:
    clean_name = filename.replace("/", "_").replace("\\", "_").strip()
    if not clean_name:
        raise RuntimeError("ファイル名が空です。")
    encoded_path = quote(f"{TEST_FOLDER}/{clean_name}", safe="/")
    response = graph_request(
        "PUT",
        f"/me/drive/root:/{encoded_path}:/content",
        access_token,
        expected=(200, 201),
        headers={"Content-Type": content_type or "application/octet-stream"},
        data=content,
    )
    return response.json()


def delete_test_file(access_token: str, item_id: str) -> None:
    safe_id = quote(item_id, safe="")
    graph_request(
        "DELETE",
        f"/me/drive/items/{safe_id}",
        access_token,
        expected=(204,),
    )


def download_file_bytes(access_token: str, item_id: str) -> bytes:
    safe_id = quote(item_id, safe="")
    response = graph_request(
        "GET",
        f"/me/drive/items/{safe_id}/content",
        access_token,
        expected=(200,),
    )
    return response.content


def human_size(value: Any) -> str:
    try:
        size = float(value or 0)
    except Exception:
        return "0 B"
    units = ["B", "KB", "MB", "GB", "TB"]
    for unit in units:
        if size < 1024 or unit == units[-1]:
            return f"{size:.0f} {unit}" if unit == "B" else f"{size:.1f} {unit}"
        size /= 1024
    return "0 B"


def format_datetime(value: Any) -> str:
    text = str(value or "").strip()
    if not text:
        return ""
    try:
        parsed = datetime.fromisoformat(text.replace("Z", "+00:00"))
        return parsed.astimezone().strftime("%Y/%m/%d %H:%M")
    except Exception:
        return text


def main() -> None:
    st.title("☁️ OneDrive 接続テスト")
    st.caption(
        "顧客カルテ本体とは別のテストです。OneDriveの「取引先カルテ_テスト」フォルダだけを使います。"
    )

    try:
        client_id, client_secret, redirect_uri = read_onedrive_settings()
    except Exception as exc:
        st.error(str(exc))
        st.code(
            "[onedrive]\n"
            'client_id = "b2dc4ee6-2862-4bd1-afac-bf2f166fd084"\n'
            'client_secret = "ここにシークレットの値を入れる"\n'
            'redirect_uri = "http://localhost:8501"'
        )
        st.stop()

    app = get_msal_app(client_id, client_secret)

    try:
        callback_result = finish_sign_in_if_needed(app)
        if callback_result:
            st.success("Microsoft Personalアカウントへのサインインが完了しました。")
    except Exception as exc:
        st.error(str(exc))

    token_result = acquire_access_token(app)
    if not token_result:
        st.info("最初にMicrosoft Personalアカウントでサインインしてください。")
        try:
            auth_url = start_sign_in(app, redirect_uri)
            st.link_button(
                "Microsoft Personalでサインイン",
                auth_url,
                use_container_width=True,
            )
        except Exception as exc:
            st.error(f"ログインを開始できませんでした：{exc}")
        st.stop()

    access_token = str(token_result["access_token"])

    try:
        profile = get_profile(access_token)
        drive = get_drive(access_token)
    except Exception as exc:
        st.error(str(exc))
        if st.button("認証情報を消してやり直す", use_container_width=True):
            clear_auth_state()
            st.rerun()
        st.stop()

    name = profile.get("displayName") or "未設定"
    account = profile.get("mail") or profile.get("userPrincipalName") or "未設定"
    st.success(f"接続中：{name}（{account}）")

    quota = drive.get("quota") or {}
    total = quota.get("total")
    used = quota.get("used")
    if total is not None:
        st.write(f"OneDrive使用量：{human_size(used)} / {human_size(total)}")

    col_a, col_b = st.columns(2)
    with col_a:
        if st.button("テストフォルダを作成・確認", use_container_width=True):
            try:
                with st.spinner("OneDriveを確認しています..."):
                    folder = ensure_test_folder(access_token)
                st.success(f"「{folder.get('name', TEST_FOLDER)}」を確認しました。")
            except Exception as exc:
                st.error(str(exc))
    with col_b:
        if st.button("一覧を更新", use_container_width=True):
            st.rerun()

    st.markdown("---")
    st.subheader("画像・PDFのアップロード")
    uploaded = st.file_uploader(
        "テストするファイルを1つ選択",
        type=["jpg", "jpeg", "png", "webp", "pdf"],
        accept_multiple_files=False,
    )
    if uploaded is not None:
        st.write(f"選択中：{uploaded.name}（{human_size(uploaded.size)}）")
        if st.button("OneDriveへアップロード", type="primary", use_container_width=True):
            try:
                ensure_test_folder(access_token)
                content_type = uploaded.type or mimetypes.guess_type(uploaded.name)[0]
                with st.spinner("アップロードしています..."):
                    item = upload_test_file(
                        access_token,
                        uploaded.name,
                        uploaded.getvalue(),
                        content_type or "application/octet-stream",
                    )
                st.success(f"アップロードしました：{item.get('name', uploaded.name)}")
                time.sleep(0.5)
                st.rerun()
            except Exception as exc:
                st.error(f"アップロードできませんでした：{exc}")

    st.markdown("---")
    st.subheader(f"{TEST_FOLDER} のファイル")
    folder: dict[str, Any] | None = None
    files: list[dict[str, Any]] = []
    try:
        folder = get_test_folder(access_token)
        if not folder:
            st.info("テストフォルダはまだありません。上のボタンから作成してください。")
        else:
            files = list_test_files(access_token)
    except Exception as exc:
        st.error(f"一覧を取得できませんでした：{exc}")

    if folder and not files:
        st.info("テストフォルダ内にファイルはありません。")

    for item in files:
        item_id = str(item.get("id", ""))
        filename = str(item.get("name", "名称未設定"))
        size_text = human_size(item.get("size"))
        modified = format_datetime(item.get("lastModifiedDateTime"))
        mime_type = str((item.get("file") or {}).get("mimeType", ""))

        with st.container(border=True):
            st.markdown(f"**{html.escape(filename)}**")
            st.caption(f"{size_text}　更新：{modified}")
            if item.get("webUrl"):
                st.link_button(
                    "OneDriveで開く",
                    str(item["webUrl"]),
                    use_container_width=True,
                )

            if mime_type.startswith("image/") and item_id:
                preview_key = f"preview_{item_id}"
                if st.button("画像を表示", key=f"show_{item_id}", use_container_width=True):
                    try:
                        with st.spinner("画像を読み込んでいます..."):
                            st.session_state[preview_key] = download_file_bytes(
                                access_token,
                                item_id,
                            )
                    except Exception as exc:
                        st.error(f"画像を表示できませんでした：{exc}")
                if isinstance(st.session_state.get(preview_key), bytes):
                    st.image(st.session_state[preview_key], caption=filename)

            confirm_key = f"delete_confirm_{item_id}"
            if st.session_state.get(confirm_key):
                st.warning(f"「{filename}」をテストフォルダから削除します。")
                delete_col, cancel_col = st.columns(2)
                with delete_col:
                    if st.button(
                        "削除する",
                        key=f"delete_yes_{item_id}",
                        type="primary",
                        use_container_width=True,
                    ):
                        try:
                            delete_test_file(access_token, item_id)
                            st.session_state.pop(confirm_key, None)
                            st.session_state.pop(preview_key, None)
                            st.success("削除しました。")
                            time.sleep(0.5)
                            st.rerun()
                        except Exception as exc:
                            st.error(f"削除できませんでした：{exc}")
                with cancel_col:
                    if st.button(
                        "キャンセル",
                        key=f"delete_no_{item_id}",
                        use_container_width=True,
                    ):
                        st.session_state.pop(confirm_key, None)
                        st.rerun()
            else:
                if st.button(
                    "このテストファイルを削除",
                    key=f"delete_{item_id}",
                    use_container_width=True,
                ):
                    st.session_state[confirm_key] = True
                    st.rerun()

    st.markdown("---")
    if st.button("このPC上の認証情報を消す", use_container_width=True):
        clear_auth_state()
        st.session_state.clear()
        clear_query_params()
        st.rerun()


if __name__ == "__main__":
    main()
