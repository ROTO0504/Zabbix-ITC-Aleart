import json
import os
import platform
import sys
import time
import webbrowser
from pathlib import Path
from typing import Dict, List, Optional, Set, Tuple

project_root = Path(__file__).resolve().parent
try:
    from dotenv import load_dotenv
    # Load .env from project root
    env_path = project_root / ".env"
    if env_path.exists():
        load_dotenv(env_path)
except Exception:
    pass

try:
    import requests
except ImportError:
    print(
        "requests が必要です。uv で依存を追加してください: uv add requests msal python-dotenv",
        file=sys.stderr,
    )
    raise

try:
    import msal
except ImportError:
    print(
        "msal が必要です。uv で依存を追加してください: uv add msal",
        file=sys.stderr,
    )
    raise


# Graph and cloud endpoints
GRAPH_BASE = "https://graph.microsoft.com/v1.0"  # default
GRAPH_BASES = {
    "global": "https://graph.microsoft.com/v1.0",
    "public": "https://graph.microsoft.com/v1.0",
    "china": "https://microsoftgraph.chinacloudapi.cn/v1.0",
    "usgov": "https://graph.microsoft.us/v1.0",
    "germany": "https://graph.microsoft.de/v1.0",
}

AZURE_CLOUD_HOSTS = {
    "global": "login.microsoftonline.com",
    "public": "login.microsoftonline.com",
    "china": "login.partner.microsoftonline.cn",
    "usgov": "login.microsoftonline.us",
    "germany": "login.microsoftonline.de",
}


def is_macos() -> bool:
    return platform.system() == "Darwin"


def is_raspberry_pi() -> bool:
    if platform.system() != "Linux":
        return False
    try:
        model_path = Path("/sys/firmware/devicetree/base/model")
        if model_path.exists() and "Raspberry Pi" in model_path.read_text(errors="ignore"):
            return True
    except Exception:
        pass
    try:
        cpuinfo = Path("/proc/cpuinfo")
        if cpuinfo.exists():
            text = cpuinfo.read_text(errors="ignore")
            if "Raspberry Pi" in text or "BCM270" in text or "BCM271" in text:
                return True
    except Exception:
        pass
    return False


def _is_truthy(val: Optional[str]) -> bool:
    return str(val).lower() in ("1", "true", "yes", "on", "debug")


DEBUG = _is_truthy(os.getenv("DEBUG", "0"))


def dlog(msg: str) -> None:
    if DEBUG:
        print(f"[DEBUG] {msg}", file=sys.stderr)


class MailReader:
    """
    Microsoft Graph のメールを取得する簡易クライアント（MSAL デバイスコード認証）。

    必要な環境変数（.env または環境）:
      - APP_ID:     Azure AD Application (client) ID
      - TENANT_ID:  Azure AD Directory (tenant) ID
      - OBJECT_ID:  任意（情報用途）

    権限:
      - Mail.Read（読み取り）
      - 既読化する場合は Mail.ReadWrite
    """

    def __init__(
        self,
        client_id: Optional[str] = None,
        tenant_id: Optional[str] = None,
        scopes: Optional[List[str]] = None,
        cache_path: Optional[Path] = None,
    ) -> None:
        self.client_id = client_id or os.getenv("APP_ID") or os.getenv("CLIENT_ID")
        # Accept multiple env var names for tenant convenience
        self.tenant_id = (
            tenant_id
            or os.getenv("TENANT_ID")
            or os.getenv("TENANT")
            or os.getenv("TENANT_UD")  # typo compatibility
            or os.getenv("TENANT_DOMAIN")
        )
        self.object_id = os.getenv("OBJECT_ID")  # 参照用

        if not self.client_id:
            raise ValueError("APP_ID または CLIENT_ID を .env に設定してください")
        if not self.tenant_id:
            raise ValueError("TENANT_ID（または TENANT/TENANT_UD/TENANT_DOMAIN）を .env に設定してください。テスト用には 'common' も利用できます。")

        self.scopes = scopes or ["Mail.Read"]

        # Cloud selection
        cloud_key = (os.getenv("AZURE_CLOUD", "global") or "global").lower()
        self.cloud_key = cloud_key
        authority_host = AZURE_CLOUD_HOSTS.get(cloud_key, AZURE_CLOUD_HOSTS["global"])
        self.graph_base = GRAPH_BASES.get(cloud_key, GRAPH_BASES["global"])

        # Authority override / compose
        authority_override = os.getenv("AZURE_AUTHORITY")
        self.authority = authority_override or f"https://{authority_host}/{self.tenant_id}"

        # Token cache in project root
        self.cache_path = cache_path or (project_root / "msal_token_cache.bin")
        self.token_cache = msal.SerializableTokenCache()
        if self.cache_path.exists():
            try:
                self.token_cache.deserialize(self.cache_path.read_text())
            except Exception:
                pass

        # Initialize MSAL application, with optional fallback to 'common'
        def _build_app(auth: str) -> msal.PublicClientApplication:
            return msal.PublicClientApplication(
                client_id=self.client_id,
                authority=auth,
                token_cache=self.token_cache,
            )

        try:
            self.app = _build_app(self.authority)
        except ValueError as e:
            tenant_fallback = os.getenv("TENANT_FALLBACK", "1") not in ("0", "false", "False")
            if tenant_fallback and self.tenant_id not in ("common", "organizations", "consumers") and not authority_override:
                fallback_tenant = os.getenv("TENANT_FALLBACK_TO", "common")
                fb_authority = f"https://{authority_host}/{fallback_tenant}"
                print(
                    f"警告: 指定のテナントで認証設定取得に失敗しました。fallback として '{fallback_tenant}' を使用します。\n"
                    f"  元の authority: {self.authority}\n  代替 authority: {fb_authority}\n  詳細: {e}",
                    file=sys.stderr,
                )
                self.authority = fb_authority
                self.app = _build_app(self.authority)
            else:
                raise
        # Preload account cache info for debug
        try:
            self.initial_accounts = self.app.get_accounts() or []
        except Exception:
            self.initial_accounts = []
        dlog(
            "Initialized MailReader with: "
            f"cloud={self.cloud_key}, authority={self.authority}, graph={self.graph_base}, "
            f"tenant={self.tenant_id}, client={self.client_id[:4]}...{self.client_id[-4:] if self.client_id and len(self.client_id)>8 else ''}"
        )
        dlog(
            f"Token cache at {self.cache_path} exists={self.cache_path.exists()} size={self.cache_path.stat().st_size if self.cache_path.exists() else 0} bytes"
        )
        dlog(f"Accounts in cache: {len(self.initial_accounts)}")

    def _save_cache(self) -> None:
        if self.token_cache.has_state_changed:
            try:
                self.cache_path.write_text(self.token_cache.serialize())
            except Exception:
                pass

    def acquire_token(self) -> Dict[str, str]:
        account = None
        try:
            accounts = self.app.get_accounts()
            if accounts:
                account = accounts[0]
        except Exception:
            account = None

        result = None
        self.last_auth_method = None  # for debug
        if account:
            result = self.app.acquire_token_silent(self.scopes, account=account)
            if result and "access_token" in result:
                self.last_auth_method = "silent"
            elif result and "error" in result:
                # Silent returned an error payload; log and force interactive fallback
                dlog(f"Silent auth failed: {result.get('error')}: {result.get('error_description')}")
                result = None

        if not result or "access_token" not in (result or {}):
            flow = self.app.initiate_device_flow(scopes=self.scopes)
            if "user_code" not in flow:
                raise RuntimeError(f"デバイスコードフロー作成に失敗: {json.dumps(flow, ensure_ascii=False)}")
            print("Microsoft へのサインインが必要です。以下の手順で認証してください:")
            print(f"  コード: {flow['user_code']}")
            print(f"  URL : {flow['verification_uri']}")
            try:
                if is_macos() and os.getenv("OPEN_BROWSER", "1") not in ("0", "false", "False"):
                    url = flow.get("verification_uri_complete") or flow.get("verification_uri")
                    if url:
                        webbrowser.open(url)
            except Exception:
                pass
            print("認証完了を待機中…")
            result = self.app.acquire_token_by_device_flow(flow)
            self.last_auth_method = "device_code"

        if "access_token" not in result:
            raise RuntimeError(f"認証エラー: {result.get('error')}: {result.get('error_description')}")

        self._save_cache()
        dlog(f"Auth acquired via {self.last_auth_method or 'unknown'}")
        return result

    # ------------- Graph API -------------
    def _headers(self, token: str) -> Dict[str, str]:
        return {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}

    def whoami(self) -> Dict[str, Optional[str]]:
        token = self.acquire_token()["access_token"]
        url = f"{self.graph_base}/me?$select=displayName,mail,userPrincipalName"
        resp = requests.get(url, headers=self._headers(token), timeout=30)
        info: Dict[str, Optional[str]] = {
            "status": str(resp.status_code),
        }
        if resp.status_code == 200:
            data = resp.json()
            info.update(
                displayName=data.get("displayName"),
                mail=data.get("mail"),
                upn=data.get("userPrincipalName"),
            )
        else:
            info["error"] = resp.text
        return info

    def get_unread_messages(
        self,
        top: int = 5,
        include_body: bool = True,
        folder: str = "Inbox",
    ) -> List[Dict[str, object]]:
        token = self.acquire_token()["access_token"]
        select_fields = ["id", "subject", "isRead", "receivedDateTime", "from"]
        if include_body:
            select_fields += ["body", "bodyPreview"]
        select_clause = ",".join(select_fields)

        url = (
            f"{self.graph_base}/me/mailFolders/{folder}/messages"
            f"?$select={select_clause}&$filter=isRead eq false&$orderby=receivedDateTime desc&$top={top}"
        )
        resp = requests.get(url, headers=self._headers(token), timeout=30)
        if resp.status_code != 200:
            raise RuntimeError(f"Graph エラー {resp.status_code}: {resp.text}")
        return resp.json().get("value", [])

    def get_unread_count(self, folder: str = "Inbox") -> Tuple[int, int]:
        """Return (count, http_status). Uses ConsistencyLevel=eventual for $count."""
        token = self.acquire_token()["access_token"]
        url = (
            f"{self.graph_base}/me/mailFolders/{folder}/messages"
            f"?$filter=isRead eq false&$count=true&$top=1"
        )
        headers = self._headers(token).copy()
        headers["ConsistencyLevel"] = "eventual"
        resp = requests.get(url, headers=headers, timeout=30)
        if resp.status_code != 200:
            return 0, resp.status_code
        try:
            cnt = int(resp.json().get("@odata.count", 0))
        except Exception:
            cnt = 0
        return cnt, resp.status_code

    def mark_as_read(self, message_id: str) -> None:
        token = self.acquire_token()["access_token"]
        url = f"{self.graph_base}/me/messages/{message_id}"
        resp = requests.patch(url, headers=self._headers(token), json={"isRead": True}, timeout=30)
        if resp.status_code not in (200, 202):
            raise RuntimeError(f"既読化に失敗: {resp.status_code}: {resp.text}")

    # ------------- 判定ヘルパ -------------
    @staticmethod
    def _normalize_text(text: Optional[str]) -> str:
        return (text or "").lower()

    def detect_alert_status(self, subject: str, body: Optional[str] = None) -> Optional[str]:
        s = self._normalize_text(subject)
        b = self._normalize_text(body)
        warning_keys = ["警告", "アラート", "alert", "warning", "障害", "異常"]
        resolved_keys = ["解消", "復旧", "解除", "resolved", "recovered", "clear", "ok"]
        if any(k in s or k in b for k in resolved_keys):
            return "resolved"
        if any(k in s or k in b for k in warning_keys):
            return "warning"
        return None

    def get_inbox_overview(self, folder: str = "Inbox") -> Dict[str, Optional[str]]:
        """Return displayName, unreadItemCount, totalItemCount for the folder."""
        token = self.acquire_token()["access_token"]
        url = f"{self.graph_base}/me/mailFolders/{folder}?$select=displayName,unreadItemCount,totalItemCount"
        resp = requests.get(url, headers=self._headers(token), timeout=30)
        info: Dict[str, Optional[str]] = {"status": str(resp.status_code)}
        if resp.status_code == 200:
            data = resp.json()
            info.update(
                displayName=data.get("displayName"),
                unreadItemCount=str(data.get("unreadItemCount")),
                totalItemCount=str(data.get("totalItemCount")),
            )
        else:
            info["error"] = resp.text
        return info


class ConfidentialMailReader:
    """
    Microsoft Graph（機密クライアント: クライアント資格情報フロー）。
    - 対話不要。サービス/デーモン用途。
    - 権限は「アプリケーション許可」。Azure 管理者の同意が必要。
    - /me は使えないため、対象ユーザーを指定して /users/{id|upn}/... を呼び出す。
    """

    def __init__(
        self,
        client_id: Optional[str] = None,
        tenant_id: Optional[str] = None,
        client_secret: Optional[str] = None,
        cert_path: Optional[str] = None,
        cert_thumbprint: Optional[str] = None,
        target_user: Optional[str] = None,
    ) -> None:
        self.client_id = client_id or os.getenv("APP_ID") or os.getenv("CLIENT_ID")
        self.tenant_id = (
            tenant_id
            or os.getenv("TENANT_ID")
            or os.getenv("TENANT")
            or os.getenv("TENANT_DOMAIN")
        )
        self.client_secret = client_secret or os.getenv("CLIENT_SECRET")
        self.cert_path = cert_path or os.getenv("CLIENT_CERT_PATH")
        self.cert_thumbprint = cert_thumbprint or os.getenv("CLIENT_CERT_THUMBPRINT")
        self.target_user = target_user or os.getenv("MAILBOX_UPN") or os.getenv("TARGET_USER") or os.getenv("EMAIL_ACCOUNT")

        if not self.client_id:
            raise ValueError("APP_ID/CLIENT_ID を設定してください")
        if not self.tenant_id:
            raise ValueError("TENANT_ID/TENANT を設定してください（client credentials は common 不能）")

        # Cloud selection
        cloud_key = (os.getenv("AZURE_CLOUD", "global") or "global").lower()
        self.cloud_key = cloud_key
        authority_host = AZURE_CLOUD_HOSTS.get(cloud_key, AZURE_CLOUD_HOSTS["global"])
        self.graph_base = GRAPH_BASES.get(cloud_key, GRAPH_BASES["global"])
        authority_override = os.getenv("AZURE_AUTHORITY")
        self.authority = authority_override or f"https://{authority_host}/{self.tenant_id}"

        # Scopes for client credentials flow must be .default
        self.scopes = ["https://graph.microsoft.com/.default"]

        # Build credential
        credential: object
        if self.client_secret:
            credential = self.client_secret
        elif self.cert_path and self.cert_thumbprint:
            key = Path(self.cert_path).read_text()
            credential = {"private_key": key, "thumbprint": self.cert_thumbprint}
        else:
            raise ValueError("CLIENT_SECRET または CLIENT_CERT_PATH/CLIENT_CERT_THUMBPRINT を設定してください")

        self.app = msal.ConfidentialClientApplication(
            client_id=self.client_id,
            authority=self.authority,
            client_credential=credential,
        )
        dlog(
            "Initialized ConfidentialMailReader with: "
            f"cloud={self.cloud_key}, authority={self.authority}, graph={self.graph_base}, tenant={self.tenant_id}, "
            f"auth={'secret' if self.client_secret else 'certificate'} target={self.target_user}"
        )

    def _headers(self, token: str) -> Dict[str, str]:
        return {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}

    def acquire_token(self) -> Dict[str, str]:
        result = self.app.acquire_token_for_client(scopes=self.scopes)
        if "access_token" not in result:
            raise RuntimeError(f"認証エラー(client credentials): {result.get('error')}: {result.get('error_description')}")
        dlog("Auth acquired via client_credentials")
        return result

    def whoami(self) -> Dict[str, Optional[str]]:
        token = self.acquire_token()["access_token"]
        info: Dict[str, Optional[str]] = {}
        if self.target_user:
            url = f"{self.graph_base}/users/{self.target_user}?$select=displayName,mail,userPrincipalName"
            resp = requests.get(url, headers=self._headers(token), timeout=30)
            info["status"] = str(resp.status_code)
            if resp.status_code == 200:
                data = resp.json()
                info.update(
                    displayName=data.get("displayName"),
                    mail=data.get("mail"),
                    upn=data.get("userPrincipalName"),
                )
            else:
                info["error"] = resp.text
        else:
            url = f"{self.graph_base}/organization?$select=displayName,id"
            resp = requests.get(url, headers=self._headers(token), timeout=30)
            info["status"] = str(resp.status_code)
            if resp.status_code == 200:
                orgs = resp.json().get("value", [])
                if orgs:
                    info.update(displayName=orgs[0].get("displayName"), upn=orgs[0].get("id"))
            else:
                info["error"] = resp.text
        return info

    def _require_target(self) -> str:
        if not self.target_user:
            raise ValueError("MAILBOX_UPN（対象メールボックスの UPN またはメールアドレス）を .env に設定してください")
        return self.target_user

    def get_unread_messages(
        self,
        top: int = 5,
        include_body: bool = True,
        folder: str = "Inbox",
    ) -> List[Dict[str, object]]:
        token = self.acquire_token()["access_token"]
        user = self._require_target()
        select_fields = ["id", "subject", "isRead", "receivedDateTime", "from"]
        if include_body:
            select_fields += ["body", "bodyPreview"]
        select_clause = ",".join(select_fields)
        url = (
            f"{self.graph_base}/users/{user}/mailFolders/{folder}/messages"
            f"?$select={select_clause}&$filter=isRead eq false&$orderby=receivedDateTime desc&$top={top}"
        )
        resp = requests.get(url, headers=self._headers(token), timeout=30)
        if resp.status_code != 200:
            raise RuntimeError(f"Graph エラー {resp.status_code}: {resp.text}")
        return resp.json().get("value", [])

    def get_unread_count(self, folder: str = "Inbox") -> Tuple[int, int]:
        token = self.acquire_token()["access_token"]
        user = self._require_target()
        url = (
            f"{self.graph_base}/users/{user}/mailFolders/{folder}/messages"
            f"?$filter=isRead eq false&$count=true&$top=1"
        )
        headers = self._headers(token).copy()
        headers["ConsistencyLevel"] = "eventual"
        resp = requests.get(url, headers=headers, timeout=30)
        if resp.status_code != 200:
            return 0, resp.status_code
        try:
            cnt = int(resp.json().get("@odata.count", 0))
        except Exception:
            cnt = 0
        return cnt, resp.status_code

    def mark_as_read(self, message_id: str) -> None:
        token = self.acquire_token()["access_token"]
        user = self._require_target()
        url = f"{self.graph_base}/users/{user}/messages/{message_id}"
        resp = requests.patch(url, headers=self._headers(token), json={"isRead": True}, timeout=30)
        if resp.status_code not in (200, 202):
            raise RuntimeError(f"既読化に失敗: {resp.status_code}: {resp.text}")

    def get_inbox_overview(self, folder: str = "Inbox") -> Dict[str, Optional[str]]:
        token = self.acquire_token()["access_token"]
        user = self._require_target()
        url = f"{self.graph_base}/users/{user}/mailFolders/{folder}?$select=displayName,unreadItemCount,totalItemCount"
        resp = requests.get(url, headers=self._headers(token), timeout=30)
        info: Dict[str, Optional[str]] = {"status": str(resp.status_code)}
        if resp.status_code == 200:
            data = resp.json()
            info.update(
                displayName=data.get("displayName"),
                unreadItemCount=str(data.get("unreadItemCount")),
                totalItemCount=str(data.get("totalItemCount")),
            )
        else:
            info["error"] = resp.text
        return info

    # ---- 判定ロジック（公開クライアントと揃える） ----
    @staticmethod
    def _normalize_text(text: Optional[str]) -> str:
        return (text or "").lower()

    def detect_alert_status(self, subject: str, body: Optional[str] = None) -> Optional[str]:
        s = self._normalize_text(subject)
        b = self._normalize_text(body)
        warning_keys = ["警告", "アラート", "alert", "warning", "障害", "異常"]
        resolved_keys = ["解消", "復旧", "解除", "resolved", "recovered", "clear", "ok"]
        if any(k in s or k in b for k in resolved_keys):
            return "resolved"
        if any(k in s or k in b for k in warning_keys):
            return "warning"
        return None


def _print_messages(messages: List[Dict[str, object]], reader: MailReader) -> None:
    if not messages:
        print("未読メールはありません。")
        return
    for m in messages:
        subject = (m.get("subject") or "").strip()
        body_content = (m.get("body") or {}).get("content") if isinstance(m.get("body"), dict) else None
        status = reader.detect_alert_status(subject, body_content)
        sender = ((m.get("from") or {}).get("emailAddress", {}) or {}).get("address", "?")
        print("- id:", m.get("id"))
        print("  from:", sender)
        print("  received:", m.get("receivedDateTime"))
        print("  subject:", subject)
        print("  status:", status)
        preview = (m.get("bodyPreview") or "").strip().replace("\n", " ")
        if preview:
            print("  preview:", preview[:140])
        print()


def main() -> int:
    mark_read = os.getenv("MARK_AS_READ", "0") in ("1", "true", "True")

    # Select auth mode: public (device code) vs confidential (client credentials)
    auth_mode = (os.getenv("AUTH_MODE", "auto") or "auto").lower()
    use_conf = False
    if auth_mode == "confidential":
        use_conf = True
    elif auth_mode == "public":
        use_conf = False
    else:  # auto
        use_conf = bool(os.getenv("CLIENT_SECRET") or os.getenv("CLIENT_CERT_PATH"))

    if use_conf:
        reader = ConfidentialMailReader()
        dlog("Auth mode=confidential (client credentials)")
    else:
        scopes = ["Mail.ReadWrite"] if mark_read else ["Mail.Read"]
        reader = MailReader(scopes=scopes)
        dlog("Auth mode=public (device code)")

    run_mode = (os.getenv("RUN_MODE", "auto") or "auto").lower()
    if run_mode not in ("auto", "mac", "raspi"):
        run_mode = "auto"
    if run_mode == "auto":
        on_mac = is_macos()
        on_pi = is_raspberry_pi()
    else:
        on_mac = run_mode == "mac"
        on_pi = run_mode == "raspi"

    poll_interval = int(os.getenv("POLL_INTERVAL", "30") or 30)
    seen_ids: Set[str] = set()

    if DEBUG:
        dlog(
            f"Platform={platform.system()} Python={platform.python_version()} "
            f"mode={'raspi' if (run_mode=='raspi' or (run_mode=='auto' and is_raspberry_pi())) else 'mac/other'}"
        )
        try:
            info = reader.whoami()
            dn = info.get("displayName")
            upn = info.get("mail") or info.get("upn")
            dlog(f"WhoAmI status={info.get('status')} user={dn} <{upn}>")
        except Exception as e:
            dlog(f"WhoAmI error: {e}")
        try:
            cnt, status = reader.get_unread_count()
            dlog(f"Unread count (Inbox)={cnt} http={status}")
        except Exception as e:
            dlog(f"Count error: {e}")

    # Info-only mode: print mailbox overview and exit
    action = (os.getenv("ACTION", "run") or "run").lower()
    if action == "info":
        overview = {}
        try:
            overview["whoami"] = reader.whoami()
        except Exception as e:
            overview["whoami_error"] = str(e)
        try:
            overview["inbox"] = reader.get_inbox_overview()
        except Exception as e:
            overview["inbox_error"] = str(e)
        try:
            cnt, status = reader.get_unread_count()
            overview["unread_count"] = {"count": cnt, "http": status}
        except Exception as e:
            overview["count_error"] = str(e)
        print(json.dumps(overview, ensure_ascii=False, indent=2))
        return 0

    def process_once() -> int:
        try:
            messages = reader.get_unread_messages(top=10, include_body=True)
        except Exception as e:
            print(f"取得エラー: {e}", file=sys.stderr)
            return 1

        if on_pi and not mark_read:
            new_messages = [m for m in messages if m.get("id") not in seen_ids]
        else:
            new_messages = messages
        if DEBUG:
            dlog(f"Fetched {len(messages)} messages, new={len(new_messages)}")
        _print_messages(new_messages, reader)

        if mark_read:
            for m in new_messages:
                try:
                    mid = m.get("id")
                    if mid:
                        reader.mark_as_read(mid)
                        seen_ids.discard(mid)
                except Exception as e:
                    print(f"既読化失敗: {e}", file=sys.stderr)
        else:
            for m in new_messages:
                mid = m.get("id")
                if mid:
                    seen_ids.add(mid)
        return 0

    if on_pi:
        print(f"Raspberry Pi モードで実行中。{poll_interval}秒ごとにポーリングします…")
        try:
            while True:
                process_once()
                time.sleep(poll_interval)
        except KeyboardInterrupt:
            print("停止しました。")
            return 0
    else:
        print("単発テストモードで実行（macOS/その他）。")
        return process_once()


if __name__ == "__main__":
    sys.exit(main())
