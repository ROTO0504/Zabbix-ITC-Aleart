開発環境を uv で管理しつつ、Microsoft Graph からメールを取得し raspi で GPIO を操作するプログラム

使い方（uv）

- 依存インストール: `uv sync`
- 実行（推奨）: `uv run python mail.py`

環境変数（.env をプロジェクト直下に作成）

- `APP_ID`: Azure AD Application (client) ID
- `TENANT_ID`: Azure AD Directory (tenant) ID
- `OBJECT_ID`: 任意（情報用途）
- オプション: `RUN_MODE=mac|raspi|auto`、`POLL_INTERVAL=30`、`MARK_AS_READ=1`、`OPEN_BROWSER=0/1`
  - デバッグ: `DEBUG=1` で起動時に以下を表示
    - プラットフォーム/ Python バージョン
    - 選択クラウド/Authority/Graph エンドポイント
    - トークンキャッシュ情報・アカウント件数
    - `whoami` 結果（表示名/UPN）
  - 受信トレイ未読件数と API ステータスコード
  - 認証モード（public/confidential）

機密クライアント（クライアント資格情報）で実行する場合
- Azure ポータル（Entra ID → アプリ登録）設定
  - 証明書とシークレット: クライアントシークレットを作成 または 証明書をアップロード
  - API アクセス許可 → Microsoft Graph → アプリケーションの許可
    - 読み取り: Mail.Read（既読化するなら Mail.ReadWrite）
  - 「管理者の同意」を付与
  - Exchange Online でアクセス範囲を制限（推奨）
    - セキュリティグループを作成し対象ユーザーを追加
    - PowerShell（ExchangeOnline）:
      - `Connect-ExchangeOnline`
      - `New-ApplicationAccessPolicy -AppId <APP_ID> -PolicyScopeGroupId <group@domain> -AccessRight RestrictAccess -Description "Graph mailbox access"`
      - `Test-ApplicationAccessPolicy -AppId <APP_ID> -Identity <user@domain>`
- .env 設定
  - `AUTH_MODE=confidential`
  - シークレット方式: `CLIENT_SECRET=...`
  - 証明書方式: `CLIENT_CERT_PATH=...`, `CLIENT_CERT_THUMBPRINT=...`
  - 対象ユーザー: `MAILBOX_UPN=user@example.com`
  - 注意: 機密フローでは `TENANT_ID` は特定テナント必須（`common` 等不可）

注意

- `uv run mail` はシステムの `mail` コマンド（UNIX メール）と衝突するため使用しません。
- `uv run python mail.py` を使用してください。

権限（Azure アプリ登録）

- 読み取り: Mail.Read
- 既読化も行う場合: Mail.ReadWrite
