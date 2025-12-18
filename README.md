# VB6 簡易 WMS サンプル — プロジェクトひな形

このフォルダ一式を保存し、`WmsSample.vbp` を VB6 で開いてください。`Sub Main` → `frmLogin` → `frmMain` が起動します。

- 既定ログイン: ユーザーID: `admin` / パスワード: `password`
- ログ出力: `logs/app_YYYYMMDD.log`

## 構成

- `modMain.bas`: エントリポイント、アプリ初期化・ログイン制御
- `modUtil.bas`: 共通ユーティリティ（AppPath, EnsureDir など）
- `clsLogger.cls`: 簡易ロガー（テキストファイル）
- `clsDb.cls`: ADO 遅延バインディング接続ラッパ（接続文字列は未設定）
- `clsAuth.cls`: 簡易認証（固定ユーザー、後で DB 化）
- `clsSeq.cls`: 日付連番（簡易、ファイルベース）
- `frmLogin.frm`: ログイン画面（モーダル）
- `frmMain.frm`: メインメニュー（各機能は未実装）

## 次のステップ

1. DB（Access .mdb）を作成し、接続文字列を設定
   - `clsDb.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source={App.Path}\db\wms.mdb;Persist Security Info=False"`
2. 認証を Users テーブル連携へ置換（`clsAuth`）
3. 各機能フォーム（商品/ロケ/在庫照会/入庫/出庫/棚卸）を追加
4. 例外時のトランザクション Rollback とログ整備
5. 帳票（DataReport）連携

> 参考: 仕様書 `vb6-wms-simple-spec.md` の「15. モジュール構成」「16. DB 接続仕様」「17. ユースケース」を順に実装するとスムーズです。