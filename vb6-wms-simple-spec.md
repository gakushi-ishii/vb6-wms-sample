# 簡易 倉庫管理システム（WMS）仕様書（VB6 サンプル）

版数: 1.0  
作成日: 2025-12-18  
作成者: gakushi-ishii

---

## 1. 目的・概要

- 目的: Visual Basic 6.0（以下 VB6）で動作する「簡易的」な倉庫管理システムのサンプル実装に向けた仕様を定義する。最小限の入庫・出庫・在庫照会・棚卸を通して、WMS の基本プロセス・画面・データ構造・帳票の雛形を示す。
- スコープ（最小機能）
  - 認証（簡易ログイン）
  - マスタ管理（商品、ロケーション）
  - 在庫照会（商品別・ロケーション別）
  - 入庫登録（予定なしの即時入庫）
  - 出庫指示・出庫実績（単純先入先出、引当＝実績同時）
  - 棚卸（カウント入力 → 差異反映）
  - 帳票（出庫ピッキングリスト、入庫伝票） ※VB6 DataReport を想定
  - CSV 取込/出力（任意）※簡易連携
- 非スコープ（将来拡張）
  - WMS と ERP 双方向連携、WCS/ハンディターミナル（RF）、ASN/出荷計画、波動ピッキング、補充最適化 等

---

## 2. 用語

- 商品（Product）: SKU。商品コード、名称、単位等で識別
- ロケーション（Location）: 倉庫内の保管場所（棚/列/段）
- 在庫（Stock）: 商品×ロケーション×ロットの数量
- 入庫（Inbound）: 在庫増
- 出庫（Outbound）: 在庫減
- 棚卸（Inventory Count）: 実在庫確認と差異調整

---

## 3. システム構成

- クライアント: Windows 32bit（Windows 7/10 32bit）上の VB6 ネイティブアプリ
- データベース: Microsoft Access（.mdb、Jet 4.0）を既定。任意で SQL Server へ置換可能
- データアクセス: ADO 2.8（MSDAOSP/Jet OLE DB 4.0）。簡易用途では DAO 3.6 も可（本仕様は ADO 前提）
- 帳票: VB6 DataEnvironment + DataReport、または MSFlexGrid の印刷
- 外部 I/F: CSV 入出力（SJIS/CP932）

---

## 4. 開発環境・依存

- Microsoft Visual Basic 6.0 SP6
- Microsoft Data Access Components（MDAC）2.8
- Microsoft Jet OLE DB 4.0 Provider
- 主要 OCX
  - MSComctlLib（ListView/TreeView）
  - MSFlexGridLib（在庫一覧）
  - Microsoft DataReport
- コードページ: CP932（Shift_JIS）。Unicode 制約あり

---

## 5. 画面一覧

1. ログイン（frmLogin）
2. メインメニュー（frmMain）
3. 商品マスタ（frmProduct）
4. ロケーションマスタ（frmLocation）
5. 在庫照会（frmStockInquiry）
6. 入庫登録（frmInbound）
7. 出庫登録（frmOutbound）※簡易引当＝実績
8. 棚卸（frmInventoryCount）
9. 設定（接続、CSV パス等）（frmSettings）※任意

---

## 6. 画面仕様（概要）

### 6.1 ログイン（frmLogin）
- 項目: ユーザーID（txtUserId）、パスワード（txtPassword）、ログイン（cmdLogin）
- 検証: Users 表照合（有効フラグ、ロックアウト回数）
- 成功で frmMain へ遷移。失敗3回でアプリ終了（簡易）

### 6.2 メイン（frmMain）
- メニュー/ボタン: 商品マスタ、ロケーションマスタ、在庫照会、入庫登録、出庫登録、棚卸、帳票（ピッキング/入庫伝票）、終了
- ステータスバー: 接続先 DB、ログインユーザー

### 6.3 商品マスタ（frmProduct）
- 検索: 商品コード/名称（部分一致）
- 一覧: MSFlexGrid（コード、名称、単位、有効）
- 編集: 新規/修正/削除、重複コード不可
- 入力: ProductCode、ProductName、Uom、IsActive

### 6.4 ロケーションマスタ（frmLocation）
- 検索: ロケーションコード/名称
- 一覧: コード、名称、ゾーン、棚/列/段、容量（任意）
- 編集: 新規/修正/削除、重複コード不可

### 6.5 在庫照会（frmStockInquiry）
- 条件: 商品コード、ロケーション、ロット、在庫>0 のみ
- 一覧: 商品、ロケ、ロット、期限、在庫数量
- CSV 出力: 現在表示分を出力

### 6.6 入庫登録（frmInbound）
- ヘッダ: 取引日（dtpInboundDate=既定:当日）、伝票番号（自動採番）、備考
- 明細グリッド: 商品、ロケーション、ロット、期限、数量
- 検証: 商品/ロケ存在、数量>0
- 登録: 在庫新規/加算、履歴保存（InboundHeaders/Lines、Stocks）

### 6.7 出庫登録（frmOutbound）
- ヘッダ: 取引日、伝票番号（自動）、出荷先（任意文字列）
- 明細: 商品、必要数量 → 先入先出（賞味期限昇順→ロット昇順→ロケコード昇順）で即時引当＝在庫減
- エラー: 引当不足時は行単位でエラー表示（登録不可）

### 6.8 棚卸（frmInventoryCount）
- 条件: 対象ロケ or 対象商品の抽出（在庫0も含む選択可）
- カウント: グリッドに実棚数量入力、差異=実棚−理論
- 確定: 差異分を調整（調整は入庫/出庫いずれかで補正行を登録）、履歴保持

---

## 7. 帳票

- 出庫ピッキングリスト（drpPickList）
  - 出庫ヘッダ単位、明細に引当されたロケ別行
  - 項目: 伝票番号、日付、出荷先、No、商品、ロケ、ロット、期限、数量
- 入庫伝票（drpInboundSlip）
  - 入庫ヘッダ単位、明細行
- レイアウト: DataEnvironment のコマンド（SQL）にバインド

---

## 8. 外部インターフェース（任意）

- 入庫 CSV 取込: inbound_YYYYMMDD.csv
  - 形式: SJIS、ヘッダ行あり
  - 項目: InboundDate,ProductCode,LocationCode,LotNo,ExpiryDate,Qty,Remark
- 出庫 CSV 出力: outbound_YYYYMMDD.csv
  - 項目: OutboundNo,OutboundDate,ProductCode,LocationCode,LotNo,ExpiryDate,Qty,ShipTo
- 在庫 CSV 出力: stock_YYYYMMDD.csv
  - 項目: ProductCode,LocationCode,LotNo,ExpiryDate,Qty

---

## 9. 権限

- 役割: Admin / Operator / Viewer
  - Admin: 全機能
  - Operator: マスタ編集・入出庫・棚卸可
  - Viewer: 照会・帳票のみ
- 画面制御: メニューの有効/無効切替

---

## 10. データ設計

### 10.1 テーブル一覧（Access .mdb 前提）

- Users(UserId PK, PasswordHash, Role, IsActive, FailedCount, LastLoginAt)
- Products(ProductId PK Auto, ProductCode UQ, ProductName, Uom, IsActive)
- Locations(LocationId PK Auto, LocationCode UQ, LocationName, Zone, Aisle, Rack, Level, Capacity, IsActive)
- Stocks(StockId PK Auto, ProductId FK, LocationId FK, LotNo, ExpiryDate, Qty)
  - UQ: (ProductId, LocationId, LotNo, ExpiryDate)
  - IDX: ProductId, LocationId, ExpiryDate
- InboundHeaders(InboundId PK Auto, InboundNo UQ, InboundDate, Remark, CreatedBy, CreatedAt)
- InboundLines(InboundLineId PK Auto, InboundId FK, LineNo, ProductId FK, LocationId FK, LotNo, ExpiryDate, Qty)
- OutboundHeaders(OutboundId PK Auto, OutboundNo UQ, OutboundDate, ShipTo, Remark, CreatedBy, CreatedAt)
- OutboundLines(OutboundLineId PK Auto, OutboundId FK, LineNo, ProductId FK, LocationId FK, LotNo, ExpiryDate, Qty)
- InventoryCounts(InventoryCountId PK Auto, CountBatchNo, CountDate, ProductId FK, LocationId FK, LotNo, ExpiryDate, TheoreticalQty, CountedQty, AdjustQty, AdjustedBy, AdjustedAt)

注意: Access は厳格な CHECK 制約が弱いため、整合性はアプリ側で担保。

### 10.2 ER（概念図）

```
Users(1) —— (N) InboundHeaders —— (N) InboundLines ——(N)-> Products
                                           |                        ^
                                           v                        |
                                         Locations <—————— Stocks ——
                                           ^                        |
                                           |                        v
Users(1) —— (N) OutboundHeaders —— (N) OutboundLines ——(N)-> Products

InventoryCounts 参照: Products, Locations, Stocks（論理）
```

### 10.3 採番仕様

- InboundNo: "I" + YYYYMMDD + 5桁連番（例 I2025121800001）
- OutboundNo: "O" + YYYYMMDD + 5桁連番
- CountBatchNo: "C" + YYYYMMDD + 4桁連番
- 連番はヘッダ保存前にトランザクション内で採番テーブル不使用の簡易実装（当日最大＋1）。Access ではテーブルロックを考慮

### 10.4 代表項目定義（抜粋）

- ProductCode: 文字(30), 必須, 一意
- LocationCode: 文字(30), 必須, 一意
- LotNo: 文字(40), 任意
- ExpiryDate: 日付, 任意（NULL 可）
- Qty: 数値(Double) 正数、0 不可（在庫は 0 許容）

---

## 11. ビジネスルール

- 在庫単位は整数/少数対応（UOM に依存しない簡易設計）
- 入庫: 対応在庫行があれば加算、なければ新規作成
- 出庫引当: ExpiryDate 昇順 → LotNo 昇順 → LocationCode 昇順、必要数量に達するまで逐次減算。足りなければ処理中止
- 棚卸: AdjustQty = CountedQty − TheoreticalQty。AdjustQty>0 は入庫、<0 は出庫として調整履歴を作成
- 物理削除は行わない（IsActive または論理削除列で管理）※マスタのみ物理削除許容は簡易可
- 同一商品・ロットの在庫は同一ロケで集約（同一キーで 1 行）

---

## 12. 例外・エラーハンドリング

- VB6 標準パターン:
  ```
  On Error GoTo ErrHandler
    ' …処理…
    Exit Sub
  ErrHandler:
    Call LogError(Err.Number, Err.Description, "モジュール名.手続名")
    MsgBox "エラーが発生しました: " & Err.Description, vbExclamation
  End Sub
  ```
- DB 例外/トランザクション:
  - Connection.BeginTrans / CommitTrans / RollbackTrans
  - DML 失敗時は Rollback、ユーザーに再試行を促す
- 入出力（CSV/印刷）失敗時はファイルパス/プリンタ設定を再確認させる

---

## 13. 非機能要件（簡易）

- 性能: 単一端末/1～2 同時ユーザー、在庫10万行未満想定
- 可用性: 単体アプリ、復旧は MDB のバックアップで対応
- ログ: テキストログ（logs\app_YYYYMMDD.log）に INFO/ERROR 出力
- セキュリティ: パスワードはハッシュ（簡易: SHA1/MD5 可、推奨は SHA256 ActiveX 利用）＋ソルト
- バックアップ: MDB の日次バックアップ。運用手順に記載
- インストール: 配布フォルダコピー＋必要 OCX/ランタイム登録（regsvr32）

---

## 14. 画面遷移

```
frmLogin → frmMain
frmMain → frmProduct / frmLocation / frmStockInquiry / frmInbound / frmOutbound / frmInventoryCount / 帳票
各閉じる → frmMain
```

---

## 15. モジュール・プロジェクト構成（提案）

- WmsSample.vbp（プロジェクト）
- 参照
  - Microsoft ActiveX Data Objects 2.8 Library
  - Microsoft Data Report Designer 6.0
  - Microsoft Data Environment Instance 1.0
- フォーム
  - frmLogin.frm
  - frmMain.frm
  - frmProduct.frm
  - frmLocation.frm
  - frmStockInquiry.frm
  - frmInbound.frm
  - frmOutbound.frm
  - frmInventoryCount.frm
  - frmSettings.frm（任意）
- クラス
  - clsDb.cls（接続/トランザクション）
  - clsRepository.cls（共通 CRUD）
  - clsStockService.cls（入出庫/引当/棚卸 ロジック）
  - clsSeq.cls（採番）
  - clsCsv.cls（CSV 入出力）
  - clsLogger.cls（ログ）
  - clsAuth.cls（認証/権限）
- モジュール
  - modMain.bas（Sub Main, 起動/終了）
  - modUtil.bas（共通関数）
- DataEnvironment
  - denWms.dsr（帳票用コマンド）
- DataReport
  - drpPickList.dsr
  - drpInboundSlip.dsr
- データ
  - db\wms.mdb
  - sql\create_tables.sql（ドキュメント用）
  - seed\seed_products.csv, seed_locations.csv

---

## 16. DB 接続仕様（ADO）

- 接続文字列（Access/Jet）
  ```
  Provider=Microsoft.Jet.OLEDB.4.0;Data Source={App.Path}\db\wms.mdb;Persist Security Info=False;Jet OLEDB:Database Password={任意};
  ```
- 例：ADO 接続・コマンド
  ```
  Dim cn As ADODB.Connection
  Set cn = New ADODB.Connection
  cn.ConnectionTimeout = 15
  cn.Open gConnectionString
  ```

---

## 17. 主要ユースケース・処理フロー（概要）

### 17.1 入庫登録
1) ヘッダ入力 → 明細行追加  
2) 登録クリック → 検証  
3) BeginTrans  
4) InboundHeaders/Lines 追加  
5) Stocks Upsert（該当キー検索→加算 or 新規）  
6) Commit → 完了メッセージ／印刷選択

### 17.2 出庫登録
1) 明細（商品＋数量）入力  
2) 引当ロジックで候補在庫取得（FIFO）  
3) 在庫不足チェック  
4) BeginTrans  
5) OutboundHeaders/Lines 追加（ロケ/ロット分割行）  
6) Stocks 減算（0 到達行は残す or 0 行削除は選択可：本サンプルは残す）  
7) Commit → 帳票印刷

### 17.3 棚卸
1) 対象抽出 → グリッドへ理論在庫表示  
2) 実棚を入力 → 差異自動計算  
3) 確定 → BeginTrans  
4) InventoryCounts 追加  
5) 差異分を Stocks に反映（入/出調整）  
6) Commit

---

## 18. 入出力レイアウト（CSV）

- 入庫取込（例）
  ```
  InboundDate,ProductCode,LocationCode,LotNo,ExpiryDate,Qty,Remark
  2025-12-18,P0001,LOC-A01,L001,2026-06-30,10,サンプル
  ```
- 出庫出力（例）
  ```
  OutboundNo,OutboundDate,ProductCode,LocationCode,LotNo,ExpiryDate,Qty,ShipTo
  O2025121800001,2025-12-18,P0001,LOC-A01,L001,2026-06-30,5,TEST-CUSTOMER
  ```

---

## 19. テスト観点（抜粋）

- 認証: 有効/無効ユーザー、パスワード誤り、ロックアウト
- マスタ: 一意制約、削除後の参照整合
- 入庫: 新規在庫作成、加算、日付/数量チェック
- 出庫: FIFO 正順、在庫不足、ロット跨ぎ分割
- 棚卸: 差異正負、0 在庫の扱い、調整履歴
- 帳票: データ連携、改ページ
- CSV: 文字コード、桁/日付形式、エラー行スキップ
- 例外: 途中失敗時の完全ロールバック

---

## 20. 運用・保守

- バックアップ: アプリ終了後に db\wms.mdb を日次退避
- ログ確認: logs\app_YYYYMMDD.log を日次監視
- データ肥大: 年次で履歴アーカイブ（ヘッダ/明細、在庫0 行の整理）
- パフォーマンス: Products/Locations/Stocks の代表列にインデックス維持

---

## 21. コーディング規約（要点）

- 命名: txt/cbo/cmd/lbl/lst/grd/chk/opt/frm/cls/mod 接頭辞
- 定数/列挙を活用、マジックナンバー禁止
- ADO: Command+Parameters を推奨（SQL 連結最小化）
- エラー処理: 各プロシージャで ErrHandler を実装
- トランザクション: 複数 DML は必ず Begin/Commit/Rollback

---

## 22. サンプルデータ（初期）

- Products: P0001「テスト商品A」, P0002「テスト商品B」
- Locations: LOC-A01, LOC-A02
- Stocks: P0001@LOC-A01 Lot L001 Exp 2026-06-30 Qty 20

---

## 23. 実装ガイド（抜粋）

- 引当 SQL（在庫候補取得）
  ```
  SELECT StockId, ProductId, LocationId, LotNo, ExpiryDate, Qty
  FROM Stocks
  WHERE ProductId = ?
    AND Qty > 0
  ORDER BY IIF(ExpiryDate IS NULL, #9999/12/31#, ExpiryDate) ASC,
           LotNo ASC,
           (SELECT LocationCode FROM Locations WHERE Locations.LocationId = Stocks.LocationId) ASC
  ```
- 在庫 Upsert 方針
  - 1) キー（ProductId, LocationId, LotNo, ExpiryDate）で検索
  - 2) 見つかれば Qty 更新、なければ Insert
- 採番
  - 当日既存最大の末尾連番＋1 を SELECT MAX(InboundNo) LIKE 'IYYYYMMDD%' で取得 → 左ゼロ埋め

---

## 24. 制約・既知の注意

- VB6/Jet は同時更新に弱い。複数端末運用時はトランザクションと短時間ロックを徹底
- Unicode 非対応のため絵文字や一部記号は不可
- DataReport は複雑帳票に不向き（将来は外部レポートツール検討）

---

## 25. 将来拡張

- 予定入庫/出庫、ASN/出荷計画連携
- 波動/ゾーンピッキング、マルチピック
- ロケ容量や保管制約の最適化、補充
- ハンディ（バーコード/RF）対応
- Lot/Expiry の厳格管理（使用期限/消費期限差異）

---

## 付録 A: 画面レイアウト（簡易）

- 在庫照会グリッド列
  - [商品コード][商品名][ロケコード][ロット][期限][在庫数量]
- 入庫明細グリッド列
  - [No][商品コード][商品名][ロケコード][ロット][期限][数量]
- 出庫明細（分割後）
  - [No][商品コード][ロケコード][ロット][期限][数量]

---

## 付録 B: サンプル SQL（ドキュメント用）

```
CREATE TABLE Products(
  ProductId AUTOINCREMENT PRIMARY KEY,
  ProductCode TEXT(30) NOT NULL,
  ProductName TEXT(100) NOT NULL,
  Uom TEXT(10),
  IsActive YESNO DEFAULT TRUE
);
CREATE UNIQUE INDEX UX_Products_Code ON Products(ProductCode);

CREATE TABLE Locations(
  LocationId AUTOINCREMENT PRIMARY KEY,
  LocationCode TEXT(30) NOT NULL,
  LocationName TEXT(100),
  Zone TEXT(20),
  Aisle TEXT(10),
  Rack TEXT(10),
  Level TEXT(10),
  Capacity DOUBLE,
  IsActive YESNO DEFAULT TRUE
);
CREATE UNIQUE INDEX UX_Locations_Code ON Locations(LocationCode);

CREATE TABLE Stocks(
  StockId AUTOINCREMENT PRIMARY KEY,
  ProductId LONG NOT NULL,
  LocationId LONG NOT NULL,
  LotNo TEXT(40),
  ExpiryDate DATETIME,
  Qty DOUBLE NOT NULL
);
CREATE INDEX IX_Stocks_Product ON Stocks(ProductId);
CREATE INDEX IX_Stocks_Location ON Stocks(LocationId);

CREATE TABLE InboundHeaders(
  InboundId AUTOINCREMENT PRIMARY KEY,
  InboundNo TEXT(20) NOT NULL,
  InboundDate DATETIME NOT NULL,
  Remark TEXT(255),
  CreatedBy TEXT(30),
  CreatedAt DATETIME
);
CREATE UNIQUE INDEX UX_Inbound_No ON InboundHeaders(InboundNo);

CREATE TABLE InboundLines(
  InboundLineId AUTOINCREMENT PRIMARY KEY,
  InboundId LONG NOT NULL,
  LineNo LONG NOT NULL,
  ProductId LONG NOT NULL,
  LocationId LONG NOT NULL,
  LotNo TEXT(40),
  ExpiryDate DATETIME,
  Qty DOUBLE NOT NULL
);

CREATE TABLE OutboundHeaders(
  OutboundId AUTOINCREMENT PRIMARY KEY,
  OutboundNo TEXT(20) NOT NULL,
  OutboundDate DATETIME NOT NULL,
  ShipTo TEXT(100),
  Remark TEXT(255),
  CreatedBy TEXT(30),
  CreatedAt DATETIME
);
CREATE UNIQUE INDEX UX_Outbound_No ON OutboundHeaders(OutboundNo);

CREATE TABLE OutboundLines(
  OutboundLineId AUTOINCREMENT PRIMARY KEY,
  OutboundId LONG NOT NULL,
  LineNo LONG NOT NULL,
  ProductId LONG NOT NULL,
  LocationId LONG NOT NULL,
  LotNo TEXT(40),
  ExpiryDate DATETIME,
  Qty DOUBLE NOT NULL
);

CREATE TABLE Users(
  UserId TEXT(30) PRIMARY KEY,
  PasswordHash TEXT(128) NOT NULL,
  Role TEXT(10) NOT NULL,
  IsActive YESNO DEFAULT TRUE,
  FailedCount LONG DEFAULT 0,
  LastLoginAt DATETIME
);
```

---

## 付録 C: 実装着手チェックリスト

- [ ] VB6 プロジェクト雛形作成（参照設定、Sub Main）
- [ ] MDB 作成・テーブル生成
- [ ] ログイン・認証実装（clsAuth）
- [ ] マスタ画面（商品/ロケ）CRUD
- [ ] 在庫照会（検索/CSV 出力）
- [ ] 入庫（ヘッダ/明細、在庫 Upsert）
- [ ] 出庫（FIFO 引当、在庫減算）
- [ ] 棚卸（差異調整）
- [ ] 帳票（DataReport 2 種）
- [ ] 例外・ログ・トランザクション確認
- [ ] 簡易テスト・初期データ投入
