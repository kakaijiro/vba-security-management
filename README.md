# VBA Security Management

社債（Corporate Bond）の保有者管理・書類発行を行う Excel VBA アプリケーションです。  
※本プロジェクトの「Security」は金融証券（社債）の管理を指し、IT セキュリティではありません。

## 概要

Microsoft Access データベースと連携し、社債の保有者情報・支払情報・承継情報を管理し、Word テンプレートを用いて各種通知書・契約書を自動生成します。

## プロジェクト構成

```
vba_security_management/
├── src/                    # VBA ソースコード（excel-vba-sync 等でエクスポート）
│   └── note_management_*/  # Excel ファイル名と同名のフォルダにモジュール出力
├── db/                     # Access データベース (.mdb)
├── templates/              # Word 文書テンプレート (.docx)
├── docs/                   # 開発環境・同期ツールの知見
├── scripts/                # ユーティリティ（strip-vb-varhelpid.ps1 等）
├── public/                 # 公開用リソース（ER図など）
└── README.md
```

## データベーススキーマ

データベースは以下の 6 エンティティで構成されています。

![データベース ER 図](public/db_relationship.png)

| テーブル | 説明 |
|---------|------|
| **Series** (債券シリーズ) | 社債シリーズの定義（発行日・償還日・利率・額面金額・PuttableDate 等） |
| **Noteholder** (債券保有者) | 保有者情報（氏名・住所・額面金額・券面数・払込金額・取得日・課税区分等） |
| **Successor** (承継人) | 債券の承継情報（取引日・決済日・額面金額） |
| **BankInfo** (銀行情報) | 保有者ごとの振込先口座情報 |
| **Denomination** (額面) | シリーズごとの額面種別 |
| **NotePayment** (債券支払) | 利払い・元本償還などの支払イベント |

### 主なリレーション

- **Series** → **Noteholder** (1:N): 1 シリーズに複数保有者
- **Noteholder** → **Successor** (1:N): 1 保有者に複数承継記録
- **Noteholder** → **BankInfo** (1:N): 1 保有者に複数銀行情報（有効日付き）
- **Series** → **Denomination** (1:N): 1 シリーズに複数額面
- **Series** → **NotePayment** (1:N): 1 シリーズに複数支払イベント

## 主な機能

| モジュール | 機能 |
|-----------|------|
| `a_PreparingAssignment` | 社債割当通知書の一括作成（新規取得・ロールオーバー等） |
| `a_SubscriptionDoc` | 申込書類の作成 |
| `a_CouponStatement` | クーポン（利払い）明細書の作成 |
| `a_CallNotice` | 繰上償還通知書の作成 |
| `a_PSA` | PSA（Payment and Settlement Agency）関連処理 |
| `SPCmain` | メイン処理・DB 接続・LRN 管理 |

## テンプレート

`templates/` フォルダには以下の Word テンプレートが含まれます。

- 社債割当通知書（新規・ROE・ROI・ROD・借換債）
- 社債権譲渡契約書
- 社債繰上償還通知書

各テンプレートには所定のブックマークが埋め込まれており、VBA から値を差し込んで文書を生成します。

## 前提環境

- Microsoft Excel（VBA 有効）
- Microsoft Access / Microsoft.ACE.OLEDB.12.0
- Microsoft Word（文書生成時）
- Windows

## 開発・メンテナンス

### 開発環境

**VBE をメイン**とし、Cursor はコードアドバイス用にコピペで利用することを推奨。同期ツール（Rubberduck, excel-vba-sync）には限界があり、導入は任意。

開発環境構築の試行錯誤で得た知見は [docs/DEVELOPMENT_ENVIRONMENT_LEARNINGS.md](docs/DEVELOPMENT_ENVIRONMENT_LEARNINGS.md) にまとめています。

| ドキュメント | 内容 |
|-------------|------|
| [DEVELOPMENT_ENVIRONMENT_LEARNINGS.md](docs/DEVELOPMENT_ENVIRONMENT_LEARNINGS.md) | 各ツールの限界・推奨ワークフロー |
| [VBA_SYNC_GUIDE.md](docs/VBA_SYNC_GUIDE.md) | Rubberduck の同期・文字化け対策 |
| [EXCEL_VBA_SYNC_INTRODUCTION.md](docs/EXCEL_VBA_SYNC_INTRODUCTION.md) | excel-vba-sync の導入計画 |
| [EXCEL_VBA_SYNC_WITHEVENTS_ISSUE.md](docs/EXCEL_VBA_SYNC_WITHEVENTS_ISSUE.md) | WithEvents 時の VB_VarHelpID エラー対処 |

### シート構成（Excel ブック）

- **Default**: DB パス・テンプレートパス等の設定
- **Setting**: 割当日などの日付設定
- **Noteholders**: 保有者一覧（割当通知書作成時に参照）

### パス指定（相対パス対応）

Excel ブックの保存場所を基準とした相対パスを指定できます。

| 名前付き範囲 | 用途 | 相対パス例 |
|-------------|------|-----------|
| `templatePath` | 社債割当通知書（新規取得） | `templates\社債割当通知書【template】_201108131946.docx` |
| `templateRollOverEqual` | 社債割当通知書（ロールオーバー同額） | `templates\社債割当通知書【template_ROE】借換債_201609130605.docx` |
| `templateRollOverIncreased` | 社債割当通知書（ロールオーバー増額） | `templates\社債割当通知書【template_ROI】_201108131946.docx` |
| `templateRollOverDecreased` | 社債割当通知書（ロールオーバー減額） | `templates\社債割当通知書【template_ROD】_201108131946.docx` |
| `CouponStatement` | 利息計算書テンプレート | `templates\利息計算書_s0_【TEMPLATE】_201309211546.docx` |
| `PSA` | 社債権譲渡契約書 | `templates\社債権譲渡契約書_【template】_201608252318.docx` |
| `CallNotice` | 社債繰上償還通知書 | `templates\社債繰上償還通知書_template_202109061704.docx` |
| `SubscriptionPackage` | 申込書類パッケージ | （該当ファイルがある場合） |
| `dbPath` | データベース | `db\db.mdb` |

## ライセンス・注意事項

本リポジトリは社債管理業務用の内部ツールです。

### バージョン管理の除外対象 (.gitignore)

以下のディレクトリ・ファイルは `.gitignore` によりバージョン管理から除外されます。

- **出力フォルダ**: `allotment/`, `CouponStatement/`, `PSA/`, `SubscriptionDoc/`（生成された文書の出力先）
- **Excel 一時ファイル**: `~$*.xls*`, `~$*.xlsm`, `~$*.xlsx`
- **その他**: `.vscode/`, バックアップ・一時ファイル等

`db/`、`templates/`、`docs/`、`scripts/` はバージョン管理対象です。
