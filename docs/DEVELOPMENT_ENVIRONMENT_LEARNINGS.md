# 開発環境構築のきずき

VBA 開発環境の試行錯誤で得た知見をまとめます。**VBE をメイン**とし、必要に応じて Cursor 等を補助的に使う前提です。

---

## 結論: 推奨ワークフロー

| 用途 | ツール | 備考 |
|------|--------|------|
| **設計・実装・デバッグ** | VBE | メイン開発環境 |
| **コードアドバイス** | Cursor | VBE からコピペで貼り付け、アドバイスをもらう |
| **アドバイス反映** | コピペ | Cursor の提案を VBE にコピペで戻す |
| **同期ツール** | 基本的に使わない | 必要に応じて補助的に利用（下記の限界あり） |

---

## 各ツールの限界

### Rubberduck

| 項目 | 内容 |
|------|------|
| **エンコーディング** | Shift_JIS 必須。UTF-8 だと文字化け |
| **Parse Error** | 文字化けがあると Parse Error が発生し、Sync が動かなくなる。一度袋小路にはまるとリカバリー困難 |
| **適した用途** | コード解析、テスト、リファクタリング支援（VBE 内） |
| **Sync 用途** | Encoding 変換が伴うため、本格的な同期には不向き |

### excel-vba-sync

| 項目 | 内容 |
|------|------|
| **動作環境** | VS Code のみ。Cursor の CLI ではインストール・操作不可 |
| **WithEvents** | `Attribute VB_VarHelpID = -1` が Export で出力され、Import 時にコンパイルエラーになる |
| **Attribute 編集** | 公式は「Attribute を編集しないで」と注意。VB_VarHelpID のみ削除する workaround あり |
| **適した用途** | UTF-8 で Git 管理したい場合の Export。Import は strip スクリプト併用が必要 |

### Cursor / VS Code

| 項目 | 内容 |
|------|------|
| **エンコーディング** | ファイルタイプごとに設定が必要。autoGuessEncoding が誤判定することがある |
| **適した用途** | AI アシスト、コードレビュー、リファクタ案の取得（コピペ前提） |

---

## 相対パス対応（VBA 側）

Excel ブックの保存場所を基準とした相対パスを指定可能。`GetAbsolutePath` で絶対パスに変換してから使用。

- **dbPath**: `db\db.mdb`
- **templatePath 等**: `templates\ファイル名.docx`

詳細は README の「パス指定」を参照。

---

## ドキュメント一覧

| ファイル | 内容 |
|----------|------|
| [VBA_SYNC_GUIDE.md](VBA_SYNC_GUIDE.md) | Rubberduck の同期手順・文字化け対策・Parse Error 対処 |
| [EXCEL_VBA_SYNC_INTRODUCTION.md](EXCEL_VBA_SYNC_INTRODUCTION.md) | excel-vba-sync の導入計画・VS Code 併用 |
| [EXCEL_VBA_SYNC_WITHEVENTS_ISSUE.md](EXCEL_VBA_SYNC_WITHEVENTS_ISSUE.md) | WithEvents 時の VB_VarHelpID エラーと strip スクリプト |

---

## シンプルな開発フロー（推奨）

```
[VBE] コードを書く
    ↓ コピー
[Cursor] 貼り付けてアドバイスを求める
    ↓ コピー
[VBE] 必要な部分を貼り付けて反映
```

同期ツールを使わないことで、Encoding・Attribute・Parse Error などのトラブルを避けられる。
