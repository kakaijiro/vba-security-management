# VBA ソースコード同期ガイド

`src/` フォルダの VBA ソースコードと Excel の VBE（Visual Basic Editor）を同期する際の知見・注意点をまとめます。

> **開発環境の全体像**は [DEVELOPMENT_ENVIRONMENT_LEARNINGS.md](DEVELOPMENT_ENVIRONMENT_LEARNINGS.md) を参照。

## Rubberduck による同期

### 基本手順

1. Excel で対象ブック（.xlsm）を開く
2. Rubberduck の Code Explorer を開く
3. 右クリック → **Sync Project** → **Update Components from Files…**
4. `src/` フォルダ内の対象ファイル（`.cls`, `.bas`, `.doccls`）を選択
5. OK でインポート

### 文字コード

- **VBE は Shift_JIS（Windows-31J）を期待**する
- `src/` のファイルは **Shift_JIS（BOM なし）** で保存すること
- UTF-8 のままインポートすると文字化けする

### エンコーディング設定（Cursor / VSCode）

`.vscode/settings.json` の推奨設定：

```json
{
  "files.encoding": "shiftjis",
  "files.autoGuessEncoding": false
}
```

- `files.autoGuessEncoding: false` にすること（`true` だと ISO 8859-2 等に誤判定されやすい）
- ファイル保存時は右下のエンコーディング表示で **Japanese (Shift JIS)** を確認

### Parse Error による袋小路

**重要**: VBA で文字化けが発生していると、Rubberduck が **Parse Error** を検出し、Sync Project が正常に動作しなくなることがある。

#### 症状

- Sync Project を実行しても更新が反映されない
- Rubberduck がエラー状態に陥り、リカバリーしづらい

#### 対処法

1. **Excel ファイルを更新前の状態に戻す**（変更を破棄）
2. Parse Error が解消された状態にする
3. その状態で **Sync Project** → **Update Components from Files…** を実行
4. 正しく Shift_JIS で保存された `src/` のファイルを選択してインポート

#### 教訓

> Rubberduck は一度袋小路にはまるとリカバリーが効かない。  
> Parse Error が発生している状態では Sync が邪魔されるため、**先に Excel 側を健全な状態に戻してから** Sync を実行する。

### Update と Replace の違い

| コマンド | 動作 |
|---------|------|
| **Update Components from Files…** | 同名モジュールを置き換え、他は残す。通常はこちらを使用 |
| **Replace Contents from Files…** | 非ドキュメントモジュールを全削除してから、選択ファイルで置き換え。破壊的 |

**Replace を使っても文字化けは解消しない**。文字化けの原因はエンコーディングであり、どちらのコマンドでも同じ。

### Export Project の注意

- **Export Project** は VBE の内容で `src/` を上書きする
- Cursor で編集した内容を反映するには **Sync Project の Update** のみを使い、Export は実行しないこと

---

## 代替ツール: excel-vba-sync

Rubberduck 以外に、VSCode 拡張機能 **excel-vba-sync** がある。

### 概要

- [Visual Studio Marketplace - excel-vba-sync](https://marketplace.visualstudio.com/items?itemName=9kv8xiyi.excel-vba-sync)
- Excel の VBA モジュールを VSCode にエクスポートし、編集後に再インポートする拡張機能
- **エクスポートファイルは UTF-8 形式** → Git 管理が容易で、Shift_JIS による文字化けを回避できる

### 主な機能

| 機能 | 説明 |
|------|------|
| Export All Modules From VBA | 開いている Excel から全モジュールをエクスポート |
| Import Module To VBA | VSCode で編集したコードを Excel に反映 |
| Set Export Folder | エクスポート先フォルダの指定 |
| List & Run Macro | マクロの一覧表示・実行 |
| Search VBA Code | 全モジュール対象のコード検索（正規表現対応） |
| Generate VBA Flow Chart | フローチャートを Mermaid 形式で出力（実験的） |

### 対応環境

- Windows 10/11
- Microsoft Excel
- Visual Studio Code

### 評判・特徴

- **インストール数**: 4,358+（Marketplace）
- **Qiita 記事**: [VSCode にて Excel VBA を編集する（excel-vba-sync）](https://qiita.com/EitaroSeta/items/1bca6346fabd5a422161) で作者による解説あり
- **利点**:
  - **UTF-8 出力**により、Shift_JIS の文字化け問題を回避
  - GitHub Copilot との連携でコーディング効率向上
  - Git による履歴管理がしやすい

### 制約・注意点

- **モジュールの新規追加は不可**。VBE で空モジュールを作成してからエクスポートする必要がある
- **属性行の編集禁止**: `VERSION`, `Begin…End`, `Attribute VB_*` 等を変更するとインポート失敗の原因になる
- **Excel のバックアップ必須**: 外部操作によりファイル破損の可能性あり
- **COM エラー**: 長時間放置後や画面ロック復帰直後に `RPC_E_CALL_REJECTED` が出ることがある → Excel 再起動で解消

### インストール

```bash
code --install-extension 9kv8xiyi.excel-vba-sync
```

または VSCode の拡張機能ビューで「excel-vba-sync」を検索してインストール。

---

## まとめ

| ツール | エンコーディング | 主な用途 |
|--------|-----------------|----------|
| **excel-vba-sync** | UTF-8 | **メイン**: src/ ⇄ VBE の同期、Git 管理、文字化け回避 |
| **Rubberduck** | Shift_JIS 必須 | **補助**: コード解析、テスト、リファクタリング支援 |

**excel-vba-sync の導入計画**は [docs/EXCEL_VBA_SYNC_INTRODUCTION.md](EXCEL_VBA_SYNC_INTRODUCTION.md) を参照。
