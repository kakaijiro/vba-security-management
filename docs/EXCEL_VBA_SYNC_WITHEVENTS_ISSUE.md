# excel-vba-sync と WithEvents の Attribute エラー

## 現象

`WithEvents` を使用しているクラスモジュールを excel-vba-sync でエクスポートすると、以下のような行が追加される。

```vba
Private WithEvents objValid As BrokenRules
Attribute objValid.VB_VarHelpID = -1
```

この `Attribute objValid.VB_VarHelpID = -1` 行が **Import 時にコンパイルエラー** を引き起こす。

## 原因

### VB_VarHelpID とは

- VBA が `WithEvents` 宣言に対して自動付与するメタデータ
- VBE 上では非表示だが、エクスポート時にテキストとして出力される
- `-1` は「ヘルプコンテキストなし」を意味する

### エラーになる理由

- VBIDE の `LoadFromText` / `Import` が、変数宣言直後の `Attribute` 行を正しく解釈できない場合がある
- または、excel-vba-sync の Import 処理がこの形式を期待していない

## 影響を受けるファイル

プロジェクト内で `WithEvents` を使用しているクラス：

| ファイル | WithEvents 変数 |
|----------|-----------------|
| LRN.cls | colDenominations, colNotePayments, colNoteholders, objValid |
| SPCmain.cls | colLRNs, objValid |
| Noteholder.cls | colSuccessors, colBankInfos, objValid |
| Denomination.cls | objValid |
| Successor.cls | objValid |
| BankInfo.cls | objValid |
| NotePayment.cls | objValid |

## 対処法

### 方法1: Import 前に Attribute 行を削除する（推奨）

`Attribute [変数名].VB_VarHelpID = -1` は **削除しても問題ない**。VBA は `WithEvents` 宣言を見れば自動で再生成する。

**手動**: Import 前に、該当する `Attribute ... VB_VarHelpID = -1` の行を削除してから Import を実行する。

**自動化**: `scripts/strip-vb-varhelpid.ps1` で一括削除。

```powershell
# エクスポートフォルダに移動して実行
cd src\note_management_20260312
..\..\scripts\strip-vb-varhelpid.ps1

# またはパスを指定
.\scripts\strip-vb-varhelpid.ps1 -Path .\src\note_management_20260312
```

### 方法2: 編集時は Attribute 行に触れない

excel-vba-sync の注意書きどおり、**属性行は編集しない**。ただし `VB_VarHelpID` は Export 時に毎回出力されるため、Import のたびにエラーになる可能性がある。

### 方法3: excel-vba-sync の GitHub に Issue を報告

- [excel-vba-sync Issues](https://github.com/EitaroSeta/excel-vba-sync/issues)
- 現状、WithEvents / VB_VarHelpID に関する既知の Issue は見当たらない
- 再現手順と共に報告すると、将来の修正に役立つ

## 参考情報

| ソース | 内容 |
|--------|------|
| [Rubberduck - VB_VarHelpID](https://stackoverflow.com/questions/59323319) | VB_VarHelpID は WithEvents に紐づくメタデータ。Rubberduck は「Remove attribute」で削除可能 |
| [VBA Attributes - thevbahelp.com](https://www.thevbahelp.com/post/vba-attributes) | 変数属性はエクスポート時のみ可視。Import 前に削除しても VBA が再生成 |
| [excel-vba-sync 注意事項](https://marketplace.visualstudio.com/items?itemName=9kv8xiyi.excel-vba-sync) | 属性行（Attribute VB_*）の編集禁止 |

## ワークフローへの組み込み

WithEvents を使用しているプロジェクトでは、Import 前に以下を実行する。

1. Cursor / VS Code で編集・保存
2. **strip-vb-varhelpid.ps1** を実行（エクスポートフォルダをカレントに）
3. excel-vba-sync の **Import Module To VBA** を実行
