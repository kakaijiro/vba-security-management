# excel-vba-sync 導入計画

UTF-8 と Shift_JIS の変換に伴う予期せぬエラーを回避するため、**excel-vba-sync** を同期ツールとして検討した際の導入計画です。

> **開発環境の全体像・各ツールの限界**は [DEVELOPMENT_ENVIRONMENT_LEARNINGS.md](DEVELOPMENT_ENVIRONMENT_LEARNINGS.md) を参照。VBE メイン・コピペ運用を推奨。

## 現状認識

| 項目 | 状態 |
|------|------|
| `src/` と VBE | **同期していない**（Encoding 変換が原因） |
| Rubberduck | Shift_JIS 必須 → 変換エラーが完全には排除できない |
| 判断 | excel-vba-sync（UTF-8 出力）をメインに切り替え |

## 導入計画

### Phase 1: 準備（所要時間: 約15分）

#### 1.1 Excel ファイルのバックアップ

```
必ず実施すること。excel-vba-sync は COM 経由で Excel を操作するため、破損リスクあり。
```

- `NoteAssignment_puttable_sus_ver4.0.1_win10_201703280542.xlsm` を別フォルダにコピー
- 例: `vba_security_management_backup_YYYYMMDD/` に保存

#### 1.2 Excel のトラストセンター設定

1. Excel → **ファイル** → **オプション** → **トラストセンター** → **トラストセンターの設定**
2. 以下をチェック:
   - **VBA マクロを有効にする**
   - **VBA プロジェクト オブジェクト モデルへのアクセスを信頼する**

#### 1.3 excel-vba-sync のインストール

**VS Code から行うこと。** Cursor の CLI（`cursor --install-extension`）ではインストール・操作ができない。

1. **VS Code** を起動
2. 拡張機能ビュー（Ctrl+Shift+X）を開く
3. 「excel-vba-sync」で検索
4. **インストール** をクリック

---

### Phase 2: 初回セットアップ（所要時間: 約20分）

#### 2.1 Excel ブックを開く

- `NoteAssignment_puttable_sus_ver4.0.1_win10_201703280542.xlsm` を開く
- **開いたまま**にしておく（excel-vba-sync は開いているブックを操作する）

#### 2.2 エクスポート先フォルダの設定

1. **VS Code** でプロジェクトフォルダを開く
2. **表示** → **ビューを開く** → **Excel VBA VSCode Sync**
3. **Set Export Folder** を実行
4. プロジェクトルート（例: `c:\Users\jirok\app_docs\vba_security_management`）を指定

#### 2.3 エクスポート先のフォルダ構造

excel-vba-sync は、**Excel ファイル名と同名のフォルダ** を作成し、その中に `.bas`, `.cls`, `.doccls` を出力する。

例: `NoteAssignment_puttable_sus_ver4.0.1_win10_201703280542.xlsm` の場合  
→ `NoteAssignment_puttable_sus_ver4.0.1_win10_201703280542/` フォルダ内にモジュールが出力される

既存の `src/` と統合する場合は、エクスポート後にファイルを `src/` に移動するか、`src/` の代わりにこのフォルダをソースとして使う。

#### 2.4 初回エクスポート（VBE → エクスポートフォルダ）

1. **Export All Modules From VBA** を実行（VS Code で）
2. VBE の全モジュールが UTF-8 でエクスポートされる
3. 出力先フォルダの内容を確認

> **注意**: 既存の `src/` を使う場合は、エクスポート後にファイルを `src/` にコピーするか、Set Export Folder で `src/` 直下を指定して Excel 名フォルダと `src/` の関係を確認すること。

#### 2.5 エクスポート結果の確認

- エクスポートフォルダ内の `.cls`, `.bas`, `.doccls` が UTF-8 で保存されているか確認
- Cursor または VS Code で開いて日本語が正しく表示されるか確認

---

### Phase 3: 設定の見直し（所要時間: 約5分）

#### 3.1 .vscode/settings.json の更新

excel-vba-sync 導入後は **`src/` の VBA ファイルも UTF-8** で統一する。

```json
{
  "files.encoding": "utf8",
  "files.autoGuessEncoding": false,
  "[markdown]": {
    "files.encoding": "utf8"
  },
  "[powershell]": {
    "files.encoding": "utf8"
  },
  "files.associations": {
    "*.md": "markdown",
    "*.ps1": "powershell"
  }
}
```

- `files.encoding`: `shiftjis` → `utf8` に変更
- `[vb]` の Shift_JIS 指定は削除（VBA ファイルも UTF-8）

#### 3.2 fix-encoding.ps1 の扱い

- **excel-vba-sync 運用では不要**（エクスポート時点で UTF-8）
- Rubberduck の Export をたまに使う場合のみ必要
- 削除せず残しておいてもよい（将来の Rubberduck 利用に備える）

---

### Phase 4: 日常の開発フロー

#### 妥協案: VS Code と Cursor の併用

excel-vba-sync のインストール・操作は **VS Code からのみ** 可能。以下の併用を推奨する。

| エディタ | 用途 |
|----------|------|
| **VS Code** | Import / Export（excel-vba-sync の操作） |
| **Cursor** | 編集（AI アシスト、コーディング） |

**手順**: 同じプロジェクトフォルダを VS Code と Cursor の両方で開いておく。Excel は別途起動（VS Code/Cursor から起動するわけではない）。

```
[編集] Cursor で *.cls, *.bas を編集（UTF-8）
    ↓ Ctrl+S で保存
[反映] VS Code で excel-vba-sync の Import Module To VBA を実行
    ↓
[確認] VBE または Excel で動作確認
    ↓
[保存] Excel ブックを保存（VBE とエディタの内容を一致させる）
```

#### 重要なルール

1. **保存してからインポート**: 編集後、必ず Ctrl+S で保存してから Import を実行
2. **Excel も保存**: Import 後、Excel ブックを保存しないと VBE とエディタの内容が不一致になる
3. **属性行は編集しない**: `VERSION`, `Attribute VB_*`, `Begin…End` 等は変更しない

---

### Phase 5: ツールの役割分担

| ツール | 用途 | 備考 |
|--------|------|------|
| **VS Code + excel-vba-sync** | Import / Export（src/ ⇄ VBE の同期） | UTF-8、操作は VS Code から |
| **Cursor** | 編集: コーディング、AI アシスト | UTF-8、同じフォルダを開く |
| **Rubberduck** | 補助: コード解析、テスト、リファクタリング支援 | VBE 内のみ |
| **Excel** | 実行・デバッグ | VS Code/Cursor からは起動しない |

---

## トラブルシューティング

### COM エラー（RPC_E_CALL_REJECTED）

- **原因**: Excel が長時間アイドル、または画面ロック復帰直後
- **対処**: Excel を再起動

### インポート失敗

- **原因**: 属性行（`Attribute VB_*` 等）の編集、モジュール名の変更
- **対処**: 該当箇所を元に戻す。新規モジュールは VBE で作成してからエクスポート

### WithEvents 使用時の Attribute エラー

- **現象**: `Attribute objValid.VB_VarHelpID = -1` 等の行が Import 時にコンパイルエラーになる
- **原因**: excel-vba-sync の Export が WithEvents 変数に紐づく VB_VarHelpID を出力するが、Import が正しく処理できない
- **対処**: Import 前に `scripts\strip-vb-varhelpid.ps1` を実行して該当行を削除。詳細は [docs/EXCEL_VBA_SYNC_WITHEVENTS_ISSUE.md](EXCEL_VBA_SYNC_WITHEVENTS_ISSUE.md) を参照

### モジュールの新規追加

1. VBE で空のモジュール/クラスを追加
2. ダミーの `Sub` や `Function` を1つ作成
3. excel-vba-sync で **Export All Modules From VBA** を実行
4. `src/` に新規ファイルが出力される
5. Cursor で編集 → Import で反映

---

## チェックリスト（導入時）

- [ ] Excel ファイルのバックアップ完了
- [ ] トラストセンター設定確認
- [ ] excel-vba-sync インストール（VS Code の拡張機能ビューから）
- [ ] Set Export Folder でプロジェクトルート（または `src/`）を指定
- [ ] Export All Modules From VBA 実行
- [ ] `src/` の UTF-8 表示確認
- [ ] .vscode/settings.json を UTF-8 に更新
- [ ] テスト編集 → Import → Excel 保存の一連フローを確認
