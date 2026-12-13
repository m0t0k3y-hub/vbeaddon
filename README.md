# vbe-mcp — Claude から VBE(マクロエディタ)を直接読み書きする

Excel / Word / PowerPoint / Access の VBA を、Claude Code から**読む・直す・コンパイルする・動かす**ためのローカル MCP サーバーです。
Python(pywin32 の COM / VBIDE)で動き、Claude Code の契約をそのまま使います。ソースはローカルの Git に置けます。

- 設計と実測結果: [`docs/design.md`](docs/design.md)
- Claude 向けの作業ルール雛形: [`templates/CLAUDE.md`](templates/CLAUDE.md)
- 定型プロンプト(スラッシュコマンド): [`templates/commands/`](templates/commands)

> **免責**: 本ツールは無保証で提供します。使用の結果(ブックやコードの変更を含む)は利用者の責任です。重要なブックは、必ずコピーとバックアップを取ってから扱ってください。

## 1. 準備

| 項目 | 内容 |
|---|---|
| OS / Office | Windows、Office 16(検証: 日本語版) |
| Python | `uv` で管理(`requires-python >= 3.12`)。依存は `mcp>=2,<3` と `pywin32` |
| 初回セットアップ | このフォルダで `uv sync` |
| **VBA プロジェクトへのアクセス許可** | 各アプリの「トラスト センター ▸ マクロの設定 ▸ **VBA プロジェクト オブジェクト モデルへのアクセスを信頼する**」をオン |

> **信頼設定はアプリごとに別**です(Excel・Word・PowerPoint それぞれ設定が必要)。**Access は設定なしで動作**しました(実測)。
> オフのままだと、ツールは「トラスト センターで…オンにしてください」と案内します。

## 2. Claude Code への登録

次のコマンドで登録します(`vbe` という名前の MCP サーバーになります)。登録後は `/mcp` で再接続できます。

```
claude mcp add vbe -s user -e VBE_MODE=confirm -- uv run --directory <このフォルダの絶対パス> python server.py
```

- `<このフォルダの絶対パス>` は、このツールを置いた場所に置き換えます(例: `C:\tools\vbe-mcp`)。
- `-s user` は、自分の全プロジェクトで使える登録です。特定のフォルダだけで使うなら `-s user` を外します(Local スコープ)。

(書式は `claude mcp add --help` の例 `claude mcp add <名前> -e KEY=値 -- <コマンド> …` に沿っています。すでに登録済みなら、そのままで構いません。)

### 承認モード `VBE_MODE`

| 値 | 公開されるツール | 使いどころ |
|---|---|---|
| `readonly` | 読み取り系 + `compile_project` のみ(**書き込み系は存在自体が見えない**) | 初めて触るブック、調査・レビューだけしたいとき |
| `confirm`(既定) | すべて | 書き込みのたびに Claude Code が確認する(権限設定で `ask`) |
| `auto` | すべて | 権限設定で自動承認(`allow`)にして使う。スナップショット・`base_hash` は常に有効 |

承認そのものは Claude Code の権限設定で行います(このサーバーは設定を書き換えません)。

### その他の環境変数

| 変数 | 既定 | 内容 |
|---|---|---|
| `VBE_HISTORY` | `auto` | スナップショットの保存方式: `folder`(フォルダのみ) / `git`(履歴フォルダを Git にコミット。リポジトリが無ければ警告) / `auto`(履歴フォルダ直下に `.git` があれば Git も使う。なければフォルダのみ)。**Git 方式は実機で未検証** |
| `VBE_HISTORY_DIR` | ブックのフォルダ | 履歴フォルダの親 |
| `VBE_HISTORY_KEEP` | `30` | 保持するスナップショット数 |

## 3. 使い方の流れ

```
list_projects → preflight_project(初回) → read_module → replace_lines(dry_run → 適用)
   → compile_project → (必要なら run_macro) → sync_status → export_project → Git コミット
```

Claude Code では、定型プロンプトが使えます(下記 §5)。例: `/vba-fix-compile Book1.xlsm`

### ツール一覧(全 17 個。すべて `host` 引数あり: excel(既定) / word / powerpoint / access)

| 区分 | ツール | 内容 |
|---|---|---|
| 読み取り | `list_projects` `list_modules` `read_module` | 一覧・コード取得(`hash` を返す) |
| | `preflight_project` | 参照欠落・cp932 で表せない文字・秘密情報候補・`Option Explicit` 欠落・長大プロシージャ |
| | `get_references` | 参照設定と欠落の有無 |
| | `list_snapshots` `sync_status` | スナップショット一覧 / VBE とソースフォルダの差異 |
| 検証 | `compile_project` | コンパイルして最初のエラーの位置(モジュール・行・列)を返す |
| 書き込み | `replace_lines` `insert_lines` `delete_lines` | 行単位の編集(`base_hash` 必須、`dry_run` 可) |
| | `create_module` `delete_module` | 標準・クラスモジュールの作成 / 削除 |
| | `restore_snapshot` | スナップショットへ復元(現在の内容を上書き) |
| | `export_project` `import_modules` | VBE ⇄ ソースフォルダ(UTF-8) |
| 実行 | `run_macro` | マクロを**実際に実行**(`confirm` / `auto` のみ) |

## 4. 安全装置

- **`base_hash`(楽観ロック)**: `read_module` で読んだ時点から変わっていると書き込みを拒否。人が VBE で編集していても上書きしない。
- **`dry_run`**: 適用前に差分だけ確認できる。
- **スナップショット**: 書き込みの直前に、対象モジュールを `<ブックのフォルダ>\<ブック名>_vbe_history\<日時>\` へ保存。`restore_snapshot` は復元前の状態も保存する。
- **ブックは保存しない**: 保存は人が行う。
- **cp932 で表せない、または往復で別の文字に変わる文字は書き込まない**(絵文字などは `?` に化ける。波ダッシュ「〜」U+301C は全角チルダ「～」U+FF5E に変わるので、「～」を使う)。書き込み後は読み戻して内容を確認し、一致しなければ**自動で元に戻す**。
- **ダイアログの自動処理(`run_macro` / `compile_project`)**: エラーは「終了」、確認系は「キャンセル/いいえ」を選ぶ。「デバッグ」は押さない。
- **別プロセス・利用者のダイアログには触らない**: 呼び出し前から開いていたダイアログは監視の対象外。

### 知っておくこと(制限)

- **空の無限ループは外から止められません**。`run_macro` はタイムアウトで戻りますが、マクロは動き続けるので、Excel などで **`Ctrl+Break`** を押してください。
- **Word は文書を指定してマクロを実行できません**(開いている文書から名前で探す)。**Access は `Module.Proc` ではなくプロシージャ名だけ**で探します。
- **PowerPoint は単一プロセス**です。テストは利用者の PowerPoint を巻き込まないよう、起動中なら中止します。
- フォームの `.frx`(バイナリ)は解析・編集しません。再エクスポートのたびにバイト列が揺れるため、差分は中身の変更を意味しません。
- コンパイルは最初のエラーで止まります。VBE のカーソルがエラー位置へ移り、エラー時は VBE が一時的に表示されます(終了後に元の表示状態へ戻す)。

## 5. 運用のための部品

### 5.1 Claude 向けの作業ルール `templates/CLAUDE.md`
ソースフォルダを含むリポジトリの直下に `CLAUDE.md` としてコピーします。作業の順序、ツール利用の約束(`base_hash`・`dry_run`・`run_macro` の許可・保存しない)、文字と機密、Git の運用、コーディング規約、報告の書き方を定めています。**「コーディング規約」はサンプルから読み取った慣習と一般的な推奨なので、プロジェクトに合わせて書き換えてください。**

### 5.2 定型プロンプト `templates/commands/`
プロジェクトの `.claude/commands/` へコピーすると、スラッシュコマンドとして使えます(`/vba-review` などが候補に出ます)。引数が足りないとき(空や、依頼文だけ)は、推測で進めず、候補を示して確認します。`/vba-review` `/vba-no-select` は実機のブックで、`/vba-fix-compile` は実機のブックに仕込んだエラーで、動作を確認済みです。`/vba-explain` は手順の一部(読み取り)だけを試し、**`/vba-sync-commit` は未実行**です。

| コマンド | 内容 |
|---|---|
| `/vba-review <ブック> <モジュール>` | 読み取り専用のレビュー(バグ・エラー処理・保守性・性能・機密) |
| `/vba-fix-compile <ブック>` | コンパイル → 修正 → 再コンパイルを、エラーが消えるまで(同じエラー 3 回で停止) |
| `/vba-no-select <ブック> <モジュール>` | `Select` / `Activate` / `Selection` の排除(変更案を見せて承認を得てから) |
| `/vba-explain <ブック> <対象>` | 仕組みの説明とドキュメント化(読み取り専用) |
| `/vba-sync-commit <ブック> <フォルダ>` | 同期状態の確認 → 書き出し → チェック → コミット案(コミットは確認後) |

### 5.3 ソースのチェック `lint_sources.py`(Excel など不要)

```
uv run python lint_sources.py <ソースフォルダ> [--json] [--fail-on error|warn|never] [--no-info]
```

| 重大度 | 内容 |
|---|---|
| error | パスワード・接続文字列・トークンの直書き候補、cp932 で表せない文字、UTF-8 でないファイル |
| warn | `Option Explicit` なし(標準・クラスのみ)、200 行超のプロシージャ、`On Error Resume Next`、`Stop` の置き忘れ、メールアドレスらしき文字列 |
| info | `Select` / `Activate` / `Selection` の使用 |

終了コードは、`--fail-on` の基準以上の指摘があれば 1(既定は error)。**秘密の値そのものは出力しません**(モジュール名・行番号・種別のみ)。

> **行番号は VBE 上の行です**(ファイル先頭のヘッダ行を除いて数えます)。`read_module` や VBE の行番号とは一致しますが、ファイルを開いたときの行番号とは、ずれることがあります。
>
> | ファイル | ファイルの行番号との関係(実測) |
> |---|---|
> | `.bas`(標準モジュール) | VBE より 1 行多い(先頭の `Attribute VB_Name` 行)。例: `Leak:2` は `Leak.bas` の 3 行目 |
> | `.frm`(フォーム) | デザイン部分と `Attribute` 行の分、多い(`frmEntry` は 17 行) |
> | `documents\*.cls`(シート・ThisWorkbook) | ずれない(ヘッダが無い。`Sheet1` で確認) |
> | `classes\*.cls`(クラスモジュール) | **未確認**(サンプルにクラスモジュールが無い。ヘッダの分、ずれる想定) |

### 5.4 コミット前フック `templates/pre-commit`
`<リポジトリ>/.git/hooks/pre-commit` へコピーすると、コミット前に `lint_sources.py` を実行し、error があればコミットを止めます(`VBE_MCP_DIR` / `VBE_SRC_DIR` / `VBE_LINT_FAIL_ON` で調整、`--no-verify` で回避)。
**`VBE_MCP_DIR`(このツールを置いたフォルダ)は、環境変数で必ず設定します**。未設定、または `lint_sources.py` が見つからないときは、警告を出してチェックを**スキップ**します(コミットは止めません)。

## 6. テスト

別プロセスの Office を起動して検証します(**利用者のアプリには触りません**。自分が起動した PID だけを終了)。

| コマンド | 内容 |
|---|---|
| `uv run python test_scanners.py` / `test_lint.py <作業フォルダ>` | スキャナ・lint(Office 不要) |
| `uv run python test_edits.py <作業フォルダ>` | 編集・スナップショット・復元(Excel) |
| `uv run python test_verify.py` | 参照設定・コンパイル・マクロ実行(Excel) |
| `uv run python test_sample_cycle.py <サンプル> <作業フォルダ>` / `test_sync.py <サンプル> <作業フォルダ>` | サンプルのコピーでの編集⇄復元 / フォルダ同期 |
| `uv run python test_server_tools.py <作業フォルダ>` | MCP ツール層(承認モード、ツール経由の呼び出し) |
| `uv run python test_hosts.py <access\|word\|powerpoint> <作業フォルダ>` | 他ホスト(PowerPoint は起動中なら中止。先に閉じる) |

## 7. トラブルシュート

| 症状 | 対処 |
|---|---|
| ツールが見えない・古い | Claude Code で `/mcp` → `vbe` を再接続(サーバーのコードを直したあとも、再接続するまで古いコードのまま動く) |
| 書き込みが「元の内容に戻しました」で失敗 | 読み戻して内容が一致しなかったため、ツールが自動で元に戻した(ブックは無傷)。`〜`(U+301C)など、往復で別の文字になる文字が原因のことが多い |
| 「起動中の Excel が見つかりません」 | 対象アプリを起動してから再実行(`host` の指定も確認) |
| 「VBProject にアクセスできません」 | そのアプリのトラスト センターで「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」をオン |
| 「読み取り後に変更されています」 | 正常な保護。`read_module` で読み直してからやり直す |
| `compile_project` が `up_to_date` | コンパイル済みで再実行不要(コードを編集すると再び `ok` / `error` になる) |
| `run_macro` が `timeout` | マクロが動き続けている。アプリ上で `Ctrl+Break` |
| 履歴を戻したい | `list_snapshots` → `restore_snapshot`(確認のうえ) |

## 8. ライセンス

[MIT License](LICENSE)
