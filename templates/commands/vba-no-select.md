---
description: Select / Activate / Selection を、直接参照へ書き換える(挙動は変えない)
argument-hint: <ブック名> <モジュール名> [host]
---
`vbe` ツールで、次のモジュールの `Select` / `Activate` / `Selection` を取り除いてください: $ARGUMENTS

**引数の確認**: ブック名とモジュール名が引数から読み取れないとき(空、または「を試して」のような依頼文だけのとき)は、推測で進めず、先に `list_projects` / `list_modules` で候補を示して、どれを対象にするか人に確認する。

手順:
1. `read_module` でモジュール全体を読み、`.Select` / `.Activate` / `Selection.` の使用箇所を一覧にする(行番号つき)。
2. **変更案を先に見せる**。各箇所について、書き換え前後のコードと、挙動が変わらない理由を示す。この時点では何も書き込まない。
3. 人の承認を得てから、`replace_lines` を `dry_run=true` → 差分確認 → `dry_run=false` の順で適用する。複数箇所は**下の行から**直す(行番号がずれないように)。
4. `compile_project` を実行して確認する。

書き換えの原則:
- `Range("A1").Select: Selection.Value = x` → `Range("A1").Value = x`
- `Sheets("X").Activate` の後の暗黙参照 → `Worksheets("X")` を変数に入れて、`ws.Range(...)` と明示する
- 暗黙の `ActiveSheet` / `ActiveCell` / `ActiveWorkbook` への依存が残るときは、**勝手に変えず指摘する**(呼び出し元が前提にしている可能性がある)

守ること:
- **挙動を変えない**。ユーザーに見える動き(画面のスクロール、選択状態)が変わるものは、その旨を明記して承認を取る。
- 迷ったら書き換えず、「要確認」として報告する。
- `run_macro` は使わない(動作確認が必要なときは、何が起きるかを説明して許可を取る)。ブックは保存しない。
