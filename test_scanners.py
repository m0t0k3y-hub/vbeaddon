"""preflight のスキャナ(純粋関数)の単体テスト。Excel 不要。

使い方: uv run python test_scanners.py
"""
import preflight as pf

failures = []


def check(name, cond):
    print(("PASS " if cond else "FAIL ") + name)
    if not cond:
        failures.append(name)


# --- 秘密情報 ---
code = '\n'.join([
    'Sub Connect()',                                          # 1
    '    pwd = "abc123"',                                     # 2 password_literal
    '    s = "Provider=SQLOLEDB;Server=srv;Password=zzz"',    # 3 connection_string + password_in_string
    '    mail = "taro@example.co.jp"',                        # 4 email
    '    apiKey = "sk-12345678ABCD"',                         # 5 token_literal
    '    pwd = InputBox("パスワード")',                         # 6 検出しない(リテラル代入ではない)
    "    \' Server = x の説明コメント",                         # 7 引用符の外なので connection_string にしない
    'End Sub',
])
res = pf.scan_secrets("modA", code)
kinds = {(f["line"], f["kind"]) for f in res}
check("password literal (L2)", (2, "password_literal") in kinds)
check("connection string (L3)", (3, "connection_string") in kinds)
check("password in string (L3)", (3, "password_in_string") in kinds)
check("email (L4)", (4, "email") in kinds)
check("token literal (L5)", (5, "token_literal") in kinds)
check("InputBox は誤検出しない (L6)", not any(f["line"] == 6 for f in res))
check("コメント内の Server= は誤検出しない (L7)", not any(f["line"] == 7 for f in res))
check("秘密の値そのものを結果に含めない",
      not any(v in str(res) for v in ("abc123", "zzz", "taro@example", "sk-1234")))

# 型宣言つき(VBA で最も典型的な書き方)。以前は `As String` が名前と = の間にあると見逃していた
code2 = '\n'.join([
    'Public Const DB_PASSWORD As String = "Zq9-NotReal-1234"',      # 1 password_literal
    'Private Const API_KEY As String = "sk-NotRealKey-0001"',       # 2 token_literal
    'Dim pwd As String: pwd = "Zq9-NotReal-5678"',                  # 3 password_literal(代入側)
    'Const PASS_COUNT As Long = 3',                                # 4 数値なので検出しない
    'Dim passage As String',                                       # 5 リテラル代入ではない
    'Public Const MSG As String = "パスワードを入力してください"',      # 6 名前が password 系ではない
    'Dim bypass As String: bypass = "enabled-by-default"',        # 7 pass を含むだけの別の語
    'Dim authToken As String: authToken = "tok-NotReal-9999"',     # 8 接頭辞つきのトークン名
])
res2 = pf.scan_secrets("modB", code2)
kinds2 = {(f["line"], f["kind"]) for f in res2}
check("型宣言つき Const のパスワード (L1)", (1, "password_literal") in kinds2)
check("型宣言つき Const のトークン (L2)", (2, "token_literal") in kinds2)
check("宣言と代入が同じ行でも検出 (L3)", (3, "password_literal") in kinds2)
check("数値の PASS_COUNT は誤検出しない (L4)", not any(f["line"] == 4 for f in res2))
check("リテラル代入のない宣言は誤検出しない (L5)", not any(f["line"] == 5 for f in res2))
check("メッセージ文字列は誤検出しない (L6)", not any(f["line"] == 6 for f in res2))
check("bypass のような別の語は誤検出しない (L7)", not any(f["line"] == 7 for f in res2))
check("接頭辞つきのトークン名 authToken (L8)", (8, "token_literal") in kinds2)
check("型宣言つきでも秘密の値を結果に含めない",
      not any(v in str(res2) for v in ("Zq9-NotReal", "sk-NotRealKey", "tok-NotReal")))

# --- cp932 ---
r = pf.scan_non_cp932("m", "ok 日本語 ①\nemoji 😀 here\nplain")
check("絵文字を検出 (L2)", len(r) == 1 and r[0]["line"] == 2 and "U+1F600" in r[0]["chars"])
check("日本語・丸数字は OK", pf.scan_non_cp932("m", "日本語 ① ㈱ ～") == [])
# 往復で別の文字になるもの: 波ダッシュ U+301C は 0x8160 に変換できるが、戻すと全角チルダ U+FF5E になる。
# (A〜G列 を書いたら、ツールの読み戻し確認で不一致になりロールバックした。事前チェックで止める)
r = pf.scan_non_cp932("m", "ok\n'A〜G列'\nplain")
check("波ダッシュ U+301C(往復で変わる)を検出 (L2)", len(r) == 1 and r[0]["line"] == 2 and r[0]["chars"] == ["U+301C"])
check("全角チルダ U+FF5E は OK", pf.scan_non_cp932("m", "A～G") == [])
r = pf.scan_non_cp932("m", "x − y")
check("マイナス記号 U+2212(往復で U+FF0D に変わる)を検出", len(r) == 1 and r[0]["chars"] == ["U+2212"])
check("全角マイナス U+FF0D・長音 ー・半角 - は OK", pf.scan_non_cp932("m", "－ ー -") == [])

# --- プロシージャ行数 ---
src = "Public Sub A()\n  x = 1\nEnd Sub\n\nPrivate Function B() As Long\n  B = 1\n  B = 2\nEnd Function\n"
procs = pf.scan_procedures("m", src)
check("プロシージャ 2 件", [p["name"] for p in procs] == ["A", "B"])
check("行数 A=3, B=4", [p["lines"] for p in procs] == [3, 4])

# --- Option Explicit ---
check("Option Explicit あり", pf.has_option_explicit("Option Explicit\nSub A()\nEnd Sub"))
check("Option Explicit なし", not pf.has_option_explicit("Sub A()\nEnd Sub"))

print("\nRESULT:", "PASS" if not failures else f"FAIL {failures}")
raise SystemExit(1 if failures else 0)
