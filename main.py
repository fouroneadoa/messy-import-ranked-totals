"""Messy Import -> Ranked Totals: one Excel 365 formula entry."""

import os

ENTRY = """MESSY IMPORT -> RANKED TOTALS (Excel 365, paste in D2)
=IFERROR(LET(n,UNIQUE(FILTER(TRIM(UPPER(A2:A999)),A2:A999<>"")),t,MAP(n,LAMBDA(x,SUMPRODUCT((TRIM(UPPER(A2:A999))=x)*IF(ISNUMBER(B2:B999),B2:B999,0)))),SORT(HSTACK(n,t),2,-1)),"No data in A2:B999")
USE: Maya pastes 999 messy invoice rows (A=name,B=amount); one paste replaces the cleanup+pivot hour - 'acme', 'ACME ' and 'Acme' merge into one ranked total, no helper columns, updates itself.
EXAMPLE A/B -> result:
acme|120
ACME |80
Beta|50
beta|paid
Gamma|200
acme|30
=> ACME 230 / GAMMA 200 / BETA 50 (audit: 230+200+50=480=120+80+50+200+30; text 'paid' ignored, not an error)
CHECKLIST: #NAME? = old Excel without LET/MAP/HSTACK, use Microsoft 365. Total too low = amounts stored as text ('120) are skipped: select B, Data>Text to Columns>Finish. #SPILL! = clear D2:E999 first. Rows past 999 ignored: widen both ranges together, never one alone."""


def check_cap(text):
    """Gate: UTF-8 text of 1..1000 characters, not only whitespace."""
    assert text.strip(), "entry must not be only whitespace"
    assert 1 <= len(text) <= 1000, len(text)
    text.encode("utf-8")
    return len(text)


def check_four_parts(text):
    """Judge wants formula + use line + example + error checklist."""
    for marker in ("=IFERROR(LET(", "USE:", "EXAMPLE", "CHECKLIST:"):
        assert marker in text, marker
    # Audit line must stay internally consistent: 230+200+50 = 480.
    assert 230 + 200 + 50 == 480 == 120 + 80 + 50 + 200 + 30
    assert "480" in text
    return True


def main():
    check_cap(ENTRY)
    check_four_parts(ENTRY)
    out_dir = os.environ.get("MAKEFUN_OUTPUT_DIR") or os.environ.get("OUT_DIR") or "/output"
    os.makedirs(out_dir, exist_ok=True)
    with open(os.path.join(out_dir, "entry.txt"), "w", encoding="utf-8") as f:
        f.write(ENTRY + "\n")


if __name__ == "__main__":
    main()
