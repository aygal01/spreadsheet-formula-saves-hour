#!/usr/bin/env python3
"""One spreadsheet formula that saves an hour: a self-updating monthly
sales leaderboard from raw rows -- no pivot table, no helper columns,
no manual filtering, subtotaling, sorting or share calculations."""

ENTRY = r"""
THE ONE FORMULA (paste into a single empty cell in Google Sheets)
------------------------------------------------------------------
=LET(d,FILTER(A2:D,TEXT(A2:A,"yyyy-mm")=TEXT($F$1,"yyyy-mm")),r,UNIQUE(INDEX(d,,2)),t,MAP(r,LAMBDA(x,SUMPRODUCT((INDEX(d,,2)=x)*INDEX(d,,4)))),n,MAP(r,LAMBDA(x,SUMPRODUCT(--(INDEX(d,,2)=x)))),b,SORT(HSTACK(r,n,t,t/SUM(t),t/n),3,FALSE),VSTACK({"Rank","Rep","Orders","Revenue","Share","Avg order"},HSTACK(SEQUENCE(ROWS(b)),b)))

SETUP (30 seconds, once)
------------------------
Raw sales go in A:D with headers Date | Rep | Region | Amount (row 1,
data from row 2 down, any number of rows). Put any date inside the
month you want reported in F1, e.g. 2026-12-01. Paste the formula
anywhere with empty cells to its right and below. Done.

WHAT IT REPLACES -- THE HOUR IT SAVES
-------------------------------------
Every month-end, someone normally: filters the raw export to the
month, builds a pivot table by rep, adds order counts, sorts by
revenue, copies the result out as values, then hand-computes each
rep's share of total and average order size, formats it, and repeats
the whole dance when late rows arrive or the boss asks for a
different month. This one cell does all of it live: FILTER keeps
only the chosen month, UNIQUE finds every rep, MAP+SUMPRODUCT totals
revenue and counts orders per rep, SORT ranks them, and the spilled
table adds rank, share of revenue and average order. Add a row or
change F1 and the leaderboard rebuilds itself instantly -- nothing
to refresh, nothing to re-copy, no stale numbers.

VERIFIED EXAMPLE
----------------
Input rows (A:D) with F1 = 2026-12-01:
  2026-12-01  Ana  East   1200
  2026-12-02  Ben  West    800
  2026-12-03  Ana  East    600
  2026-12-04  Cia  North  2000
  2026-12-05  Ben  West    700
  2026-11-30  Ana  East   9999   <- previous month, excluded

The formula spills exactly:
  Rank  Rep  Orders  Revenue  Share  Avg order
  1     Cia  1       2000     37.7%  2000
  2     Ana  2       1800     34.0%  900
  3     Ben  2       1500     28.3%  750
(Total December revenue 5300; shares are of that total. Format the
Share column as % and Revenue/Avg order as currency once -- the
spill keeps the formatting as rows grow or shrink.)

ADAPT IT IN SECONDS
-------------------
It also runs in Excel 365 (same LET/FILTER/MAP/LAMBDA spill functions).
Group by Region instead of Rep: change INDEX(d,,2) to INDEX(d,,3)
in the three places it appears. Report a whole year: change both
"yyyy-mm" to "yyyy". Different columns: d is the filtered block, so
INDEX(d,,4) is simply "the Amount column" -- point it at yours.
""".strip()


def main() -> None:
    print(ENTRY)


if __name__ == "__main__":
    main()
