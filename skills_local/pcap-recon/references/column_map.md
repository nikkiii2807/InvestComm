# Tie-out Tab Column Map

This is the canonical column structure for the `[QE date] PCAP Tie-out` tab. It mirrors the prior quarter's PCAPs tab exactly. Cols A-AO come from the workpaper as hardcoded values; cols AP-CI are added with formulas.

## Column reference (for tie-out tab)

| Col # | Letter | Header | Source / Formula |
|---|---|---|---|
| 1 | A | SF ID | Hardcoded from workpaper |
| 2 | B | LE_DESCRIPTION | Hardcoded |
| 3 | C | Investor Name | Hardcoded |
| 4 | D | Commitments | Hardcoded |
| 5 | E | Fee Payer (Y/N) | Hardcoded |
| 6 | F | Mgt Fee Rate | Hardcoded |
| 7 | G | Carry % | Hardcoded |
| 8 | H | PQ Ending GAV | Hardcoded |
| 9 | I | PQ Ending NAV | Hardcoded |
| 10-12 | J-L | Total Q[N] [Year] Contributions (Additional Investments / Opex / Mgmt) | Hardcoded |
| 13 | M | Total Q[N] [Year] Distributions | Hardcoded |
| 14-17 | N-Q | QTD: NET Mgmt Fees, Fund Level P&L, Offshore-Only Expenses, Offshore Only Expenses - Deemed Distribution | Hardcoded |
| 18 | R | Total Q[N] [Year] QTD PnL | Hardcoded |
| 19 | S | Ending GAV | Hardcoded |
| 20 | T | ITD Unrealized Carry | Hardcoded |
| 21 | U | Ending NAV (Recalc) | Hardcoded |
| 23 | W | Funded | Hardcoded |
| 24 | X | ROC (Total Distros - Recallable and Non Recallable) | Hardcoded |
| 25 | Y | Non-Recallable Distributions | Hardcoded |
| 26 | Z | Unfunded | Hardcoded |
| 27 | AA | Commitments | Hardcoded |
| 28 | AB | Check | Hardcoded |
| 30 | AD | ITD Carry - through PQ | Hardcoded |
| 31 | AE | CQ - Carry Allocation | Hardcoded |
| 34-39 | AH-AM | YTD NAV Roll: Beg [date], Cont/Return, Distributions, Change in partners capital from ops, Carried interest allocation, Ending NAV | Hardcoded |
| 40 | AN | Check to QTD Allocation | Hardcoded |

## Citco PCAP Section — cols AP to BJ

These are linked to the Citco Extract tab via `INDEX/MATCH` on Investor Name (col D in Citco Extract).

### CAS - Per Citco PCAP (AP-AT) — Row 7 label: `[QE date] CAS - Per Citco PCAP`

| Col | Letter | Header | Formula (row 9 example) |
|---|---|---|---|
| 42 | AP | Funded | `=IFERROR(INDEX('Citco Extract Q1 2026'!$E:$E,MATCH(C9,'Citco Extract Q1 2026'!$D:$D,0)),"")` |
| 43 | AQ | ROC | `=IFERROR(INDEX('Citco Extract Q1 2026'!$F:$F,MATCH(C9,'Citco Extract Q1 2026'!$D:$D,0)),"")` |
| 44 | AR | Unfunded | `=IFERROR(INDEX('Citco Extract Q1 2026'!$G:$G,MATCH(C9,'Citco Extract Q1 2026'!$D:$D,0)),"")` |
| 45 | AS | Commitments | `=IFERROR(INDEX('Citco Extract Q1 2026'!$H:$H,MATCH(C9,'Citco Extract Q1 2026'!$D:$D,0)),"")` |
| 46 | AT | Footing | `=IFERROR(AP9,0)+IFERROR(AQ9,0)+IFERROR(AR9,0)=IFERROR(AS9,0)` |

### Separator: col AU (47), no content

### QTD - Per Citco PCAP (AV-BB) — Row 7 label: `QTD - Per Citco PCAP`

| Col | Letter | Header | Formula |
|---|---|---|---|
| 48 | AV | Beg | `=IFERROR(INDEX('Citco Extract Q1 2026'!$I:$I,MATCH(C9,'Citco Extract Q1 2026'!$D:$D,0)),"")` |
| 49 | AW | Cont / (Return of prev contrib) | `=IFERROR(INDEX('Citco Extract Q1 2026'!$J:$J,MATCH(C9,'Citco Extract Q1 2026'!$D:$D,0)),"")` |
| 50 | AX | Distributions | `=IFERROR(INDEX('Citco Extract Q1 2026'!$K:$K,MATCH(C9,'Citco Extract Q1 2026'!$D:$D,0)),"")` |
| 51 | AY | Change in partners capital from ops | `=IFERROR(INDEX('Citco Extract Q1 2026'!$L:$L,MATCH(C9,'Citco Extract Q1 2026'!$D:$D,0)),"")` |
| 52 | AZ | Carried interest allocation | `=IFERROR(INDEX('Citco Extract Q1 2026'!$M:$M,MATCH(C9,'Citco Extract Q1 2026'!$D:$D,0)),"")` |
| 53 | BA | Ending Balance (Ending NAV) | `=IFERROR(INDEX('Citco Extract Q1 2026'!$N:$N,MATCH(C9,'Citco Extract Q1 2026'!$D:$D,0)),"")` |
| 54 | BB | Footing | `=IFERROR(AV9,0)+IFERROR(AW9,0)+IFERROR(AX9,0)+IFERROR(AY9,0)+IFERROR(AZ9,0)=IFERROR(BA9,0)` |

### Separator: col BC (55)

### YTD - Per Citco PCAP (BD-BJ) — Row 7 label: `YTD - Per Citco PCAP`

| Col | Letter | Header | Formula |
|---|---|---|---|
| 56 | BD | Beg | `=IFERROR(INDEX('Citco Extract Q1 2026'!$O:$O,MATCH(C9,'Citco Extract Q1 2026'!$D:$D,0)),"")` |
| 57 | BE | Cont / (Return of prev contrib) | `=IFERROR(INDEX('Citco Extract Q1 2026'!$P:$P,MATCH(C9,'Citco Extract Q1 2026'!$D:$D,0)),"")` |
| 58 | BF | Distributions | `=IFERROR(INDEX('Citco Extract Q1 2026'!$Q:$Q,MATCH(C9,'Citco Extract Q1 2026'!$D:$D,0)),"")` |
| 59 | BG | Change in partners capital from ops | `=IFERROR(INDEX('Citco Extract Q1 2026'!$R:$R,MATCH(C9,'Citco Extract Q1 2026'!$D:$D,0)),"")` |
| 60 | BH | Carried interest allocation | `=IFERROR(INDEX('Citco Extract Q1 2026'!$S:$S,MATCH(C9,'Citco Extract Q1 2026'!$D:$D,0)),"")` |
| 61 | BI | Ending Balance (Ending NAV) | `=XLOOKUP(A9,'Citco Extract Q1 2026'!A:A,'Citco Extract Q1 2026'!T:T)` |
| 62 | BJ | Footing | `=IFERROR(BD9,0)+IFERROR(BE9,0)+IFERROR(BF9,0)+IFERROR(BG9,0)+IFERROR(BH9,0)=IFERROR(BI9,0)` |

### Separator: col BK (63)

## Check Sections — cols BL to CI

### Unfunded Roll Check (BL-BO) — Row 7 label: `Unfunded Roll Check`

Plain equality. Returns TRUE/FALSE.

| Col | Letter | Header | Formula |
|---|---|---|---|
| 64 | BL | Funded Check | `=W9=AP9` |
| 65 | BM | ROC Check | `=AQ9=(X9+Y9)` |
| 66 | BN | Unfunded Check | `=Z9=AR9` |
| 67 | BO | Commitments Check | `=AA9=AS9` |

### Separator: col BP (68)

### QTD Check (BQ-BV) — Row 7 label: `QTD Check`

Mostly plain equality, except checks against the Investran QTD allocation use XLOOKUP.

| Col | Letter | Header | Formula |
|---|---|---|---|
| 69 | BQ | Beg Bal | `=AV9=I9` |
| 70 | BR | Contribution Check | `=AW9=(L9+J9+K9)` |
| 71 | BS | Distribution Check | `=AX9=M9` |
| 72 | BT | Net Income check (Shadow vs Citco QTD) | `=AY9=XLOOKUP(A9,'Investran Allocation - QTD'!$D:$D,'Investran Allocation - QTD'!$Y:$Y)` |
| 73 | BU | QTD Carried Interest Check (Shadow vs Citco) | `=AZ9=XLOOKUP(A9,'Investran Allocation - QTD'!$D:$D,'Investran Allocation - QTD'!$AA:$AA)` |
| 74 | BV | Ending Balance Check | `=BA9=XLOOKUP(A9,'Investran Allocation - QTD'!$D:$D,'Investran Allocation - QTD'!$AB:$AB)` |

### Separator: col BW (75)

### YTD Check (BX-CC) — Row 7 label: `YTD Check`

Plain equality for shadow vs Citco YTD comparison.

| Col | Letter | Header | Formula |
|---|---|---|---|
| 76 | BX | Opening Bal Check | `=BD9=AH9` |
| 77 | BY | Contributions Check | `=BE9=AI9` |
| 78 | BZ | Distributions Check | `=BF9=AJ9` |
| 79 | CA | Change in partners capital check | `=BG9=AK9` |
| 80 | CB | Carried interest allocation check | `=IF(AND(ISNUMBER(AL9),ISNUMBER(BH9)),ABS(AL9-BH9)<0.02,IF(AND(ISBLANK(AL9),ISBLANK(BH9)),TRUE(),"N/A"))` |
| 81 | CC | Ending Balance Check | `=IF(AND(ISNUMBER(AM9),ISNUMBER(BI9)),ABS(AM9-BI9)<0.02,IF(AND(ISBLANK(AM9),ISBLANK(BI9)),TRUE(),"N/A"))` |

**Note**: CB and CC use ABS+tolerance, not plain equality. Carried Interest typically has $0.02-$60 rounding diffs between shadow and notice; tolerance is needed for these specifically.

### Separator: col CD (82)

### Additional Checks (CE-CI)

| Col | Letter | Header | Formula |
|---|---|---|---|
| 83 | CE | Ending Bal Check to NAV Pack | `=BI9=XLOOKUP(A9,'Investran Allocation - YTD'!$D:$D,'Investran Allocation - YTD'!$AC:$AC)` |
| 84 | CF | Ending Bal Consistency Check | `=BI9=BA9` |
| 85 | CG | Ending Bal Check to Shadow Calc | `=XLOOKUP(A9,'QTD Allocation'!A:A,'QTD Allocation'!U:U)-BI9` |
| 86 | CH | Ending NAV Per Citco Partners Allocation | `=XLOOKUP(A9,'Partners Allocation'!$D:$D,'Partners Allocation'!$AG:$AG)` |
| 87 | CI | Check | `=CH9-BI9` |

## Citco Extract column reference

When writing the INDEX/MATCH formulas above, make sure the column references in the Citco Extract tab match this layout:

| Col | Letter | Field |
|---|---|---|
| 1 | A | SF ID (from XLOOKUP into Alteryx Output) |
| 2 | B | Investment ID (from XLOOKUP into Alteryx Output) |
| 3 | C | Fund |
| 4 | D | Investor Name |
| 5 | E | Funded Commitment |
| 6 | F | Return of Capital (Recallable) |
| 7 | G | Unfunded Commitment |
| 8 | H | Total Commitment |
| 9 | I | QTD Beg Balance |
| 10 | J | QTD Contributions |
| 11 | K | QTD Distributions |
| 12 | L | QTD Net Change (Ops) |
| 13 | M | QTD Carried Interest |
| 14 | N | QTD Ending Balance |
| 15 | O | YTD Beg Balance |
| 16 | P | YTD Contributions |
| 17 | Q | YTD Distributions |
| 18 | R | YTD Net Change (Ops) |
| 19 | S | YTD Carried Interest |
| 20 | T | YTD Ending Balance |
| 21 | U | PDF Page |
| 22 | V | Notes |

The headers go in row 5 (with row 1 = title, row 2 = subtitle, row 3 = blank, row 4 = section labels).

Data starts at row 6 (some rows may be blank if there's a fund-group divider — see standalone extract layout).

## Apollo brand styling tokens (for new tabs only)

| Token | Hex | Use |
|---|---|---|
| Apollo Green | `#007B63` | Header rows, section labels |
| White | `#FFFFFF` | Header text |
| Soft Black | `#333333` | Body text |
| Ecru | `#CAC2BA` | Borders, totals fill |
| Light Ecru | `#FEF8F3` | Alt-row fill |
| Coral | `#FFE9DE` | Error/no-match cells |
| Ice Blue | `#E3ECF6` | Variance highlight |
| Grey | `#55585A` | Subtitles |
| Dark Grey | `#4A4A4A` | Section dividers |
| Brown | `#8B4513` (or `#5B3A29`) | Check section headers |

Font: Segoe UI, 10pt body, 13pt title (bold), 10pt header (bold).

Number format for currency: `#,##0.00_);(#,##0.00);"-"`

## Sentinel values

- Empty / no match: `""` (returned by IFERROR-wrapped lookups)
- Not applicable check: `"N/A"` (returned by tolerance checks when both sides are blank)
- Material variance: `FALSE` (returned by equality checks when values differ)
