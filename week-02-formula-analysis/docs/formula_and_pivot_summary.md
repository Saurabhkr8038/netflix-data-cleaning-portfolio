# Formula and Pivot Summary

Repository: [https://github.com/Saurabhkr8038/netflix-data-cleaning-portfolio](https://github.com/Saurabhkr8038/netflix-data-cleaning-portfolio)

All figures are calculated at runtime from the Week 1 cleaned CSV. The workbook stores live Excel formulas; the values below are computed from the same input columns with Python and are also written as formula caches for non-calculating workbook previews.

## KPI formulas

| Metric | Excel formula syntax | Evaluated value |
|---|---|---:|
| Total titles | `=COUNTA('Cleaned_Data'!$A$2:$A$6235)` | 6,234 |
| Movie titles | `=COUNTIF('Cleaned_Data'!$B$2:$B$6235,"Movie")` | 4,265 |
| TV Show titles | `=COUNTIF('Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 1,969 |
| Average release year | `=AVERAGE('Cleaned_Data'!$H$2:$H$6235)` | 2,013.36 |
| Total duration values | `=SUM('Cleaned_Data'!$O$2:$O$6235)` | 426,169 |
| Movie runtime (minutes) | `=SUMIF('Cleaned_Data'!$P$2:$P$6235,"minutes",'Cleaned_Data'!$O$2:$O$6235)` | 422,665 |
| Latest release year | `=MAX('Cleaned_Data'!$H$2:$H$6235)` | 2,020 |
| Earliest release year | `=MIN('Cleaned_Data'!$H$2:$H$6235)` | 1,925 |
| Movie lookup label | `=VLOOKUP("Movie",$F$2:$G$3,2,FALSE)` | Film |
| Average release-era label | `=IF(AVERAGE('Cleaned_Data'!$H$2:$H$6235)>=2015,"Recent","Older")` | Older |

## Pivot formula audit

The two dynamic summary tabs contain **225** additional formulas. Every individual cell formula and evaluated result is recorded below.

| Sheet | Cell | Excel formula syntax | Evaluated value |
|---|---|---|---:|
| `Pivot_Summary_1` | `B2` | `=COUNTIFS('Cleaned_Data'!$M$2:$M$6235,$A2,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 1 |
| `Pivot_Summary_1` | `C2` | `=COUNTIFS('Cleaned_Data'!$M$2:$M$6235,$A2,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 1 |
| `Pivot_Summary_1` | `D2` | `=SUM(B2:C2)` | 2 |
| `Pivot_Summary_1` | `B3` | `=COUNTIFS('Cleaned_Data'!$M$2:$M$6235,$A3,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 2 |
| `Pivot_Summary_1` | `C3` | `=COUNTIFS('Cleaned_Data'!$M$2:$M$6235,$A3,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 0 |
| `Pivot_Summary_1` | `D3` | `=SUM(B3:C3)` | 2 |
| `Pivot_Summary_1` | `B4` | `=COUNTIFS('Cleaned_Data'!$M$2:$M$6235,$A4,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 1 |
| `Pivot_Summary_1` | `C4` | `=COUNTIFS('Cleaned_Data'!$M$2:$M$6235,$A4,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 0 |
| `Pivot_Summary_1` | `D4` | `=SUM(B4:C4)` | 1 |
| `Pivot_Summary_1` | `B5` | `=COUNTIFS('Cleaned_Data'!$M$2:$M$6235,$A5,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 13 |
| `Pivot_Summary_1` | `C5` | `=COUNTIFS('Cleaned_Data'!$M$2:$M$6235,$A5,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 0 |
| `Pivot_Summary_1` | `D5` | `=SUM(B5:C5)` | 13 |
| `Pivot_Summary_1` | `B6` | `=COUNTIFS('Cleaned_Data'!$M$2:$M$6235,$A6,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 4 |
| `Pivot_Summary_1` | `C6` | `=COUNTIFS('Cleaned_Data'!$M$2:$M$6235,$A6,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 3 |
| `Pivot_Summary_1` | `D6` | `=SUM(B6:C6)` | 7 |
| `Pivot_Summary_1` | `B7` | `=COUNTIFS('Cleaned_Data'!$M$2:$M$6235,$A7,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 6 |
| `Pivot_Summary_1` | `C7` | `=COUNTIFS('Cleaned_Data'!$M$2:$M$6235,$A7,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 6 |
| `Pivot_Summary_1` | `D7` | `=SUM(B7:C7)` | 12 |
| `Pivot_Summary_1` | `B8` | `=COUNTIFS('Cleaned_Data'!$M$2:$M$6235,$A8,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 19 |
| `Pivot_Summary_1` | `C8` | `=COUNTIFS('Cleaned_Data'!$M$2:$M$6235,$A8,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 6 |
| `Pivot_Summary_1` | `D8` | `=SUM(B8:C8)` | 25 |
| `Pivot_Summary_1` | `B9` | `=COUNTIFS('Cleaned_Data'!$M$2:$M$6235,$A9,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 58 |
| `Pivot_Summary_1` | `C9` | `=COUNTIFS('Cleaned_Data'!$M$2:$M$6235,$A9,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 32 |
| `Pivot_Summary_1` | `D9` | `=SUM(B9:C9)` | 90 |
| `Pivot_Summary_1` | `B10` | `=COUNTIFS('Cleaned_Data'!$M$2:$M$6235,$A10,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 264 |
| `Pivot_Summary_1` | `C10` | `=COUNTIFS('Cleaned_Data'!$M$2:$M$6235,$A10,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 192 |
| `Pivot_Summary_1` | `D10` | `=SUM(B10:C10)` | 456 |
| `Pivot_Summary_1` | `B11` | `=COUNTIFS('Cleaned_Data'!$M$2:$M$6235,$A11,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 913 |
| `Pivot_Summary_1` | `C11` | `=COUNTIFS('Cleaned_Data'!$M$2:$M$6235,$A11,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 387 |
| `Pivot_Summary_1` | `D11` | `=SUM(B11:C11)` | 1,300 |
| `Pivot_Summary_1` | `B12` | `=COUNTIFS('Cleaned_Data'!$M$2:$M$6235,$A12,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 1,290 |
| `Pivot_Summary_1` | `C12` | `=COUNTIFS('Cleaned_Data'!$M$2:$M$6235,$A12,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 492 |
| `Pivot_Summary_1` | `D12` | `=SUM(B12:C12)` | 1,782 |
| `Pivot_Summary_1` | `B13` | `=COUNTIFS('Cleaned_Data'!$M$2:$M$6235,$A13,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 1,546 |
| `Pivot_Summary_1` | `C13` | `=COUNTIFS('Cleaned_Data'!$M$2:$M$6235,$A13,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 803 |
| `Pivot_Summary_1` | `D13` | `=SUM(B13:C13)` | 2,349 |
| `Pivot_Summary_1` | `B14` | `=COUNTIFS('Cleaned_Data'!$M$2:$M$6235,$A14,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 147 |
| `Pivot_Summary_1` | `C14` | `=COUNTIFS('Cleaned_Data'!$M$2:$M$6235,$A14,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 37 |
| `Pivot_Summary_1` | `D14` | `=SUM(B14:C14)` | 184 |
| `Pivot_Summary_1` | `B15` | `=COUNTIFS('Cleaned_Data'!$M$2:$M$6235,"",'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 1 |
| `Pivot_Summary_1` | `C15` | `=COUNTIFS('Cleaned_Data'!$M$2:$M$6235,"",'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 10 |
| `Pivot_Summary_1` | `D15` | `=SUM(B15:C15)` | 11 |
| `Pivot_Summary_1` | `B16` | `=SUM(B2:B15)` | 4,265 |
| `Pivot_Summary_1` | `C16` | `=SUM(C2:C15)` | 1,969 |
| `Pivot_Summary_1` | `D16` | `=SUM(D2:D15)` | 6,234 |
| `Pivot_Summary_2` | `B2` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A2,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 1,077 |
| `Pivot_Summary_2` | `C2` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A2,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 0 |
| `Pivot_Summary_2` | `D2` | `=SUM(B2:C2)` | 1,077 |
| `Pivot_Summary_2` | `E2` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A2,'Cleaned_Data'!$B$2:$B$6235,"Movie",'Cleaned_Data'!$P$2:$P$6235,"minutes")` | 121,226 |
| `Pivot_Summary_2` | `F2` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A2,'Cleaned_Data'!$B$2:$B$6235,"TV Show",'Cleaned_Data'!$P$2:$P$6235,"seasons")` | 0 |
| `Pivot_Summary_2` | `B3` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A3,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 803 |
| `Pivot_Summary_2` | `C3` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A3,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 0 |
| `Pivot_Summary_2` | `D3` | `=SUM(B3:C3)` | 803 |
| `Pivot_Summary_2` | `E3` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A3,'Cleaned_Data'!$B$2:$B$6235,"Movie",'Cleaned_Data'!$P$2:$P$6235,"minutes")` | 85,197 |
| `Pivot_Summary_2` | `F3` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A3,'Cleaned_Data'!$B$2:$B$6235,"TV Show",'Cleaned_Data'!$P$2:$P$6235,"seasons")` | 0 |
| `Pivot_Summary_2` | `B4` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A4,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 644 |
| `Pivot_Summary_2` | `C4` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A4,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 0 |
| `Pivot_Summary_2` | `D4` | `=SUM(B4:C4)` | 644 |
| `Pivot_Summary_2` | `E4` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A4,'Cleaned_Data'!$B$2:$B$6235,"Movie",'Cleaned_Data'!$P$2:$P$6235,"minutes")` | 52,621 |
| `Pivot_Summary_2` | `F4` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A4,'Cleaned_Data'!$B$2:$B$6235,"TV Show",'Cleaned_Data'!$P$2:$P$6235,"seasons")` | 0 |
| `Pivot_Summary_2` | `B5` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A5,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 597 |
| `Pivot_Summary_2` | `C5` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A5,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 0 |
| `Pivot_Summary_2` | `D5` | `=SUM(B5:C5)` | 597 |
| `Pivot_Summary_2` | `E5` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A5,'Cleaned_Data'!$B$2:$B$6235,"Movie",'Cleaned_Data'!$P$2:$P$6235,"minutes")` | 68,049 |
| `Pivot_Summary_2` | `F5` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A5,'Cleaned_Data'!$B$2:$B$6235,"TV Show",'Cleaned_Data'!$P$2:$P$6235,"seasons")` | 0 |
| `Pivot_Summary_2` | `B6` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A6,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 0 |
| `Pivot_Summary_2` | `C6` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A6,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 570 |
| `Pivot_Summary_2` | `D6` | `=SUM(B6:C6)` | 570 |
| `Pivot_Summary_2` | `E6` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A6,'Cleaned_Data'!$B$2:$B$6235,"Movie",'Cleaned_Data'!$P$2:$P$6235,"minutes")` | 0 |
| `Pivot_Summary_2` | `F6` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A6,'Cleaned_Data'!$B$2:$B$6235,"TV Show",'Cleaned_Data'!$P$2:$P$6235,"seasons")` | 743 |
| `Pivot_Summary_2` | `B7` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A7,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 358 |
| `Pivot_Summary_2` | `C7` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A7,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 0 |
| `Pivot_Summary_2` | `D7` | `=SUM(B7:C7)` | 358 |
| `Pivot_Summary_2` | `E7` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A7,'Cleaned_Data'!$B$2:$B$6235,"Movie",'Cleaned_Data'!$P$2:$P$6235,"minutes")` | 28,565 |
| `Pivot_Summary_2` | `F7` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A7,'Cleaned_Data'!$B$2:$B$6235,"TV Show",'Cleaned_Data'!$P$2:$P$6235,"seasons")` | 0 |
| `Pivot_Summary_2` | `B8` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A8,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 0 |
| `Pivot_Summary_2` | `C8` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A8,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 309 |
| `Pivot_Summary_2` | `D8` | `=SUM(B8:C8)` | 309 |
| `Pivot_Summary_2` | `E8` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A8,'Cleaned_Data'!$B$2:$B$6235,"Movie",'Cleaned_Data'!$P$2:$P$6235,"minutes")` | 0 |
| `Pivot_Summary_2` | `F8` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A8,'Cleaned_Data'!$B$2:$B$6235,"TV Show",'Cleaned_Data'!$P$2:$P$6235,"seasons")` | 537 |
| `Pivot_Summary_2` | `B9` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A9,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 0 |
| `Pivot_Summary_2` | `C9` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A9,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 288 |
| `Pivot_Summary_2` | `D9` | `=SUM(B9:C9)` | 288 |
| `Pivot_Summary_2` | `E9` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A9,'Cleaned_Data'!$B$2:$B$6235,"Movie",'Cleaned_Data'!$P$2:$P$6235,"minutes")` | 0 |
| `Pivot_Summary_2` | `F9` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A9,'Cleaned_Data'!$B$2:$B$6235,"TV Show",'Cleaned_Data'!$P$2:$P$6235,"seasons")` | 549 |
| `Pivot_Summary_2` | `B10` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A10,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 273 |
| `Pivot_Summary_2` | `C10` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A10,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 0 |
| `Pivot_Summary_2` | `D10` | `=SUM(B10:C10)` | 273 |
| `Pivot_Summary_2` | `E10` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A10,'Cleaned_Data'!$B$2:$B$6235,"Movie",'Cleaned_Data'!$P$2:$P$6235,"minutes")` | 18,239 |
| `Pivot_Summary_2` | `F10` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A10,'Cleaned_Data'!$B$2:$B$6235,"TV Show",'Cleaned_Data'!$P$2:$P$6235,"seasons")` | 0 |
| `Pivot_Summary_2` | `B11` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A11,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 0 |
| `Pivot_Summary_2` | `C11` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A11,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 210 |
| `Pivot_Summary_2` | `D11` | `=SUM(B11:C11)` | 210 |
| `Pivot_Summary_2` | `E11` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A11,'Cleaned_Data'!$B$2:$B$6235,"Movie",'Cleaned_Data'!$P$2:$P$6235,"minutes")` | 0 |
| `Pivot_Summary_2` | `F11` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A11,'Cleaned_Data'!$B$2:$B$6235,"TV Show",'Cleaned_Data'!$P$2:$P$6235,"seasons")` | 383 |
| `Pivot_Summary_2` | `B12` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A12,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 205 |
| `Pivot_Summary_2` | `C12` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A12,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 0 |
| `Pivot_Summary_2` | `D12` | `=SUM(B12:C12)` | 205 |
| `Pivot_Summary_2` | `E12` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A12,'Cleaned_Data'!$B$2:$B$6235,"Movie",'Cleaned_Data'!$P$2:$P$6235,"minutes")` | 19,836 |
| `Pivot_Summary_2` | `F12` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A12,'Cleaned_Data'!$B$2:$B$6235,"TV Show",'Cleaned_Data'!$P$2:$P$6235,"seasons")` | 0 |
| `Pivot_Summary_2` | `B13` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A13,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 0 |
| `Pivot_Summary_2` | `C13` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A13,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 148 |
| `Pivot_Summary_2` | `D13` | `=SUM(B13:C13)` | 148 |
| `Pivot_Summary_2` | `E13` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A13,'Cleaned_Data'!$B$2:$B$6235,"Movie",'Cleaned_Data'!$P$2:$P$6235,"minutes")` | 0 |
| `Pivot_Summary_2` | `F13` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A13,'Cleaned_Data'!$B$2:$B$6235,"TV Show",'Cleaned_Data'!$P$2:$P$6235,"seasons")` | 207 |
| `Pivot_Summary_2` | `B14` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A14,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 0 |
| `Pivot_Summary_2` | `C14` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A14,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 117 |
| `Pivot_Summary_2` | `D14` | `=SUM(B14:C14)` | 117 |
| `Pivot_Summary_2` | `E14` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A14,'Cleaned_Data'!$B$2:$B$6235,"Movie",'Cleaned_Data'!$P$2:$P$6235,"minutes")` | 0 |
| `Pivot_Summary_2` | `F14` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A14,'Cleaned_Data'!$B$2:$B$6235,"TV Show",'Cleaned_Data'!$P$2:$P$6235,"seasons")` | 186 |
| `Pivot_Summary_2` | `B15` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A15,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 0 |
| `Pivot_Summary_2` | `C15` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A15,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 89 |
| `Pivot_Summary_2` | `D15` | `=SUM(B15:C15)` | 89 |
| `Pivot_Summary_2` | `E15` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A15,'Cleaned_Data'!$B$2:$B$6235,"Movie",'Cleaned_Data'!$P$2:$P$6235,"minutes")` | 0 |
| `Pivot_Summary_2` | `F15` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A15,'Cleaned_Data'!$B$2:$B$6235,"TV Show",'Cleaned_Data'!$P$2:$P$6235,"seasons")` | 265 |
| `Pivot_Summary_2` | `B16` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A16,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 85 |
| `Pivot_Summary_2` | `C16` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A16,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 0 |
| `Pivot_Summary_2` | `D16` | `=SUM(B16:C16)` | 85 |
| `Pivot_Summary_2` | `E16` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A16,'Cleaned_Data'!$B$2:$B$6235,"Movie",'Cleaned_Data'!$P$2:$P$6235,"minutes")` | 9,397 |
| `Pivot_Summary_2` | `F16` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A16,'Cleaned_Data'!$B$2:$B$6235,"TV Show",'Cleaned_Data'!$P$2:$P$6235,"seasons")` | 0 |
| `Pivot_Summary_2` | `B17` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A17,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 0 |
| `Pivot_Summary_2` | `C17` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A17,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 63 |
| `Pivot_Summary_2` | `D17` | `=SUM(B17:C17)` | 63 |
| `Pivot_Summary_2` | `E17` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A17,'Cleaned_Data'!$B$2:$B$6235,"Movie",'Cleaned_Data'!$P$2:$P$6235,"minutes")` | 0 |
| `Pivot_Summary_2` | `F17` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A17,'Cleaned_Data'!$B$2:$B$6235,"TV Show",'Cleaned_Data'!$P$2:$P$6235,"seasons")` | 93 |
| `Pivot_Summary_2` | `B18` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A18,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 62 |
| `Pivot_Summary_2` | `C18` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A18,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 0 |
| `Pivot_Summary_2` | `D18` | `=SUM(B18:C18)` | 62 |
| `Pivot_Summary_2` | `E18` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A18,'Cleaned_Data'!$B$2:$B$6235,"Movie",'Cleaned_Data'!$P$2:$P$6235,"minutes")` | 6,813 |
| `Pivot_Summary_2` | `F18` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A18,'Cleaned_Data'!$B$2:$B$6235,"TV Show",'Cleaned_Data'!$P$2:$P$6235,"seasons")` | 0 |
| `Pivot_Summary_2` | `B19` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A19,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 56 |
| `Pivot_Summary_2` | `C19` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A19,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 0 |
| `Pivot_Summary_2` | `D19` | `=SUM(B19:C19)` | 56 |
| `Pivot_Summary_2` | `E19` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A19,'Cleaned_Data'!$B$2:$B$6235,"Movie",'Cleaned_Data'!$P$2:$P$6235,"minutes")` | 2,523 |
| `Pivot_Summary_2` | `F19` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A19,'Cleaned_Data'!$B$2:$B$6235,"TV Show",'Cleaned_Data'!$P$2:$P$6235,"seasons")` | 0 |
| `Pivot_Summary_2` | `B20` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A20,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 0 |
| `Pivot_Summary_2` | `C20` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A20,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 56 |
| `Pivot_Summary_2` | `D20` | `=SUM(B20:C20)` | 56 |
| `Pivot_Summary_2` | `E20` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A20,'Cleaned_Data'!$B$2:$B$6235,"Movie",'Cleaned_Data'!$P$2:$P$6235,"minutes")` | 0 |
| `Pivot_Summary_2` | `F20` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A20,'Cleaned_Data'!$B$2:$B$6235,"TV Show",'Cleaned_Data'!$P$2:$P$6235,"seasons")` | 164 |
| `Pivot_Summary_2` | `B21` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A21,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 40 |
| `Pivot_Summary_2` | `C21` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A21,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 0 |
| `Pivot_Summary_2` | `D21` | `=SUM(B21:C21)` | 40 |
| `Pivot_Summary_2` | `E21` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A21,'Cleaned_Data'!$B$2:$B$6235,"Movie",'Cleaned_Data'!$P$2:$P$6235,"minutes")` | 3,817 |
| `Pivot_Summary_2` | `F21` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A21,'Cleaned_Data'!$B$2:$B$6235,"TV Show",'Cleaned_Data'!$P$2:$P$6235,"seasons")` | 0 |
| `Pivot_Summary_2` | `B22` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A22,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 0 |
| `Pivot_Summary_2` | `C22` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A22,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 30 |
| `Pivot_Summary_2` | `D22` | `=SUM(B22:C22)` | 30 |
| `Pivot_Summary_2` | `E22` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A22,'Cleaned_Data'!$B$2:$B$6235,"Movie",'Cleaned_Data'!$P$2:$P$6235,"minutes")` | 0 |
| `Pivot_Summary_2` | `F22` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A22,'Cleaned_Data'!$B$2:$B$6235,"TV Show",'Cleaned_Data'!$P$2:$P$6235,"seasons")` | 94 |
| `Pivot_Summary_2` | `B23` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A23,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 0 |
| `Pivot_Summary_2` | `C23` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A23,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 28 |
| `Pivot_Summary_2` | `D23` | `=SUM(B23:C23)` | 28 |
| `Pivot_Summary_2` | `E23` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A23,'Cleaned_Data'!$B$2:$B$6235,"Movie",'Cleaned_Data'!$P$2:$P$6235,"minutes")` | 0 |
| `Pivot_Summary_2` | `F23` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A23,'Cleaned_Data'!$B$2:$B$6235,"TV Show",'Cleaned_Data'!$P$2:$P$6235,"seasons")` | 60 |
| `Pivot_Summary_2` | `B24` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A24,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 0 |
| `Pivot_Summary_2` | `C24` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A24,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 21 |
| `Pivot_Summary_2` | `D24` | `=SUM(B24:C24)` | 21 |
| `Pivot_Summary_2` | `E24` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A24,'Cleaned_Data'!$B$2:$B$6235,"Movie",'Cleaned_Data'!$P$2:$P$6235,"minutes")` | 0 |
| `Pivot_Summary_2` | `F24` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A24,'Cleaned_Data'!$B$2:$B$6235,"TV Show",'Cleaned_Data'!$P$2:$P$6235,"seasons")` | 75 |
| `Pivot_Summary_2` | `B25` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A25,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 0 |
| `Pivot_Summary_2` | `C25` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A25,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 19 |
| `Pivot_Summary_2` | `D25` | `=SUM(B25:C25)` | 19 |
| `Pivot_Summary_2` | `E25` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A25,'Cleaned_Data'!$B$2:$B$6235,"Movie",'Cleaned_Data'!$P$2:$P$6235,"minutes")` | 0 |
| `Pivot_Summary_2` | `F25` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A25,'Cleaned_Data'!$B$2:$B$6235,"TV Show",'Cleaned_Data'!$P$2:$P$6235,"seasons")` | 111 |
| `Pivot_Summary_2` | `B26` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A26,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 18 |
| `Pivot_Summary_2` | `C26` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A26,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 0 |
| `Pivot_Summary_2` | `D26` | `=SUM(B26:C26)` | 18 |
| `Pivot_Summary_2` | `E26` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A26,'Cleaned_Data'!$B$2:$B$6235,"Movie",'Cleaned_Data'!$P$2:$P$6235,"minutes")` | 1,746 |
| `Pivot_Summary_2` | `F26` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A26,'Cleaned_Data'!$B$2:$B$6235,"TV Show",'Cleaned_Data'!$P$2:$P$6235,"seasons")` | 0 |
| `Pivot_Summary_2` | `B27` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A27,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 12 |
| `Pivot_Summary_2` | `C27` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A27,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 0 |
| `Pivot_Summary_2` | `D27` | `=SUM(B27:C27)` | 12 |
| `Pivot_Summary_2` | `E27` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A27,'Cleaned_Data'!$B$2:$B$6235,"Movie",'Cleaned_Data'!$P$2:$P$6235,"minutes")` | 1,106 |
| `Pivot_Summary_2` | `F27` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A27,'Cleaned_Data'!$B$2:$B$6235,"TV Show",'Cleaned_Data'!$P$2:$P$6235,"seasons")` | 0 |
| `Pivot_Summary_2` | `B28` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A28,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 12 |
| `Pivot_Summary_2` | `C28` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A28,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 0 |
| `Pivot_Summary_2` | `D28` | `=SUM(B28:C28)` | 12 |
| `Pivot_Summary_2` | `E28` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A28,'Cleaned_Data'!$B$2:$B$6235,"Movie",'Cleaned_Data'!$P$2:$P$6235,"minutes")` | 1,143 |
| `Pivot_Summary_2` | `F28` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A28,'Cleaned_Data'!$B$2:$B$6235,"TV Show",'Cleaned_Data'!$P$2:$P$6235,"seasons")` | 0 |
| `Pivot_Summary_2` | `B29` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A29,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 10 |
| `Pivot_Summary_2` | `C29` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A29,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 0 |
| `Pivot_Summary_2` | `D29` | `=SUM(B29:C29)` | 10 |
| `Pivot_Summary_2` | `E29` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A29,'Cleaned_Data'!$B$2:$B$6235,"Movie",'Cleaned_Data'!$P$2:$P$6235,"minutes")` | 1,045 |
| `Pivot_Summary_2` | `F29` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A29,'Cleaned_Data'!$B$2:$B$6235,"TV Show",'Cleaned_Data'!$P$2:$P$6235,"seasons")` | 0 |
| `Pivot_Summary_2` | `B30` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A30,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 10 |
| `Pivot_Summary_2` | `C30` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A30,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 0 |
| `Pivot_Summary_2` | `D30` | `=SUM(B30:C30)` | 10 |
| `Pivot_Summary_2` | `E30` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A30,'Cleaned_Data'!$B$2:$B$6235,"Movie",'Cleaned_Data'!$P$2:$P$6235,"minutes")` | 1,089 |
| `Pivot_Summary_2` | `F30` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A30,'Cleaned_Data'!$B$2:$B$6235,"TV Show",'Cleaned_Data'!$P$2:$P$6235,"seasons")` | 0 |
| `Pivot_Summary_2` | `B31` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A31,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 0 |
| `Pivot_Summary_2` | `C31` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A31,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 10 |
| `Pivot_Summary_2` | `D31` | `=SUM(B31:C31)` | 10 |
| `Pivot_Summary_2` | `E31` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A31,'Cleaned_Data'!$B$2:$B$6235,"Movie",'Cleaned_Data'!$P$2:$P$6235,"minutes")` | 0 |
| `Pivot_Summary_2` | `F31` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A31,'Cleaned_Data'!$B$2:$B$6235,"TV Show",'Cleaned_Data'!$P$2:$P$6235,"seasons")` | 10 |
| `Pivot_Summary_2` | `B32` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A32,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 0 |
| `Pivot_Summary_2` | `C32` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A32,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 9 |
| `Pivot_Summary_2` | `D32` | `=SUM(B32:C32)` | 9 |
| `Pivot_Summary_2` | `E32` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A32,'Cleaned_Data'!$B$2:$B$6235,"Movie",'Cleaned_Data'!$P$2:$P$6235,"minutes")` | 0 |
| `Pivot_Summary_2` | `F32` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A32,'Cleaned_Data'!$B$2:$B$6235,"TV Show",'Cleaned_Data'!$P$2:$P$6235,"seasons")` | 23 |
| `Pivot_Summary_2` | `B33` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A33,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 2 |
| `Pivot_Summary_2` | `C33` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A33,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 0 |
| `Pivot_Summary_2` | `D33` | `=SUM(B33:C33)` | 2 |
| `Pivot_Summary_2` | `E33` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A33,'Cleaned_Data'!$B$2:$B$6235,"Movie",'Cleaned_Data'!$P$2:$P$6235,"minutes")` | 166 |
| `Pivot_Summary_2` | `F33` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A33,'Cleaned_Data'!$B$2:$B$6235,"TV Show",'Cleaned_Data'!$P$2:$P$6235,"seasons")` | 0 |
| `Pivot_Summary_2` | `B34` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A34,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 0 |
| `Pivot_Summary_2` | `C34` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A34,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 1 |
| `Pivot_Summary_2` | `D34` | `=SUM(B34:C34)` | 1 |
| `Pivot_Summary_2` | `E34` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A34,'Cleaned_Data'!$B$2:$B$6235,"Movie",'Cleaned_Data'!$P$2:$P$6235,"minutes")` | 0 |
| `Pivot_Summary_2` | `F34` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A34,'Cleaned_Data'!$B$2:$B$6235,"TV Show",'Cleaned_Data'!$P$2:$P$6235,"seasons")` | 1 |
| `Pivot_Summary_2` | `B35` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A35,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 1 |
| `Pivot_Summary_2` | `C35` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A35,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 0 |
| `Pivot_Summary_2` | `D35` | `=SUM(B35:C35)` | 1 |
| `Pivot_Summary_2` | `E35` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A35,'Cleaned_Data'!$B$2:$B$6235,"Movie",'Cleaned_Data'!$P$2:$P$6235,"minutes")` | 87 |
| `Pivot_Summary_2` | `F35` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A35,'Cleaned_Data'!$B$2:$B$6235,"TV Show",'Cleaned_Data'!$P$2:$P$6235,"seasons")` | 0 |
| `Pivot_Summary_2` | `B36` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A36,'Cleaned_Data'!$B$2:$B$6235,"Movie")` | 0 |
| `Pivot_Summary_2` | `C36` | `=COUNTIFS('Cleaned_Data'!$R$2:$R$6235,$A36,'Cleaned_Data'!$B$2:$B$6235,"TV Show")` | 1 |
| `Pivot_Summary_2` | `D36` | `=SUM(B36:C36)` | 1 |
| `Pivot_Summary_2` | `E36` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A36,'Cleaned_Data'!$B$2:$B$6235,"Movie",'Cleaned_Data'!$P$2:$P$6235,"minutes")` | 0 |
| `Pivot_Summary_2` | `F36` | `=SUMIFS('Cleaned_Data'!$O$2:$O$6235,'Cleaned_Data'!$R$2:$R$6235,$A36,'Cleaned_Data'!$B$2:$B$6235,"TV Show",'Cleaned_Data'!$P$2:$P$6235,"seasons")` | 3 |
| `Pivot_Summary_2` | `B37` | `=SUM(B2:B36)` | 4,265 |
| `Pivot_Summary_2` | `C37` | `=SUM(C2:C36)` | 1,969 |
| `Pivot_Summary_2` | `D37` | `=SUM(D2:D36)` | 6,234 |
| `Pivot_Summary_2` | `E37` | `=SUM(E2:E36)` | 422,665 |
| `Pivot_Summary_2` | `F37` | `=SUM(F2:F36)` | 3,504 |

## Answers to Week 1 research questions

### 1. How does the number of titles added change by year, and which years show the largest additions?

The largest addition year is **2019**, with **2,349** titles: **1,546 Movies** and **803 TV Shows**. The workbook compares both types across **13** years with a known addition year. **11** titles have no addition year and appear in the Unknown row.

### 2. Which primary genres appear most often, and how do they vary by type?

Overall, **Dramas** is the most common primary genre, with **1,077** titles (**1,077 Movies** and **0 TV Shows**). The leading Movie genre is **Dramas** with **1,077** Movies; the leading TV Show genre is **International TV Shows** with **570** TV Shows.

Pivot summaries also include duration totals: Movie minutes and TV Show seasons. Formula syntax uses dynamic ranges based on the observed CSV row count and detected column positions.
