# Humidity instrument review

Companion to `humidity_replacement_evidence.csv`. Sections 1 to 3 were applied to the station TOMLs on 2026-12-14. Files that were not a current station name or duplicated another station (KPC, SCO, TAS, THU, ZAC, ZAK, NUK, UPE, CEN, EGP1, QAS_USF) were removed. No Excel file was modified.

**How to read the evidence**

- *replaced*: a sheet, the status sheet, or the equipment workbook's install year says so.
- A new Rotronic **assembly** with an empty HygroClip field counts as a probe change (*medium*), as you decided.
- *low* from Excel colour: no record of the visit outcome; the HygroClip cell shows a planned replacement (your choice to count it).
- *possible*: indirect evidence only.
- *conflict*: sources disagree; your call.
- A probe year in Excel makes a change *high* confidence. The day is taken from the visit log.
- On Vaisala stations a Lufft swap is not counted as a humidity change.
- TOMLs have no upper/lower field, so a change at one level only is listed with its level.

## 1. Splits that evidence says did not happen

| File | Old TOML date | Strength | Evidence | Status |
|---|---|---|---|---|
| CEN1 | 2021-07-24 | weak | Analytical boundary only, no documentation; left a 19-day last period (user decision 2026-12-15). | removed |
| CEN1 | 2022-07-24 | strong | CEN1 record ends 2021-08-12. | removed |
| CEN1 | 2023-07-24 | strong | CEN1 record ends 2021-08-12. | removed |
| CEN1 | 2024-07-24 | strong | CEN1 record ends 2021-08-12. | removed |
| CEN1 | 2025-07-24 | strong | CEN1 record ends 2021-08-12. | removed |
| CEN2 | 2026-06-09 | strong | Only the Lufft was swapped; Vaisala (the RH sensor) unchanged. | removed |
| CP1 | 2023-05-25 | medium | same visit as 2023-06-19 (replacement confirmed by the 2023 field report). | removed |
| CP1 | 2023-06-15 | medium | same visit as 2023-06-19 (replacement confirmed by the 2023 field report). | removed |
| DY2 | 2024-05-12 | strong | 2024-05-20 sheet: not replaced. | removed |
| DY2 | 2024-06-19 | strong | 2024-05-20 sheet: not replaced. | removed |
| FRE | 2019-09-01 | medium | Not documented in any sheet; removed on your instruction 2026-12-15. | removed |
| FRE | 2022-09-01 | strong | Status sheet: same 2021 probe at the 2022, 2023 and 2024 visits. | removed |
| FRE | 2023-09-01 | strong | Status sheet: same 2021 probe at the 2022, 2023 and 2024 visits. | removed |
| FRE | 2025-01-01 | medium | No visit between 2024-04-21 and the documented 2025-04 swap. | removed |
| HUM | 2023-06-19 | medium | Date replaced by the 2023-06-30 visit date (your decision 2026-12-15). | removed |
| HUM | 2026-06-06 | strong | Only Lufft swapped and Vaisala shield; Vaisala sensors unchanged. | removed |
| JAR | 2022-08-03 | strong | Sheet: HygroClip N; workbook keeps 2020 through 2025. | removed |
| KAN_B | 2015-09-01 | strong | Workbook 2016: probe still 2014. | removed |
| KAN_B | 2025-01-01 | strong | Status sheet: still the 2024 probe at the 2025-08-31 visit. | removed |
| KAN_L | 2013-09-01 | strong | Workbook: probe year 2012 through the 2016 sheet. | removed |
| KAN_L | 2014-09-01 | strong | Workbook: probe year 2012 through the 2016 sheet. | removed |
| KAN_L | 2015-09-01 | strong | Workbook: probe year 2012 through the 2016 sheet. | removed |
| KAN_L | 2024-01-01 | medium | No record of a change before the v2 decommissioning (your decision 2026-12-15). | removed |
| KAN_L | 2025-01-01 | strong | KAN_L v2 was decommissioned 2024-08-24. | removed |
| KAN_L | 2026-01-01 | strong | KAN_L v2 was decommissioned 2024-08-24. | removed |
| KAN_M | 2014-09-01 | strong | Workbook: probe year 2013 through the 2016 sheet. | removed |
| KAN_M | 2015-09-01 | strong | Workbook: probe year 2013 through the 2016 sheet. | removed |
| KAN_M | 2024-01-01 | strong | Status sheet: still the 2023 probe at the 2024-08-27 visit. | removed |
| KAN_M | 2026-01-01 | medium | Yearly boundary removed (your decision 2026-12-15); the 2025-08-26 change is documented. | removed |
| KAN_Tv3 | 2024-07-01 | medium | No visit between May 2024 and May 2025. | removed |
| KPC_L | 2013-09-01 | strong | Workbook: same 2012 probe until the 2016 swap. | removed |
| KPC_L | 2014-09-01 | strong | Workbook: same 2012 probe until the 2016 swap. | removed |
| KPC_L | 2015-09-01 | strong | Workbook: same 2012 probe until the 2016 swap. | removed |
| KPC_L | 2022-05-28 | strong | Workbook 2025: v2 probe still 2019. 2022-05-28 is the v3 installation. | removed |
| KPC_L | 2023-09-01 | strong | Workbook 2025: v2 probe still 2019. 2022-05-28 is the v3 installation. | removed |
| KPC_L | 2024-09-01 | strong | Workbook 2025: v2 probe still 2019. 2022-05-28 is the v3 installation. | removed |
| KPC_U | 2013-09-01 | strong | Workbook: same 2012 probe until the 2016 swap. | removed |
| KPC_U | 2014-09-01 | strong | Workbook: same 2012 probe until the 2016 swap. | removed |
| KPC_U | 2015-09-01 | strong | Workbook: same 2012 probe until the 2016 swap. | removed |
| KPC_U | 2022-05-28 | strong | 2022 sheet 'Not changed'; workbook 2025 still 2019. | removed |
| KPC_U | 2023-09-01 | strong | 2022 sheet 'Not changed'; workbook 2025 still 2019. | removed |
| KPC_U | 2024-09-01 | strong | 2022 sheet 'Not changed'; workbook 2025 still 2019. | removed |
| LYN_L | 2020-01-01 | medium | Removed on your instruction 2026-12-15. | removed |
| LYN_L | 2026-08-20 | weak | Assumed date only; removed on your instruction 2026-12-15. | removed |
| LYN_T | 2020-01-01 | medium | Removed on your instruction 2026-12-15 (station installed 2021-09-01). | removed |
| MIT | 2010-09-01 | strong | Removed on your instruction 2026-12-15. | removed |
| MIT | 2016-08-13 | strong | Removed on your instruction 2026-12-15. | removed |
| NAU | 2022-09-01 | strong | Workbook 2023: sensors still 2021. | removed |
| NEM | 2023-07-01 | strong | Workbook 2024: sensors still 2022. | removed |
| NEM | 2025-07-01 | strong | Status sheet: sensors still 2024 at the 2025-06-13 visit. | removed |
| QAS_A | 2013-08-15 | medium | Removed on your instruction 2026-12-15: one instrument for the whole period. | removed |
| QAS_A | 2014-08-23 | medium | Workbook 2015 (column QAS_A/M): probe still 2013. | removed |
| QAS_L | 2012-09-01 | strong | Workbook 2013: probe still the 2011 one. | removed |
| QAS_L | 2014-08-23 | strong | Workbook 2015: probe still the 2013 one. | removed |
| QAS_Lv3 | 2025-09-02 | strong | 2025 sheet: T/hum shipped N, replaced N. | removed |
| QAS_Mv3 | 2024-09-01 | strong | 2024 sheet: T/hum not replaced. | removed |
| QAS_U | 2014-08-22 | medium | Workbook 2015: probe still the 2013 one (the 2014 form itself is ambiguous). | removed |
| QAS_Uv3 | 2024-08-27 | strong | 2024 sheets: T/hum N, HygroClip N. | removed |
| QAS_Uv3 | 2024-09-01 | strong | 2024 sheets: T/hum N, HygroClip N. | removed |
| SCO_L | 2014-08-09 | strong | Confirmed by you: not changed in 2014 (kept serial 60835530). Also in SCO.toml. | removed |
| SCO_U | 2014-08-10 | strong | Confirmed by you: not changed in 2014 (kept serial 60837623). Also in SCO.toml. | removed |
| SDM | 2025-05-19 | strong | Upper Lufft swapped; Vaisala (the RH sensor) not replaced. | removed |
| SWC | 2021-09-01 | strong | Workbook keeps year 2020 through 2025. | removed |
| SWC | 2022-08-02 | strong | Sheet: HygroClip N; workbook keeps 2020 through 2025. | removed |
| TAS_L | 2016-08-12 | strong | Removed on your instruction 2026-12-15. | removed |
| THU | 2023-05-31 | strong | THU_L entry only: HygroClip was not in the 2023 shipment. | file removed |
| TUN | 2023-12-20 | medium | No visit between June 2023 and June 2024. | removed |

## 2. Splits moved to the documented date

| File | Old TOML date | Documented date | Note | Status |
|---|---|---|---|---|
| CEN2 | 2022-07-01 | 2022-06-17 |  | moved |
| CEN2 | 2024-07-01 | 2024-05-15 | Vaisala installation | moved |
| CP1 | 2025-05-25 | 2025-05-09 | duplicate of the 2025-05-08 split; one visit only | moved |
| EGP | 2024-06-11 | 2025-06-14 | Vaisala installation; nothing changed in 2024 (confirmed by you) | moved |
| EGP1 | 2024-06-11 | 2025-06-14 | Vaisala installation; nothing changed in 2024 (confirmed by you) | file removed |
| FRE | 2021-09-01 | 2021-07-27 |  | moved |
| HUM | 2024-06-19 | 2024-05-21 | Vaisala installation | moved |
| KAN_B | 2023-01-01 | 2023-08-20 |  | moved |
| KAN_B | 2024-01-01 | 2024-08-22 |  | moved |
| KAN_L | 2012-09-01 | 2012-08-22 |  | moved |
| KAN_L | 2018-01-01 | 2018-08-29 | assembly changed, HygroClip field left empty | moved |
| KAN_L | 2023-01-01 | 2023-08-22 | guessed (v3 install visit, blue cell) | moved |
| KAN_Lv3 | 2024-01-01 | 2024-08-23 |  | moved |
| KAN_M | 2012-09-01 | 2012-05-03 |  | moved |
| KAN_M | 2018-01-01 | 2018-08-29 | assembly changed, HygroClip field left empty | moved |
| KAN_M | 2023-01-01 | 2023-08-22 |  | moved |
| KAN_M | 2025-01-01 | 2025-08-26 |  | moved |
| KAN_U | 2012-09-01 | 2012-05-03 | guessed, same trip as KAN_M | moved |
| KAN_U | 2013-09-01 | 2013-04-28 |  | moved |
| KAN_U | 2014-09-01 | 2014-08-14 | guessed, no logged visit | moved |
| KAN_U | 2015-09-01 | 2015-05-04 |  | moved |
| KAN_U | 2018-09-01 | 2018-08-28 | logged visit | moved |
| KPC_L | 2012-09-01 | 2012-07-19 |  | moved |
| KPC_U | 2012-09-01 | 2012-07-19 |  | moved |
| NEM | 2022-07-01 | 2022-06-20 |  | moved |
| NEM | 2024-07-01 | 2024-05-16 | Vaisala installation | moved |
| NEM | 2026-07-01 | 2026-06-05 |  | moved |
| QAS_L | 2011-09-01 | 2011-08-10 |  | moved |
| QAS_L | 2013-09-01 | 2013-08-16 |  | moved |
| TUN | 2026-06-11 | 2026-06-19 |  | moved |
| ZAC_L | 2012-04-05 | 2012-04-15 | check the day on the sheet | moved |
| ZAC_U | 2012-07-01 | 2012-04 | exact day not legible | moved |

## 3. Changes still not in the TOMLs (sources disagree or evidence is indirect)

The documented changes were added; each new period has its source and confidence in the TOML.

| File | Date | Level | Verdict | Confidence | Source | TOML boundary that year | Note |
|---|---|---|---|---|---|---|---|
| MIT | 2016-08-13 | single | replaced | low | equipment workbook colour + visit log | - | replacement planned, not confirmed (HygroClip cell blue: routine replacement) |
| MIT | 2021-09-04 | single | conflict | low | sheet MIT_2021 | - | HygroClip shipped; workbook still gives 2019 afterwards |
| QAS_A | 2013-08-15 | single | replaced | low | equipment workbook colour + visit log | - | replacement planned, not confirmed (HygroClip cell blue: routine replacement) |
| QAS_U | 2017-08-24 | single | replaced | low | equipment workbook colour + visit log | 2017-05-24 | replacement planned, not confirmed (HygroClip cell orange: unknown, buy or take from pool) |
| QAS_Uv3 | 2021-09-02 | single | conflict | low | sheet QAS_U_2021 | - | 'Lufft replaced' written; workbook 2022 gives Lufft 2020 |
| TAS_A | 2018-09-01 | single | possible | medium | sheet TAS_A_2019 + visit log | - | serials found in 2019 are newer than June 2018 |
| TAS_L | 2016-08-12 | single | replaced | low | equipment workbook colour + visit log | - | replacement planned, not confirmed (HygroClip cell blue: routine replacement) |
| THU_L | 2024-05-10 | single | conflict | low | workbook vs status | - | workbook gives HygroClip 2024; status sheet still 2022 |
| UPE_U | 2013-08-05 | single | conflict | low | workbook | - | sheets disagree: 2009 vs 2013 |

## 4. Visits in 2011 or earlier with nothing recorded

Not turned into instrument changes (your choice). Test them in the data.

- **KAN_L**: 2009-04-02, 2010-05-15, 2011-06-03
- **KAN_M**: 2009-04-03, 2010-05-15, 2011-04-20
- **NUK_L**: 2008-07-30, 2009-08-24, 2010-07-25
- **NUK_N**: 2011-08-23
- **NUK_U**: 2008-07-30, 2009-08-24, 2010-07-23, 2011-08-23
- **QAS_L**: 2008-08-07, 2009-08-31
- **QAS_U**: 2009-08-31, 2010-07-20, 2011-08-11
- **SCO_L**: 2010-07-26
- **SCO_U**: 2010-07-26
- **TAS_U**: 2010-08-06
- **UPE_U**: 2011-07-29

## 5. TOML splits with no evidence either way

Mostly placeholders (1 January, 1 July, 1 September). Do not treat them as instrument changes.

- **CEN1**: 2018-07-24, 2019-07-24, 2020-07-24
- **FRE**: 2017-09-01, 2018-09-01, 2020-09-01
- **KAN_B**: 2016-09-01, 2019-09-01, 2020-09-01, 2022-01-01, 2026-01-01
- **KAN_L**: 2009-09-01, 2010-09-01, 2011-09-01, 2023-08-22
- **KAN_Lv3**: 2025-01-01, 2026-01-01
- **KAN_M**: 2009-09-01, 2010-09-01, 2011-09-01
- **KAN_U**: 2010-09-01, 2011-09-01, 2016-09-01, 2017-09-01, 2019-09-01, 2021-09-01, 2022-09-01
- **KPC_L**: 2009-09-01, 2010-09-01, 2025-09-01
- **KPC_U**: 2009-09-01, 2010-09-01, 2011-09-01, 2025-09-01
- **LYN_L**: 2021-08-20, 2022-08-27, 2023-08-20, 2024-08-20, 2025-08-20
- **LYN_T**: 2022-08-27, 2023-08-20
- **MIT_B**: 2025-01-01, 2026-01-01
- **QAS_L**: 2008-09-01, 2009-09-01
- **QAS_U**: 2017-05-24
- **TAS_U**: 2009-09-01, 2010-09-01

## 6. Source conflicts and other things to check

- **CEN2 2022-06-17** (one level): sheet: lower replaced, upper reused; workbook says the reverse.
- **MIT 2021-09-04** (single): HygroClip shipped; workbook still gives 2019 afterwards.
- **NSE 2022-06-23** (upper): sheet: upper replaced; workbook 2023 still gives 2021.
- **QAS_Lv3 2024-09-01** (single): ticked replaced, but workbook 2025 still gives Lufft 2023.
- **QAS_Uv3 2021-09-02** (single): 'Lufft replaced' written; workbook 2022 gives Lufft 2020.
- **SWC_O 2024-08-20** (upper): box struck through; workbook gives 2024.
- **THU_L 2024-05-10** (single): workbook gives HygroClip 2024; status sheet still 2022.
- **TUN 2026-06-19** (upper): upper not ticked; status gives 2026.
- **UPE_U 2013-08-05** (single): sheets disagree: 2009 vs 2013.
- **ZAC_U** (was ZAK_T): the April 2012 sheet has a blank date field; 2012-04-15 (same observers as on the ZAK_M sheet) was assumed.
- **Year-only changes** are dated 1 July in the TOMLs (`..._day_assumed`).
- **TAS_U**: serial 5502517 now sits on the period from 2014-08-03; the sheet shows one more digit.
- **ZAK_S**: sheet records a new assembly and probe on 2015-04-27; no TOML carries this name.
- **FRE**: workbooks give installation 2021-07-27, but FRE.toml has periods from 2016-05-07. Check where the data start.
- **TAS_A / TAS_Av3**: the v3 Lufft went in on 2024-09-11 (cable missing on 09-09); TAS_Av3.toml starts 2024-09-03.
- **QAS_U**: TOML has 2017-05-24 but the visit log has 2017-08-24.
