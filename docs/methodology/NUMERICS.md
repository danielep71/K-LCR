# 🔢 Numerical policy

**Exact sums · Decimal arithmetic · One rounding · No tolerance**

This document states how K-LCR represents, sums, compares, rounds and writes
numbers in VBA. I took its four main decisions on 2027-01-02 (#262,
[DECISIONS.md](../DECISIONS.md#-numerical-policy--2027-01-02)). It is a rule for
the calculation that #257 and the later issues build: nothing applies it yet,
and the [prototype](../PROTOTYPE.md) does not follow it. It settles arithmetic
only; it makes no figure regulatory or validated.

## 📜 Rules

| Topic | Rule | Reason |
| --- | --- | --- |
| Sums of amounts | Exact, digit by digit, on the decimal text of the [input contract](DATA_CONTRACT.md): one total for each group of records that gets the same treatment. `LCR_API_Reconcile` already sums this way | The order of the records cannot change an exact sum. A `Double` sum in record order changes when the records are reversed |
| Arithmetic after the sums | VBA `Decimal`, a `Variant` made only by `CDec`, for every product, difference, minimum, limit and quotient. The [house style](../VBA_HOUSE_STYLE.md#numeric-types-and-units) records the exception | Amounts and factors are decimal numbers: `Decimal` holds them exactly, `Double` does not hold 0.1 |
| Factors and limits | Read from their decimal text straight into `Decimal`, never through a percentage, a cell or a `Double` constant | The value used is the value written in the parameter set |
| Order of operations | Multiply first, divide last; a fraction such as 15/85 is a product and then one division | A quotient is the only operation that may not end; it is correct to 28 digits |
| Comparisons with a threshold | On the exact figures, before any rounding, and without dividing: a ratio is below the minimum when `buffer < minimum × net outflows`; a share exceeds its limit when `part > limit × whole` | No rounded figure and no quotient decides a threshold, so the result is exact |
| At the threshold | A ratio equal to the minimum meets it. A cap or a limit that is reached and takes nothing away does not bind, and gives no diagnostic | The figures are the same on both sides of the equality |
| Zero net outflows | `CALC-ZERO-NET-OUTFLOWS` when net outflows equal zero exactly; then no ratio is given | An exact zero never appears as a tiny number, so no ratio is infinite or arbitrary |
| Rounding | None in the calculation. Each reported figure is rounded once from its exact value: amounts to 2 decimal places, the ratio to 6 as a fraction (`1.947899` is 194.7899%). The weighted amounts of components and records are written exactly, not rounded | A rounding error cannot pass from one figure to the next, and a validator can add the components up without a tolerance |
| Rounding mode | Half-up: a tie goes away from zero, so 0.125 becomes 0.13. `Round` of VBA is not used, because it rounds a tie to the even digit | `ROUND` in an Excel cell gives the same figure, so a reader can check it |
| Negative amounts | No floor at zero: a negative adjusted amount stops the calculation ([PD-13](../DECISIONS.md#-decisions-of-v030---architecture-and-regulatory-alignment)) | Decided on 2026-12-29; #272 carries it out |
| Internal checks | A reconciliation compares exact values and accepts no difference. The 0.01 of the prototype is not carried over | With exact arithmetic any difference is an error |

Two consequences:

- **A rounded ratio can show the minimum and still be below it.** An exact
  ratio of 0.9999996 is reported as `1.000000` with `CALC-BELOW-MINIMUM`; the
  message of the diagnostic says that the comparison uses the unrounded
  figures.
- **Components add up exactly, figures after one rounding.** A component of
  0.125 is written as `0.125`. The sum of the exact components, rounded once,
  is the figure; two rounded figures need not add up to a third.

## 📐 Precision

`Decimal` holds up to 28 digits, and at most 28 of them after the separator. A
product or a sum beyond that is rounded without notice, possibly to zero. So
the implementation counts, before each sum and product, the **places** the
exact result needs: its digits before the separator plus its decimal places,
zeros after the separator included.

| Operation | Digits before the separator | Decimal places |
| --- | --- | --- |
| Product | The sum of those of the two factors | The sum of those of the two factors |
| Sum or difference | The larger of the two, plus 1 | The larger of the two |

A result that needs more than 26 places stops the calculation with
`CALC-INTERNAL` before any digit is lost. An exact total that `Decimal` cannot
read stops it in the same way. A total of 1,000,000 amounts of up to 13 digits
before the separator and 2 after needs 21, which leaves room for a factor and a
limit of 2 decimal places each; an amount of `0.0000000000000000000000000001`,
which the input contract accepts, stops the run.

Two places stay free for the formula of `SRC-02` Annex I para 4, which
multiplies by 100/30, 100/60 and 100/85. Such a quotient may not end and is then
correct to 28 digits. It cannot change a comparison: reduced, its divisor is 3
or 17, so it differs from every number with `p` decimal places by at least
1/17 of a unit of place `p`, while its error is below 1/100 of that unit.

The ratio divides by any amount, so a quotient correct to 28 digits can fall on
the wrong side of a tie. It is therefore rounded with an exact comparison: the
quotient gives the six decimal places below it, `low`, and the reported ratio is
`low + 0.000001` when `buffer ≥ (low + 0.0000005) × net outflows`, otherwise
`low`. The product follows the limit of places above.

LibreOffice on Linux has no `CDec`. The components that use `Decimal` can
therefore be executed only in Excel, and a change to them needs a run there
before it is merged.

## 🌍 Locale

The supported host may use a decimal comma, where `CDec("1.5")` does not read
one and a half.

- **Reading.** A number is read from its digits: the period is removed, `CDec`
  reads the digits alone and the result is divided by the power of ten of its
  decimal places. `CDbl`, `CDec` and `CCur` are never given a text with a
  separator.
- **Writing.** A number in a file, a log or a message has a period, no
  thousands separator and no exponent. The separator `CStr` gives is found
  from `CStr(1.5)` and replaced. `Format$` is used only for what the user sees
  on a sheet.
- **Dates.** A date is read from the year, month and day of `YYYY-MM-DD` with
  `DateSerial`, and written from `Year`, `Month` and `Day`. `CDate` and
  `DateValue` are not used.

## 📏 Tolerances for comparing with a reference

| Quantity | Reference | `absolute` | `relative` |
| --- | --- | --- | --- |
| Amounts and `lcr` | `illustrative` or `independent` | `0` | `0` |
| Amounts and `lcr` | `published`, printed rounded | Half a unit of the last printed digit | `0` |

The expected value of an `illustrative` or `independent` case is rounded with
this policy from its full precision. When an external implementation gives
fewer correct digits than that, the case states its own bound and the reason.
`lcr_spec.py` and the prototype keep the bounds they have: the policy does not
apply to them.

## 🧪 Ties and boundaries

The `illustrative` case
[`illustrative-eu-numerics`](../../tests/cases/illustrative-eu-numerics/expected.json)
holds the fixtures, and `tests/derivations/illustrative_numerics.py` derives
them with exact decimals. Its factor and limits are illustrative.

| Scenario | Exact value | Expected |
| --- | --- | --- |
| `TIEA`, `TIEB`, `TIEC` | 0.125, 0.135 and 1.005 | 0.13, 0.14 and 1.01 |
| `TIED` | 0.124 | 0.12 |
| `RTIE` | A ratio of 1.0000005 | 1.000001 |
| `MIN` | A ratio of 1 from three products by 0.1 | 1.000000, not below the minimum; in `Double` it would be |
| `LOW` | A ratio of 0.9999996 | 1.000000, below the minimum |
| `ZERO` | Net outflows of 0 | No ratio |
| `CAP` | Inflows equal to the cap | The cap does not bind; net outflows 0.075, reported as 0.08 |
| `SHARE` | A share equal to its limit | Not exceeded; in `Double` it would be |
| `OVER` | A share above its limit | Exceeded |

#257 runs the same scenarios through the VBA code.

## ⏱️ Measurement

`tests/host/TEST_LCR_Numerics.bas` sums 1,000,000 synthetic weighted amounts
with each option, in record order and reversed, and
`tools/Run-KLCR-NumericsMeasure.ps1` runs it in Excel. I ran it on 2027-01-02
at commit `3695966`, in Excel 16.0 (build 20625), 64-bit, on Windows 11 with a
decimal comma; the log is in #262. The exact sum is 19,576,698,972,866.229.

| Option | Error of the sum, in record order and reversed | Same sum reversed | `sum / reversed sum` reaches 1 both ways | Seconds |
| --- | --- | --- | --- | --- |
| `Double` in record order | −1.131 and −1.081 | No | No | 0.02 |
| `Double` sorted by value | +0.048 | Yes | Yes | 0.9 to 1.1 |
| `Double` with a compensated sum | +0.0015 | Yes, for these records | Yes | 0.05 to 0.06 |
| `Decimal` by record | 0 | Yes | Yes | 0.3 |
| Exact totals by factor, then `Double` | +0.0015 | Yes, by construction | Yes | 6.1 to 7.0 |
| Exact totals by factor, then `Decimal` (this policy) | 0 | Yes, by construction | Yes | 1.9 |

An independent Python computation gives the same sums digit for digit.
Each time is for one pass over the records (the two fastest options are timed
over ten passes), not for a run of the calculation.

In the same run `Round` on a `Decimal` gave 0.12 for 0.125, half-even, as it
does on a `Double`; the half-up rule of this policy gave 0.13 for 0.125, 0.14
for 0.135 and 1.01 for 1.005.
