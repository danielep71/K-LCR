# 🧮 Parameter sets, results and diagnostics

**Contract version 2 · Parameter sets version 1, results version 2 · Layout only: no regulatory value is established here**

This contract defines what surrounds a calculation: the **parameter set** a run
uses, and the **result** it produces, with its records and diagnostics.
[parameter-result-contract.json](parameter-result-contract.json) is its
machine-readable form, and `tools/check_parameters.py` its reference
validator. Inputs follow the [input contract](DATA_CONTRACT.md).

Passing this contract means that a file is complete and well formed. It does
not mean that a value is the right regulatory value, or that a result is
correct: that is for the calculation contracts and the independent cases
planned in [VALIDATION_PLAN.md](VALIDATION_PLAN.md).

## 🧩 Parameter sets

A parameter set holds every value a profile needs, each with its source. Its
identifier names its source edition (`EU-LCR-DA-2022-07-08`,
`BASEL-LCR-2019-12-15`), and a set never changes once a result has used it: a
corrected value or a new edition is a new set, recorded with its own SHA-256
in the result's lineage.

| Field | Content |
| --- | --- |
| `schema`, `parameter_set_version` | `klcr-parameter-set`, version `1` |
| `parameter_set`, `profile` | The set's identifier, which must be the one of its profile |
| `status` | `illustrative`: values chosen for synthetic fixtures only; `sourced`: every value read in its source and verified against its locator |
| `verified_on` | The verification date; required when `sourced`, absent otherwise |
| `source_register_version`, `categories_version` | The versions of [SOURCES.md](SOURCES.md) and [categories.json](categories.json) the set covers |
| `factors` | Exactly one entry per in-scope category of the profile, except the categories whose treatment is `exclusion`, which have none |
| `limits` | Exactly one entry per limit of the profile |

Each **factor** has a `category`, a `kind` (`haircut` for liquid assets,
`outflow_rate` for outflows, `inflow_rate` for inflows), a `value`, a `source`
and a `locator`. The source is `SRC-01` or `SRC-02` for the EU profile, and
`SRC-06` for Basel.

A Basel category marked as a national discretion also has a
`discretion_choice`, which records whose choice the value is (A07). There is
no default value and no fallback to the other profile.

Each **limit** has an `id`, a `value`, and the `source` and `locator` the
contract fixes for it:

| Profile | Limit | Locator |
| --- | --- | --- |
| EU | `LCR-MINIMUM` | `SRC-02` Art. 4(2) |
| EU | `LEVEL1-MINIMUM-SHARE` | `SRC-02` Art. 17(1)(a) |
| EU | `LEVEL1-EXCL-EHQCB-MINIMUM-SHARE` | `SRC-02` Art. 17(1)(b) |
| EU | `LEVEL2B-MAXIMUM-SHARE` | `SRC-02` Art. 17(1)(c) |
| EU | `INFLOW-CAP` | `SRC-02` Art. 33(1) |
| Basel | `LCR-MINIMUM` | `SRC-06` LCR20.5 |
| Basel | `LEVEL2-MAXIMUM-SHARE` | `SRC-06` LCR30.34 |
| Basel | `LEVEL2B-MAXIMUM-SHARE` | `SRC-06` LCR30.33 |
| Basel | `INFLOW-CAP` | `SRC-06` LCR40.77 |

Values are decimal fractions written as JSON strings, such as `"0.25"` for
one quarter. They are never percentages, never floating-point numbers, and
they have at most 15 significant digits. A factor is at most `1`.

No `sourced` parameter set exists yet. The illustrative sets in
`tests/parameters/` serve the fixtures only, and every result calculated with
them carries the `CALC-ILLUSTRATIVE` diagnostic.

## 📤 Results

I approved result version 2 on 2027-01-02 (#260). It replaces version 1, which
the validator refuses. Nothing writes a result yet: #257 and #263 do.

A run writes its result in two files, side by side:

| File | Content |
| --- | --- |
| `result.json` | Status, lineage, figures, components and diagnostics |
| `records.csv` | One row for each input record, in the format of the [input files](DATA_CONTRACT.md#-file-format) |

| Field of `result.json` | Content |
| --- | --- |
| `schema`, `result_version` | `klcr-result`, version `2` |
| `status` | `calculated`; `rejected`: the run was refused before the calculation; `failed`: the calculation could not complete |
| `illustrative` | `true` when the parameter set is illustrative |
| `lineage` | What the result was calculated from and with |
| `figures` | Only when `calculated`: every figure of the profile |
| `components` | Only when `calculated`: one object for each category that has records |
| `diagnostics` | Every diagnostic, each with `code`, `severity`, `message` and `refs`, the records or limits it concerns |

A `rejected` or `failed` result has no figures, no components and no
`records.csv`, and names its error diagnostic. A `calculated` result has no
error diagnostic. Earlier outputs are never left as if current.

### Lineage

| Field | Given | Content |
| --- | --- | --- |
| `run_fingerprint`, `input_contract_version`, `categories_version`, `source_register_version` | Always | The run's fingerprint, and the versions of the input contract, the categories and the source register |
| `parameter_set` | Always | The identifier of the set, which names the source edition |
| `code_commit` | Always | The commit the workbook was built from |
| `run_timestamp` | Always | The host's local date and time, `YYYY-MM-DDTHH:MM:SS`; left out of every comparison of results |
| `parameter_set_sha256` | When known | The SHA-256 of the set's file |
| `run_id`, `profile`, `reporting_date`, `reporting_currency`, `perimeter_type`, `perimeter_id` | When known | As in `run.csv` |
| `records_sha256`, `records_count` | When calculated | The SHA-256 of `records.csv` and its number of records |

A calculated result has every field. A rejected or failed one leaves out a
field *when known* that it could not establish, for example because `run.csv`
cannot be read; it never writes it blank.

**`code_commit`.** The synchronization script will write the commit it builds
from into a small generated module of the workbook, which is not in the
repository. A build from changed files gives the commit followed by
`-modified`, and a build without Git gives `unknown`. Both carry the warning
`CALC-CODE-UNIDENTIFIED`.

### Figures

Amounts are in the reporting currency with 2 decimal places, and the ratio is
a fraction with 6, each rounded once, half-up ([NUMERICS.md](NUMERICS.md)).
Every figure is zero or more. Held amounts are after haircut. The field `from`
of [parameter-result-contract.json](parameter-result-contract.json) names the
figures and limits that each derived figure comes from.

**EU profile (`SRC-02`)**

| Figure | Meaning | Locator |
| --- | --- | --- |
| `level1_excl_ehqcb`, `level1_ehqcb`, `level2a`, `level2b` | Amount held, by level; Level 1 apart from and in extremely high quality covered bonds. Sum of components | Annex I para 2; Art. 9 |
| `adjusted_level1_excl_ehqcb`, `adjusted_level1_ehqcb`, `adjusted_level2a`, `adjusted_level2b` | The same after the unwind | Annex I para 3; Art. 17(2) |
| `limit_total`, `limit_level1_excl_ehqcb`, `limit_level1`, `limit_level1_level2a` | The four amounts of which the least is taken | Annex I para 4(e) to (h) |
| `excess_liquid_assets` | The sum of the adjusted amounts less that least amount | Annex I para 4 |
| `liquidity_buffer` | Assets held less the excess | Annex I para 2 |
| `outflows`, `inflows` | Weighted totals, the inflows before the cap. Sum of components | Art. 22; Art. 32 |
| `inflow_cap`, `inflows_after_cap` | The most that inflows can offset, and the lesser of inflows and cap | Art. 33(1) |
| `net_outflows` | Net liquidity outflows, in the form of [PD-02](../DECISIONS.md#-decisions-of-v030---architecture-and-regulatory-alignment) | Annex II |
| `lcr` | Buffer over net outflows | Art. 4(1) |
| `surplus`, `shortfall` | Buffer against `LCR-MINIMUM` times net outflows; at least one of the two is zero | Art. 4(2) |

**Basel profile (`SRC-06`)**

The cash-flow figures, `lcr`, `surplus` and `shortfall` have the same names
and meaning, with the locators LCR40.1 and LCR40.77 (cap) and LCR20.5 (ratio
and minimum). The buffer figures exist only in this profile, because Basel
states two caps and an adjustment formula (I03):

| Figure | Meaning | Locator |
| --- | --- | --- |
| `level1`, `level2a`, `level2b` | Amount held, by level. Sum of components | LCR30.38 |
| `adjusted_level1`, `adjusted_level2a`, `adjusted_level2b` | The same after the unwind | LCR30.37 |
| `adjustment_15_cap`, `adjustment_40_cap` | The two adjustments, for the caps on Level 2B and on Level 2 | LCR30.39 |
| `liquidity_buffer` | Stock of HQLA: assets held less the two adjustments | LCR30.38 |

### Components

| Field | Content |
| --- | --- |
| `category` | The category's code |
| `figure` | The figure the category feeds: a held amount, `outflows` or `inflows` |
| `amount`, `excluded` | The exact totals of the included and of the excluded records |
| `factor` | What the amount is multiplied by: 1 less the haircut for an asset, the rate for a flow, `0` for a category whose treatment is exclusion |
| `weighted` | `amount` times `factor`, exact |

### `records.csv`

The columns, in this order, are
`file;record_id;category;amount;included;reason;factor;weighted;figure`. The
records of `assets.csv` come first, then those of `flows.csv`, in input order.

- `file` is `assets` or `flows`, and `record_id` the `asset_id` or `flow_id`.
- `amount` is the `market_value` or `amount` of the input, and `factor` the one
  of the component. `weighted` is their product, exact.
- `included` is `Y` or `N`. An included record has no `reason` and names the
  `figure` it feeds. An excluded one has a reason, `weighted` 0 and no
  `figure`.
- The reason is `CALC-CATEGORY-EXCLUDED` for a category whose treatment is
  exclusion; otherwise `CALC-ASSET-EXCLUDED` for an asset and
  `CALC-OUTSIDE-HORIZON` for a flow. The result carries the diagnostic of each
  reason it uses.

### Reconciliation

Three equalities hold exactly, with no tolerance:

1. For each category, `amount` plus `excluded` is the input total that the
   input validator gives.
2. `amount`, `excluded` and `weighted` of each component are the sums over its
   records.
3. Each figure that components feed is the sum of their `weighted`, rounded
   once.

### In the workbook

Not built yet (#257, #263):

| Sheet | Shows | After a rejected or failed run |
| --- | --- | --- |
| `Results` | Status, lineage and figures | Status, lineage and the error; every figure cell is empty |
| `LineCalc` | The components, then the records | Empty |
| `Checks` | The input findings and the diagnostics | The findings and the error diagnostic |

When the records do not fit below the components, `LineCalc` shows the
components only and says that the records are in `records.csv`.

## 🩺 Diagnostics

| Code | Severity | Meaning |
| --- | --- | --- |
| `CALC-INPUT-REJECTED` | error | The input contract reported findings; their codes are listed |
| `CALC-RUN-IDENTITY` | error | The profile, parameter set, register version or reporting date asked for differs from `run.csv`; the run is rejected |
| `CALC-PARAMETER-SET-INVALID` | error | The parameter set does not pass its contract |
| `CALC-PARAMETER-SET-PROFILE` | error | The parameter set belongs to another profile or edition than the run |
| `CALC-ZERO-NET-OUTFLOWS` | error | Net outflows are zero, so no ratio is given |
| `CALC-NEGATIVE-ADJUSTED-AMOUNT` | error | The unwind gives a negative adjusted amount, so no buffer is given (PD-13) |
| `CALC-INTERNAL` | error | An unexpected condition stopped the calculation |
| `CALC-ILLUSTRATIVE` | warning | The parameter set is illustrative: the result is not a regulatory figure |
| `CALC-BELOW-MINIMUM` | warning | The ratio is below the profile's minimum requirement |
| `CALC-CODE-UNIDENTIFIED` | warning | The workbook was not built from a known, unchanged commit |
| `CALC-ASSET-EXCLUDED` | info | A holding with `requirements_met` `N` is left out of the buffer |
| `CALC-OUTSIDE-HORIZON` | info | An item maturing after the 30-day horizon is left out |
| `CALC-CATEGORY-EXCLUDED` | info | Records of a category whose treatment is exclusion are left out |
| `CALC-COMPOSITION-LIMIT` | info | A composition limit of the buffer binds |
| `CALC-INFLOW-CAP` | info | The inflow cap binds |

## 🔐 Immutability and repeatability

- A result is bound to its inputs and configuration by its lineage. The run
  fingerprint covers the input contract, the categories and the input files;
  the parameter set has its own SHA-256; the code commit identifies the
  implementation.
- The same lineage must always give the same result, apart from
  `run_timestamp`. A result whose lineage
  differs is a different result, never an update of an earlier one.

## 🚦 Validator findings

`tools/check_parameters.py --file <json>` checks a parameter set or a result.
It reads the `records.csv` beside a calculated result, and `--run <folder>`
also compares the result with the input it was calculated from:

- **Parameter sets:** `PAR-HEADER`, `PAR-FACTOR`, `PAR-FACTOR-CATEGORY`,
  `PAR-FACTOR-DUPLICATE`, `PAR-FACTOR-MISSING`, `PAR-VALUE`, `PAR-SOURCE`,
  `PAR-DISCRETION`, `PAR-LIMIT`.
- **Results:** `RES-HEADER`, `RES-LINEAGE`, `RES-FIGURES` (figures and
  components), `RES-RECORDS` (`records.csv`), `RES-DIAGNOSTIC`, `RES-STATUS`,
  `RES-ILLUSTRATIVE` and `RES-RECONCILIATION`, the three equalities. The first
  of them is tested only with `--run`. A result whose form has a finding is not
  reconciled.

`tests/parameters/` holds valid and invalid examples, with the findings each
must give in [expected.json](../../tests/parameters/expected.json). A change to
`data-contract.json` or `categories.json` changes the fingerprint in the
calculated examples; the finding names the new one. The
`parameter-result-contract` gate of `tools/check.py` runs them.

## 🚫 What this contract does not check

- Whether a value is the one its locator states: that is the verification a
  `sourced` set records.
- Whether a factor is the one of the parameter set, or whether the derived
  figures, such as the buffer, the net outflows and the ratio, are right: that
  belongs to the calculation contracts and the planned cases of
  [VALIDATION_PLAN.md](VALIDATION_PLAN.md).
