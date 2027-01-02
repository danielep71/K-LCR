"""Illustrative derivation: ties and boundaries of the numerical policy, for NUMERICS.md.

It reads assets.csv and flows.csv of the case folder named on the command
line and treats the records whose ID starts with the same letters before the
hyphen as one scenario. Each scenario applies one factor to its outflows, caps
its inflows, divides and compares as the policy says: exact decimals, one
rounding of the reported figures, half-up, and no comparison of a rounded
figure. The factor and the limits are illustrative: it implements no
regulatory rule and its values validate nothing.
"""

import csv
import json
import sys
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

FACTOR = Decimal("0.1")
MINIMUM = Decimal("1")
CAP = Decimal("0.75")
SHARE = Decimal("0.15")
LEVEL_2B = "EU-A-L2B-"


def rows(path: Path) -> list[dict[str, str]]:
    with open(path, encoding="utf-8-sig", newline="") as handle:
        return list(csv.DictReader(handle, delimiter=";"))


def rounded(value: Decimal, unit: str) -> str:
    return format(value.quantize(Decimal(unit), rounding=ROUND_HALF_UP), "f")


def total(items: list[tuple[str, str]], prefix: str) -> Decimal:
    return sum((Decimal(value) for name, value in items if name.startswith(prefix)), Decimal(0))


def scenario(assets: list[tuple[str, str]], flows: list[tuple[str, str]]) -> dict[str, str]:
    """Every outcome of one scenario, by name; items are (category or direction, amount)."""
    buffer, level_2b = total(assets, ""), total(assets, LEVEL_2B)
    outflows, inflows = total(flows, "OUTFLOW") * FACTOR, total(flows, "INFLOW")
    net = outflows - min(inflows, CAP * outflows)
    return {
        "outflows": rounded(outflows, "0.01"),
        "net_outflows": rounded(net, "0.01"),
        "ratio": rounded(buffer / net, "0.000001") if net else "none",
        "below_minimum": "yes" if buffer < MINIMUM * net else "no",
        "binds": "yes" if inflows > CAP * outflows else "no",
        "exceeds_limit": "yes" if level_2b > SHARE * buffer else "no",
    }


def main(argument: str) -> None:
    folder = Path(argument)
    assets: dict[str, list[tuple[str, str]]] = {}
    flows: dict[str, list[tuple[str, str]]] = {}
    for row in rows(folder / "assets.csv"):
        assets.setdefault(row["asset_id"].split("-")[0], []).append((row["category"], row["market_value"]))
    for row in rows(folder / "flows.csv"):
        flows.setdefault(row["flow_id"].split("-")[0], []).append((row["direction"], row["amount"]))
    outputs = []
    for name in sorted(assets.keys() | flows.keys()):
        for outcome, value in scenario(assets.get(name, []), flows.get(name, [])).items():
            key = "value" if value[0].isdigit() else "text"
            outputs.append({"quantity": f"illustrative_{name.lower()}_{outcome}", key: value})
    print(json.dumps({"outputs": outputs}))


if __name__ == "__main__":
    main(sys.argv[1])
