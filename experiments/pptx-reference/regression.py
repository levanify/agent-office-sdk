"""Pin each known discrepancy separately, including recoveries."""

import json


def lines(value):
    return (
        "{\n"
        + ",\n".join(
            "  " + json.dumps(key) + ": " + json.dumps(item, ensure_ascii=False)
            for key, item in value.items()
        )
        + "\n}\n"
    )


def signatures(data):
    inventory = {}
    for deck, result in data.items():
        inventory[deck] = result["diagnostics"]
        for row in result["pages"]:
            key = f"{deck}/{row['page']}"
            inventory[key] = [row["anchors"], row["probes"]]
            for output in ("pdf", "png"):
                inventory[f"{key}/{output}"] = row[output]
            for group in row["words"]:
                inventory[f"{key}/words/{group['region']}"] = group["issues"]
    return inventory


def changed(data, baseline):
    current = signatures(data)
    return sorted(k for k in baseline.keys() | current.keys() if current.get(k) != baseline.get(k))
