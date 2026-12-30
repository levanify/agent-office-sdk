"""Static visual review with no remote assets."""

from html import escape

STYLE = """
*{box-sizing:border-box}body{margin:auto;max-width:1820px;padding:24px;background:#f1f4f7;color:#142c42;
font:15px/1.5 -apple-system,BlinkMacSystemFont,Arial,sans-serif}a{color:#125582}h1,h2,p{margin:0 0 10px}
h1{font-size:29px;letter-spacing:-.7px}header{margin-bottom:20px}section{padding:20px;background:white;
border:1px solid #dce3eb;border-radius:12px;margin:18px 0}summary{cursor:pointer}
nav{display:flex;gap:10px;flex-wrap:wrap}nav a{font-weight:bold}h2{font-size:19px}
.bad{color:#a13920}.ok{color:#00695c}figure{margin:0;min-width:0}img{display:block;width:100%;border:1px solid #dde4ed}
figcaption{font-size:13px;font-weight:600;padding-bottom:6px}small{color:#4a627a}
.pair{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:14px;margin:12px 0}
details{margin:10px 0}summary{color:#155780}table{border-collapse:collapse;width:100%}td,th{text-align:left;padding:5px;border-bottom:1px solid #e3e8ed}
@media(max-width:750px){body,section{padding:10px}.pair{display:block}figure{margin-bottom:10px}}
"""

TITLES = {
    "exhibits": ["Maturity wall", "Cash bridge", "Price and volume", "Valuation ranges", "Peer intervals"],
    "labels": ["Peak value", "Linked format", "Fiscal year", "Series name", "Revenue share"],
    "stress": ["Growth regression", "Sales and margin", "Debt on a logarithmic scale"],
}


def panel(deck, page):
    i = page["page"]
    title = TITLES[deck][i - 1]
    status = '<span class="ok">Checks match</span>' if page["passed"] else '<span class="bad">Review</span>'

    def image(kind, caption):
        file = f"{deck}/{kind}-{i}.png"
        return (
            f'<figure><figcaption>{caption}</figcaption><a href="{file}">'
            f'<img loading="lazy" alt="{caption}" src="{file}"></a></figure>'
        )

    output = [f'<section id="{deck}-{i}"><h2>{title} · {status}</h2>']
    changes = [
        f"<tr><td>{group['region']}</td><td>{action}</td><td>{escape(text)}</td><td>{x}, {y}</td></tr>"
        for group in page["words"]
        for action, text, x, y in group["issues"]
    ]
    if changes:
        output.append(
            f"<details><summary>{len(changes)} unmatched PDF words or positions</summary>"
            "<table><tr><th>Region</th><th>Change</th><th>Word</th><th>Centre in pt</th></tr>"
            + "".join(changes)
            + "</table></details>"
        )
    for key in ["pdf", "png"]:
        if page[key]:
            output.append(
                f"<p><b>{key.upper()} mark checks failed</b> · {escape(', '.join(page[key]))}</p>"
            )
    if page["warnings"]:
        output.append("<p>SDK PNG warnings · " + escape(" · ".join(page["warnings"])) + "</p>")
    fresh = "png_delta_percent" in page
    left = image("powerpoint", "Microsoft PowerPoint · PDF") if fresh else image("pdf", "AgentOffice · PDF")
    output.append('<div class="pair">' + left + image("sdk", "AgentOffice · PNG") + "</div>")
    if fresh:
        output.append("<details><summary>Inspect both exports and highlighted differences</summary>")
        output.append(
            '<div class="pair">'
            + image("pdf", "AgentOffice · PDF")
            + image("sdk", "AgentOffice · PNG")
            + "</div>"
        )
        output.append(
            '<div class="pair">'
            + "".join(
                image(
                    "delta-" + key,
                    f"{key.upper()} versus PowerPoint · {page[key + '_delta_percent']}% of pixels",
                )
                for key in ("pdf", "png")
            )
            + "</div></details>"
        )
    output.append(
        f"<small>{page['anchors']} reference words · {page['probes']} marks per format · "
        f'<a href="{deck}/sdk.pdf#page={i}">SDK PDF</a> · <a href="#top">Back to top</a></small></section>'
    )
    return "".join(output)


def report(folder, data):
    pages = [(deck, page) for deck, row in data.items() for page in row["pages"]]
    count = sum(not row["passed"] for _, row in pages)
    fresh = "png_delta_percent" in pages[0][1]
    mode = (
        "Red marks show changed pixels for review only."
        if fresh
        else "Using recorded PowerPoint measurements. Both images below come from AgentOffice."
    )
    html = [
        '<!doctype html><html lang="en"><meta charset="utf-8">',
        '<meta name="viewport" content="width=device-width,initial-scale=1">',
        f'<title>Financial chart comparisons</title><style>{STYLE}</style><body id="top">',
        f"<header><h1>{count} of {len(pages)} slides need review</h1>",
        f"<p>PDF words and positions · PDF and PNG geometry · {mode}</p>",
        '<p><a href="results.json">Measurements and file hashes</a></p><nav>',
    ]
    for deck, row in data.items():
        html.append(f'<a href="#{deck}-1">{deck.title()}</a>')
    html.append("</nav></header>")
    for deck, row in data.items():
        ref = row["reference"]
        html.append(f'<h2>{deck.title()} · <a href="{deck}/{deck}.pptx">Editable PPTX</a></h2>')
        html.append(
            f"<p>{escape(ref['build'])} · macOS {escape(ref['macOS'])} · {escape(', '.join(ref['fonts']))}</p>"
        )
        if fresh:
            html.append(f'<a href="{deck}/native.pdf">PowerPoint PDF</a>')
        html.append(f' <a href="{deck}/diagnostics.json">SDK diagnostics</a>')
        for key in ("faults", "pdf"):
            for warning in row["diagnostics"][key]:
                html.append(f"<p>{key} · {escape(str(warning))}</p>")
        html.extend(panel(deck, page) for page in row["pages"])
    (folder / "index.html").write_text("".join(html) + "</body></html>")
