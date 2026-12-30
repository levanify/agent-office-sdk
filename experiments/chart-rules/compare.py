import argparse
from collections import Counter
import json
import os
from hashlib import sha256
from pathlib import Path
import subprocess
from tempfile import TemporaryDirectory

from lxml import etree as xml

from schema_cases import C, baseline, cases, definitions, load_schemas

HERE = Path(__file__).resolve().parent
MODERN = {'funnel', 'treemap', 'sunburst'}


def known_cases():
    labels = {
        'doughnut': {'doughnutChart/c:ser/c:dLbls/c:dLbl/c:showPercent': '44%'},
        'line': {f'lineChart/c:ser[{i}]/c:dLbls/c:dLbl/c:showSerName': f'Series {i}' for i in (1, 2)},
    }
    return {
        f'{kind}-created /c:chartSpace/c:chart/c:plotArea/c:{path}/@val {operation}': lost
        for kind, paths in labels.items()
        for path, lost in paths.items()
        for operation in ('omit', 'set=true')
    }


KNOWN = known_cases()
COVERAGE = 'a750ffadd74b329c9bd98f38a2bab2db7b01f910a45399d19fc25f865b07f2d0'


def run_sdk(deck, part, requests, folder):
    batch = folder / 'input.json'
    batch.write_text(json.dumps(requests), encoding='utf-8')
    results = json.loads(subprocess.check_output([
        'bun', '--no-env-file', '--no-install', str(HERE / 'sdk.mjs'), str(deck), part, str(batch)
    ]))
    if [r['id'] for r in results] != [r['id'] for r in requests]:
        raise ValueError(f'{deck.name} incomplete SDK result')
    return results


def compare(deck, part, root, schema, declarations, folder):
    original = xml.tostring(root)
    requests = []
    for location, operation, text, valid, same in cases(root, schema, *declarations):
        key = f'{deck.stem} {location} {operation}'
        requests.append(dict(id=key, xml=text, valid=valid, equivalent=same))
    if not requests or xml.tostring(root) != original:
        raise ValueError(f'{deck.name} empty batch or a mutation leaked')
    if len({case['id'] for case in requests}) != len(requests):
        raise ValueError(f'{deck.name} duplicate case ID')
    replies = run_sdk(deck, part, requests, folder)
    for request, reply in zip(requests, replies, strict=True):
        text = request['xml']
        if 'saved' in reply:
            def canonical(s):
                return xml.tostring(xml.fromstring(s.encode()), method='c14n')
            if canonical(reply.pop('saved')) != canonical(text):
                raise ValueError(f"Changed XML tree at {reply['id']}")
        if request['equivalent'] != ('same' in reply):
            raise ValueError(f"Missing drawing comparison at {reply['id']}")
        yield dict(**reply, valid=request['valid'])


def run(args, folder):
    validators, chart_types = load_schemas(folder, [args.transitional, args.packaging])
    declarations = definitions(chart_types)
    files = sorted(args.decks.glob('*.pptx'))
    created = {file.name.removesuffix('-created.pptx') for file in files if file.name.endswith('-created.pptx')}
    expected = {f'{kind}-{stage}.pptx' for kind in created for stage in ('created', 'edited')}
    if len(created) != 27 or not MODERN <= created or {f.name for f in files} != expected:
        raise ValueError('Expected all 27 original and edited PPTX pairs')
    selected = []
    for deck in files:
        kind, stage = deck.stem.rsplit('-', 1)
        part, root = baseline(deck, validators, kind in MODERN)
        if root is not None and stage == 'created':
            selected.append((deck, part, root))
    print('Validated 54 exports. Comparing', len(selected), 'classic chart families.', flush=True)
    counts = Counter()
    drawings = Counter()
    failures = []
    omissions = Counter()
    identifiers = []
    with args.report.open('x', encoding='utf-8') as out:
        for deck, part, root in selected:
            for r in compare(deck, part, root, validators[C[1:-1]], declarations, folder):
                identifiers.append((r['id'], r['valid'], 'same' in r))
                counts[r['valid'], bool(r['faults'])] += 1
                if r['id'].endswith(' omit'):
                    omissions[r['valid']] += 1
                    if r['valid'] == bool(r['faults']):
                        raise ValueError(f"Changed attribute omission verdict at {r['id']}")
                if 'same' in r:
                    drawings[r['same']] += 1
                    if r['faults']:
                        raise ValueError(f"Rejected an equivalent spelling at {r['id']}")
                    if not r['same']:
                        failures.append(r['id'])
                        lost = KNOWN.get(r['id'])
                        if lost and Counter(r['before']) != Counter(r['after']) + Counter([lost]):
                            raise ValueError(f"Unexpected text change at {r['id']}")
                print(json.dumps(r, sort_keys=True), file=out)
    print('Distinct chart part mutations:', counts.total())
    for valid in [True, False]:
        print('XSD', 'valid' if valid else 'invalid', 'SDK flagged', counts[valid, True],
              'SDK clear', counts[valid, False])
    print('Attribute omissions in agreement:', omissions.total())
    print('Equivalent Boolean drawings:', drawings[True], 'same,', drawings[False], 'different')
    for failure in failures[:10]:
        print('Known mismatch' if failure in KNOWN else 'New mismatch', failure)
    fingerprint = sha256(json.dumps(sorted(identifiers), separators=(',', ':')).encode()).hexdigest()
    print('Coverage fingerprint:', fingerprint)
    if fingerprint != COVERAGE:
        raise ValueError('Changed case inventory or XSD verdicts. Compare report IDs before updating coverage.')
    expected = set() if os.environ.get('OFFICE_OOXML_STRICT') == '1' else set(KNOWN)
    if set(failures) != expected:
        print('New mismatches:', sorted(set(failures) - expected)[:10])
        print('Recovered cases to remove:', sorted(expected - set(failures)))
        return 1
    return 0


if __name__ == '__main__':
    parser = argparse.ArgumentParser()
    for name in ('decks', 'transitional', 'packaging', 'report'):
        parser.add_argument(name, type=Path)
    with TemporaryDirectory() as folder:
        raise SystemExit(run(parser.parse_args(), Path(folder)))
