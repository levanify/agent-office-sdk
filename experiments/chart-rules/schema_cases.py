from collections import defaultdict
from copy import deepcopy
from hashlib import sha256
from zipfile import ZipFile

from lxml import etree as xml

X = '{http://www.w3.org/2001/XMLSchema}'
C = '{http://schemas.openxmlformats.org/drawingml/2006/chart}'
P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
TYPES = '{http://schemas.openxmlformats.org/package/2006/content-types}Types'
RELS = '{http://schemas.openxmlformats.org/package/2006/relationships}Relationships'
CHART_EX = '{http://schemas.microsoft.com/office/drawing/2014/chartex}chartSpace'
MC = '{http://schemas.openxmlformats.org/markup-compatibility/2006}'
RELEASES = {
    'OfficeOpenXML-XMLSchema-Transitional.zip': 'd34187520749998af306faf1b730e568b0ca6d88ad24638a407c0a9bb4ca04fc',
    'OpenPackagingConventions-XMLSchema.zip': 'e5a0a7c1f43ac8b8f66d850f48545c2ead09f6d632bb8539fab79962c7fd55df',
}


def load_schemas(folder, archives):
    for path in archives:
        if sha256(path.read_bytes()).hexdigest() != RELEASES.get(path.name):
            raise ValueError(f'Expected the fifth edition schema archive {path.name}')
        with ZipFile(path) as source:
            source.extractall(folder)
    validators = {}
    for name in ('pml', 'dml-chart', 'opc-contentTypes', 'opc-relationships'):
        tree = xml.parse(str(folder / (name + '.xsd')))
        validators[tree.getroot().get('targetNamespace')] = xml.XMLSchema(tree)
    return validators, xml.parse(str(folder / 'dml-chart.xsd'))


def required_root(key):
    if key == '[Content_Types].xml':
        return TYPES
    if key.endswith('.rels'):
        return RELS
    if key == 'ppt/presentation.xml':
        return P+'presentation'
    folder = key.rpartition('/')[0]
    names = {'ppt/slides': 'sld', 'ppt/slideLayouts': 'sldLayout', 'ppt/slideMasters': 'sldMaster'}
    if folder in names:
        return P+names[folder]
    return None


def baseline(deck, validators, newer):
    charts = []
    with ZipFile(deck) as package:
        required = {'[Content_Types].xml', '_rels/.rels', 'ppt/presentation.xml', 'ppt/_rels/presentation.xml.rels'}
        missing = required.difference(package.namelist())
        if missing:
            raise ValueError(f'{deck.name} missing package parts: {sorted(missing)}')
        slides = 0
        for key in sorted(package.namelist()):
            if not key.endswith(('.xml', '.rels')):
                continue
            root = xml.fromstring(package.read(key))
            expected = required_root(key)
            if expected is not None and root.tag != expected:
                raise ValueError(f'{deck.name} {key} expected {expected}, found {root.tag}')
            if expected == P+'sld':
                slides += 1
            for alt in root.iter(MC+'AlternateContent'):
                fallback = alt.find(MC+'Fallback')
                if not newer or fallback is None or len(fallback) != 1:
                    raise ValueError(f'{deck.name} unexpected alternate content')
                alt.getparent().replace(alt, deepcopy(fallback[0]))
            schema = validators.get(xml.QName(root).namespace)
            if schema is not None and not schema.validate(root):
                raise ValueError(f'{deck.name} {key} {schema.error_log.last_error}')
            if root.tag == C+'chartSpace':
                charts.append((key, root))
            if root.tag == CHART_EX:
                charts.append((key, None))
    if slides != 1:
        raise ValueError(f'{deck.name} expected one slide')
    if len(charts) != 1 or (charts[0][1] is None) != newer:
        raise ValueError(f'{deck.name} expected a single chart of the right kind')
    return charts[0]


def definitions(schema):
    names = defaultdict(set)
    for el in schema.iter(X+'element'):
        if el.get('name') and el.get('type'):
            names[el.get('name')].add(el.get('type'))
    classes = {el.get('name'): el for el in schema.findall(X+'complexType')}
    enums = {el.get('name'): [v.get('value') for v in el.iter(X+'enumeration')]
             for el in schema.findall(X+'simpleType')}
    defaults = {('numFmt', 'sourceLinked'): 'true'}
    declared = {}
    for name, kinds in names.items():
        if len(kinds) != 1:
            continue
        kind = next(iter(kinds))
        if kind not in classes:
            continue
        declared[C+name] = [(a.get('name'), a.get('type'), a.get('default', defaults.get((name, a.get('name')))))
                            for a in classes[kind].findall(X+'attribute') if a.get('name')]
    return declared, enums


def values(kind, enums):
    if kind == 'xsd:boolean':
        return ['0', 'false', '1', 'true', 'yes']
    if kind == 'xsd:unsignedInt':
        return ['-1', '0', '2147483647', '2147483648', '4294967295', '4294967296', '1.5']
    if enums.get(kind):
        return [*enums[kind], 'invalid']
    return []


def changes(root, declared, enums):
    for node in list(root.iter()):
        if not node.tag.startswith(C) or node.tag in (C+'ext', C+'extLst'):
            continue
        if any(a.tag == C+'ext' for a in node.iterancestors()):
            continue
        location = root.getroottree().getpath(node)
        for key, kind, default in declared.get(node.tag, []):
            old = node.get(key)
            for val in [None, *values(kind, enums)]:
                if val == old:
                    continue
                trial = deepcopy(node)
                if val is None:
                    del trial.attrib[key]
                else:
                    trial.set(key, val)
                equivalent = False
                if kind == 'xsd:boolean':
                    on = {'1': True, 'true': True, '0': False, 'false': False}
                    left = old if old is not None else default
                    right = val if val is not None else default
                    equivalent = left in on and right in on and on[left] == on[right]
                yield node, trial, location+'/@'+key, 'omit' if val is None else 'set='+val, equivalent
        if node is root:
            continue
        yield node, None, location, 'drop', False
        yield node, deepcopy(node), location, 'repeat', False
        after = node.getnext()
        if after is not None and after.tag.startswith(C) and after.tag != node.tag:
            yield node, after, location, 'swap-next', False


def cases(root, schema, declared, enums):
    def encode():
        return xml.tostring(root, encoding='unicode')
    seen = {sha256(encode().encode()).digest()}
    for node, replacement, location, op, same in changes(root, declared, enums):
        parent = node.getparent()
        if parent is None:
            raise ValueError('Unexpected mutation of the root')
        index = parent.index(node)
        if op in ('repeat', 'swap-next'):
            if op == 'swap-next':
                parent.remove(replacement)
            parent.insert(index, replacement)
        elif replacement is None:
            parent.remove(node)
        else:
            parent.replace(node, replacement)
        text = encode()
        digest = sha256(text.encode()).digest()
        if digest not in seen:
            seen.add(digest)
            valid = schema.validate(root)
            if same and not valid:
                raise ValueError(f'Invalid Boolean control at {location}')
            yield location, op, text, valid, same
        if op == 'repeat':
            parent.remove(replacement)
        elif op == 'swap-next':
            parent.remove(replacement)
            parent.insert(index+1, replacement)
        elif replacement is None:
            parent.insert(index, node)
        else:
            parent.replace(replacement, node)
