import { Lifetime } from '@office/draw/editor'
import { z } from 'zod'
import { feature, type Feature } from './feature-record.ts'
function mount() {
  const lifetime = new Lifetime()
  const actions = new WeakMap<HTMLElement, () => void>()
  lifetime.listen<WindowEventMap, 'pagehide'>(window, 'pagehide', (event) => {
    if (!event.persisted) lifetime.close()
  })
  lifetime.listen<DocumentEventMap, 'click'>(document, 'click', (event) => {
    if (event.target instanceof Element) {
      const button = event.target.closest('button')
      if (button) actions.get(button)?.()
    }
  })
  const get = (id: string) => {
    const target = document.getElementById(id)
    if (target === null) throw Error('Unknown control ' + id)
    return target
  }
  const [revision, rows] = z.tuple([z.string(), z.array(feature)]).parse(JSON.parse(get('snapshot').textContent))
  function make<K extends keyof HTMLElementTagNameMap>(tag: K, value = '', style = '') {
    const node = document.createElement(tag)
    node.textContent = value
    node.className = style
    return node
  }
  const choice = (label: string, action: () => void, selected = false) => {
    const button = make('button', label, selected ? 'picked' : '')
    actions.set(button, action)
    return button
  }
  const value = (id: string) => {
    const input = get(id)
    if (input instanceof HTMLInputElement || input instanceof HTMLSelectElement) return input
    throw Error('Expected filter ' + id)
  }
  const chip = (label: string) => make('span', label, 'pill ' + label)
  function inspect(item: Feature) {
    const dialog = get('card')
    if (!(dialog instanceof HTMLDialogElement)) throw Error('Missing details')
    const info = get('details')
    get('identifier').textContent = item.id + ' · ' + item.product
    info.replaceChildren(
      make('h2', item.name),
      make('p', item.family + ' · ' + item.scope + ' · ' + item.owner),
      chip(item.status),
      chip(item.tested),
      chip(item.gate),
      chip(item.published),
    )
    info.append(make('h3', 'Acceptance'), make('p', item.criterion), make('h3', 'Still needed'))
    if (item.gaps.length === 0) info.append(make('p', 'Review the evidence for full coverage before release.'))
    for (const missing of item.gaps) info.append(chip(missing))
    if (item.related.length > 0) {
      info.append(make('h3', 'Linked requirements'))
      for (const id of item.related) {
        const target = rows.find((row) => row.id === id)
        if (target) info.append(choice(id, () => inspect(target)))
      }
    }
    const tests = make('ul')
    for (const label of item.evidence) tests.append(make('li', label))
    info.append(make('h3', 'Linked cases · ' + item.evidence.length), tests)
    if (!dialog.open) dialog.showModal()
    dialog.scrollTop = 0
  }
  const tabs = ['Roadmap', 'V1', 'Deferred', 'Original', 'Supporting', 'Everything']
  const sizes = 24
  const colors = [
    '#dcebf3',
    '#4dd8ab',
    '#79b7ff',
    '#ffa573',
    '#d099e0',
    '#e6c974',
    '#ec8c87',
    '#8ebedf',
    '#91dfa4',
    '#7ec9cc',
    '#f4bb97',
    '#c6a9d9',
  ]
  const names = ['All products', ...new Set(rows.map((row) => row.product))]
  function start() {
    let product = 'All products',
      tab = 'Roadmap',
      page = 0
    const category = (item: Feature) =>
      tab === 'Everything' ||
      (tab === 'Roadmap' ? item.scope === 'V1' || item.scope === 'Deferred' : item.scope === tab)
    function show(reset = true) {
      if (reset) page = 0
      const domain = rows.filter(category)
      const nav = get('products')
      for (const entry of nav.querySelectorAll('button')) entry.remove()
      for (const [n, name] of names.entries()) {
        const subset = n === 0 ? rows : rows.filter((row) => row.product === name)
        const button = choice(
          name,
          () => {
            product = name
            if (!subset.some(category)) tab = 'Everything'
            show()
          },
          name === product,
        )
        const dot = make('i')
        dot.style.setProperty('--accent', colors[n % colors.length] ?? '#fff')
        button.prepend(dot)
        button.append(make('b', String(subset.length)))
        nav.append(button)
      }
      get('tabs').replaceChildren(
        ...tabs.map((label) =>
          choice(
            label,
            () => {
              tab = label
              show()
            },
            label === tab,
          ),
        ),
      )
      get('title').textContent = product
      const selected = domain.filter((item) => product === 'All products' || item.product === product)
      const q = value('search').value.trim().toLowerCase()
      const found = selected.filter(
        (item) =>
          (value('family').value === '' || value('family').value === item.family) &&
          (value('build').value === '' || value('build').value === item.status) &&
          (value('tests').value === '' || value('tests').value === item.tested) &&
          [item.name, item.id, item.product, item.family, item.criterion].join(' ').toLowerCase().includes(q),
      )
      get('explain').textContent =
        tab === 'Roadmap'
          ? 'Product features in scope for the first beta and the deferred backlog.'
          : tab === 'Original'
            ? 'Original requirements and their linked test results.'
            : tab === 'Supporting'
              ? 'Commands, formulas, chart families and shared engineering requirements.'
              : tab === 'Deferred'
                ? 'Deferred until the first beta is complete.'
                : tab === 'V1'
                  ? 'The 210 roadmap features already underway at the start of V1.'
                  : 'All registered requirements, including overlapping scopes.'
      const stats = get('stats')
      stats.replaceChildren()
      const count = (label: string, total: number) => {
        const tile = make('div', label)
        tile.append(make('strong', total.toLocaleString('en-US')))
        stats.append(tile)
      }
      count('Requirements', found.length)
      count('Partial builds', found.filter((row) => row.status === 'Partial').length)
      count('Linked cases passed', found.filter((row) => row.tested === 'Passed').length)
      count('Released', found.filter((row) => row.published !== 'Unreleased').length)
      const results = get('list')
      const labels = make('div', '', 'grid head')
      for (const label of ['Feature', 'Implementation', 'Linked tests', 'Release']) labels.append(make('span', label))
      results.replaceChildren(labels)
      const first = page * sizes
      for (const item of found.slice(first, first + sizes)) {
        const row = choice('', () => inspect(item))
        row.className = 'grid'
        const name = make('span')
        name.append(make('b', item.name), make('small', [item.id, item.product, item.scope].join(' · ')))
        row.append(name)
        for (const state of [item.status, item.tested, item.published]) {
          const cell = make('span')
          cell.append(chip(state))
          row.append(cell)
        }
        row.append(make('i', '›'))
        results.append(row)
      }
      if (found.length === 0)
        results.append(make('p', 'No matches. Reset filters or choose another inventory.', 'empty'))
      get('range').textContent =
        found.length > 0 ? first + 1 + '–' + Math.min(found.length, first + sizes) + ' of ' + found.length : '0 results'
      get('previous').toggleAttribute('disabled', page === 0)
      get('next').toggleAttribute('disabled', first + sizes >= found.length)
    }
    get('sha').textContent = revision
    const published = rows.filter((row) => row.published !== 'Unreleased')
    if (published.length > 0) get('published').textContent = published.length + ' released'
    actions.set(get('close'), () => {
      const dialog = get('card')
      if (dialog instanceof HTMLDialogElement) dialog.close()
    })
    const filters: readonly [string, 'status' | 'family' | 'tested'][] = [
      ['build', 'status'],
      ['family', 'family'],
      ['tests', 'tested'],
    ]
    for (const [id, key] of filters) {
      for (const label of [...new Set(rows.map((row) => row[key]))].sort()) get(id).append(make('option', label))
      lifetime.listen<HTMLElementEventMap, 'change'>(get(id), 'change', () => show())
    }
    lifetime.listen<HTMLElementEventMap, 'input'>(get('search'), 'input', () => show())
    actions.set(get('clear'), () => {
      for (const name of ['build', 'family', 'tests', 'search']) value(name).value = ''
      product = names[0] ?? 'All products'
      tab = 'Roadmap'
      show()
    })
    const move = (n: number) => {
      page += n
      show(false)
      get('tabs').scrollIntoView()
    }
    actions.set(get('previous'), () => move(-1))
    actions.set(get('next'), () => move(1))
    show()
  }
  start()
}
mount()
