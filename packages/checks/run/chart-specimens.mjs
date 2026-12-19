import { ok, equal } from 'node:assert/strict'
import { mkdirSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { isRefusal } from '@office/core'
import { deck, emptyDeck, readDeck, writeDeck } from '@office/deck'
import { shelfContext } from '@office/draw'
import { OfficePackage } from '@office/ooxml'

const output = process.argv[2]
if (!output) throw new Error('Choose a folder for the three specimen decks')
mkdirSync(output, { recursive: true })
const ink = '#12324C', sea = '#087369', rust = '#B04427'
const bridge = { key: 'waterfall', title: 'Volume gains cover higher costs', labels: ['Start', 'Volume', 'Costs', 'End'], series: [{ name: 'Core', values: [45, 18, -12, 51] }, { name: 'New', values: [15, 9, -6, 18] }] }
const markets = { key: 'mekko', title: 'West accounts for half of sales', labels: ['West', 'North', 'East'], series: [{ name: 'Core', values: [35, 12, 5] }, { name: 'New', values: [15, 18, 15] }] }
const tasks = [['Plan', '2027-01-04', '2027-01-12'], ['Build', '2027-01-11', '2027-01-29'], ['Review', '2027-01-25', '2027-02-05']]
const day = (text) => (Date.parse(text) - Date.parse(tasks[0][1])) / 86_400_000
const schedule = { key: 'gantt', title: 'Review starts before the build ends', labels: tasks.map(([label]) => label), series: [{ name: 'Days from 4 Jan', values: tasks.map(([, start]) => day(start)) }, { name: 'Days of work', values: tasks.map(([, start, end]) => day(end) - day(start) + 1) }] }

for (const { key, title, labels, series } of [bridge, markets, schedule]) {
  const file = emptyDeck(title), context = shelfContext()
  const edit = (name, input) => {
    const prepared = deck.listed(name).prepare(file, input, context)
    if (isRefusal(prepared)) throw new Error(name + ' ' + prepared.message)
    const done = prepared.run(file)
    if (isRefusal(done)) throw new Error(name + ' ' + done.message)
  }
  const sums = labels.map((_, i) => series.reduce((sum, s) => sum + s.values[i], 0))
  let count = 0
  for (const variant of ['Source values', 'Source values and callout', 'Grouped drawing']) {
    edit('addSlide', { layout: 'Blank', where: 'end' })
    const slide = 'Slide ' + ++count, names = []
    const shape = (name, x, y, width, height, text, fill = 'none', size = 15) => {
      edit('addShape', { slide, name, kind: fill === 'none' ? 'text' : 'rect', position: { x, y, width, height }, text, look: { fill, line: 'none' }, textStyle: { colour: fill === 'none' ? ink : '#FFFFFF', size } })
      names.push(slide + '/' + name)
    }
    shape('Mode', 42, 18, 865, 26, key.toUpperCase() + '    /    ' + variant, 'none', 12)
    shape('Heading', 42, 47, 865, 48, title, 'none', 26)
    names.length = 0
    if (count < 3) {
      edit('addChart', { on: slide, name: 'Source', kind: 'column', data: { labels, series }, position: { x: 48, y: 118, width: 850, height: 320 } })
      if (count === 2) shape('Callout', 55, 455, 830, 44, key === 'waterfall' ? 'Net change   +9' : key === 'mekko' ? 'West   50 of 100' : 'Review   25 Jan to 5 Feb', sea)
      continue
    }
    if (key === 'waterfall') {
      shape('Series key', 73, 93, 160, 24, 'Core', ink, 12)
      shape('Second series key', 73, 119, 160, 24, 'New', sea, 12)
      let level = 0
      labels.forEach((label, i) => {
        const x = 74 + 210 * i
        if (i === labels.length - 1) { equal(level, sums[i]); level = 0 }
        for (const [j, s] of series.entries()) {
          const value = s.values[i], next = level + value
          shape(label + ' ' + s.name, x, 445 - Math.max(next, level) * 3.7, 148, Math.abs(value) * 3.7, String(value), value < 0 ? j ? '#80311E' : rust : j ? sea : ink, 11)
          level = next
        }
        shape(label, x, 454, 160, 33, label + '   ' + sums[i])
      })
    } else if (key === 'mekko') {
      let x = 56
      labels.forEach((label, i) => {
        const width = 8.4 * sums[i]
        let y = 436
        for (const [j, s] of series.entries()) {
          const height = 300 * s.values[i] / sums[i]
          y -= height
          shape(label + ' ' + s.name, x, y, width - 3, height, s.name + '   ' + s.values[i], j ? sea : ink)
        }
        shape(label, x, 450, width, 32, label + '   ' + sums[i])
        x += width
      })
      equal(x, 896)
    } else {
      for (const [i, [label, start, end]] of tasks.entries()) {
        shape(label, 52, 155 + i * 94, 120, 52, label)
        shape(label + ' dates', 173 + series[0].values[i] * 21, 155 + i * 94, series[1].values[i] * 21, 52, start.slice(5) + '  /  ' + end.slice(5), i === 1 ? ink : sea, 13)
      }
      for (const [i, label] of ['04 Jan', '11 Jan', '18 Jan', '25 Jan', '01 Feb'].entries()) {
        const x = 173 + i * 7 * 21
        shape('Tick ' + i, x, 434, 1, 9, '', ink)
        shape('Week ' + i, x - 9, 447, 104, 35, label, 'none', 14)
      }
    }
    edit('groupShapes', { shapes: names, group: true })
  }
  const { bytes } = writeDeck(file)
  for (const sample of [bytes, writeDeck(readDeck(bytes).deck).bytes]) {
    const pack = OfficePackage.open(sample)
    const slides = pack.paths.filter((p) => p.startsWith('ppt/slides/slide') && p.endsWith('.xml')).sort()
    equal(slides.length, 3)
    equal(pack.paths.filter((p) => /^ppt\/charts\/chart-?\d+\.xml$/.test(p)).length, 2)
    equal(pack.paths.filter((p) => p.endsWith('.xlsx')).length, 2)
    ok(pack.text(slides[1]).includes('Callout'))
    ok(pack.text(slides[2]).includes('<p:grpSp>'))
  }
  writeFileSync(join(output, key + '.pptx'), bytes)
  process.stdout.write(key + ' passed two chart parts, two embedded workbooks, an editable callout and a group on reopen.\n')
}
