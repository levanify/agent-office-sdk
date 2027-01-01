# Use a deck without a server

A program can open a PowerPoint file, change it, look at it and save it, all in one process. It needs no server, database, browser or sign-in. That fits one program that works on one file, such as a script that fills in a report each week.

Use [our server](run-it.md) when several people or agents work on the same deck. Only the server has sharing, comments between people, live editing, search and a history that outlives the program.

## Get the packages

Install Node 26 or newer. Make an empty folder with a folder `archives` in it. Put these four `.tgz` files of a release there: `office-core`, `office-ooxml`, `office-draw` and `office-deck`. [Put it in your app](put-it-in-your-app.md#get-the-packages) says how to build them from the source.

Save this as `package.json`:

```json
{
  "name": "harbour-report",
  "private": true,
  "type": "module",
  "engines": { "node": ">=26" },
  "overrides": {
    "@office/core": "file:archives/office-core-0.6.0.tgz",
    "@office/ooxml": "file:archives/office-ooxml-0.6.0.tgz",
    "@office/draw": "file:archives/office-draw-0.6.0.tgz"
  },
  "dependencies": {
    "@napi-rs/canvas": "1.2.1",
    "@office/core": "file:archives/office-core-0.6.0.tgz",
    "@office/deck": "file:archives/office-deck-0.6.0.tgz",
    "@office/draw": "file:archives/office-draw-0.6.0.tgz"
  }
}
```

`@napi-rs/canvas` makes the PNG. If you need no pictures, leave it out here, and leave out its import and the four statements with `fonts` and `picture` in the program.

```sh
npm install --ignore-scripts
```

## Write the program

Save this as `report.ts`:

```ts
import { readFile, writeFile } from 'node:fs/promises'
import * as canvas from '@napi-rs/canvas'
import { isRefusal, type Refusal, type SessionHost } from '@office/core'
import { decks } from '@office/deck'
import { loadFonts, pagePicture } from '@office/draw'

function done<T>(answer: T | Refusal): T {
  if (isRefusal(answer)) throw new Error(answer.message)
  return answer
}
const host: SessionHost = {
  context: () => ({
    ids: { next: () => crypto.randomUUID() },
    now: new Date().toISOString(),
    author: 'harbour-report',
    linked: () => undefined,
    upload: () => undefined,
  }),
}

const empty = decks.create('Harbour', host)
done(empty.edit([{ edit: 'addSlide', where: 'end', layout: 'Title Only', title: 'Ferries' }]))
await writeFile('Harbour.pptx', done(empty.exportOffice()).bytes)
empty.dispose()

const deck = done(decks.importOffice(await readFile('Harbour.pptx'), 'Harbour.pptx', host))
done(deck.edit([
  { edit: 'setText', at: 'Slide 1/Title 1', text: 'More ferries in spring' },
  {
    edit: 'addChart',
    on: 'Slide 1',
    kind: 'column',
    name: 'Ferries',
    data: { labels: ['Jan', 'Feb', 'Mar', 'Apr'], series: [{ name: 'Ferries a day', values: [12, 14, 19, 26] }] },
  },
]))
console.log(JSON.stringify(done(deck.read({ what: 'object', place: 'Slide 1/Ferries' }))))

const folder = new URL('./fonts/', import.meta.resolve('@office/draw/package.json'))
const fonts = await loadFonts((file) => readFile(new URL(file, folder)))
const picture = done(await pagePicture(done(deck.pages(fonts)), 0, { canvas, fonts, TextDecoder }))
await writeFile('Harbour.png', picture.bytes)
for (const note of [...deck.notes, ...picture.notExact]) console.log(note)

await writeFile('Harbour.pptx', done(deck.exportOffice()).bytes)
deck.dispose()
```

```sh
node report.ts
```

It makes a deck with one slide, opens that file again, changes the title, adds a chart, and writes `Harbour.png` and `Harbour.pptx`. `host` gives the deck its new ids, the time and the name of the author. The program uses no links to a workbook and no uploaded files, so `linked` and `upload` answer with nothing.

To work on a file of your own, leave out the four lines from `const empty` to `empty.dispose()`. Then put in the name of your file, and the places and edits that fit it.

## What each step does

| Step | Call | Good to know |
| --- | --- | --- |
| Open | `decks.importOffice(bytes, name, host)` | `deck.notes` says what the file holds that we do not understand. For a file with a password there is `decks.openProtected` |
| Edit | `deck.edit([...])` | All edits of one call happen, or none. `deck.undo()` takes the last call back |
| Read | `deck.read({ what, place })` | `what` is `outline`, `content` or `object`. An object says where its frame is. It does not say yet where each column of a chart is |
| Picture | `pagePicture(pages, index, { canvas, fonts, TextDecoder })` | `index` starts at 0. `scale` is 2 unless you say otherwise, and `format` is `png` or `jpeg`. A very large picture is made smaller, up to 60 million pixels. `notExact` lists what is drawn only roughly, and what is left out |
| Save | `deck.exportOffice()` | It returns the bytes. Keep the original of every file that matters |

A call that cannot do what you ask returns a refusal with a `message`, such as a page that is not there. `isRefusal` tells the two apart.

`pagePicture` uses the canvas that you hand to it, so our packages do not install one. Our server draws its pictures with the same function. For a drawing without a canvas, `pageAsSvg` from `@office/draw` returns SVG.

The bytes of `deck.save()` are our own format. Pass them only to `decks.open`, and only if they are yours.
