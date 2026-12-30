import { OpenArtifact, type RawEdit, type Recorded, type Role } from '@office/core'
import {
  cameBack,
  changeFor,
  doc,
  openSnapshot,
  readDocument,
  saveSnapshot,
  searchEntries,
  snapshotFor,
  writeDocument,
  type Doc,
  type DocReader,
} from '@office/doc'
import { bytesOfText, everyElement, packFiles, textOfBytes, unpackFiles } from '@office/ooxml'
import { describe, expect, it } from 'vitest'
import { everythingReached } from './everything-reached.ts'
import { viewerDiffers } from './run-edits.ts'
import { contextFrom, did, settling, type OpenDocument } from './sample-document.ts'
import { documentWith } from './tracked-document.ts'

const request = contextFrom('r')
const from = (body: string): OpenDocument =>
  new OpenArtifact<DocReader, Doc>(doc, saveSnapshot(readDocument(documentWith(body), 'Read').doc))
const does = (file: OpenDocument, ...edits: readonly RawEdit[]): Recorded => did(file, edits, request)
const run = (text: string, look = ''): string =>
    `<w:r>${look === '' ? '' : `<w:rPr>${look}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`,
  gone = '<w:vanish/>',
  p = (...inside: readonly string[]): string => `<w:p>${inside.join('')}</w:p>`
const mark = (kind: string): string => `<w:fldChar w:fldCharType="${kind}"/>`,
  code = (text: string): string => `<w:instrText xml:space="preserve">${text}</w:instrText>`
const field = (says: string, result: string, look = ''): string =>
  [mark('begin'), code(says), mark('separate'), `<w:t>${result}</w:t>`, mark('end')]
    .map((x) => `<w:r>${look === '' ? '' : `<w:rPr>${look}</w:rPr>`}${x}</w:r>`)
    .join('')
const shape = (choice: string, fallback: string): string =>
  `<w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" Requires="wps"><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="1270000" cy="635000"/><wp:docPr id="5" name="Box"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr/><wps:spPr/><wps:txbx><w:txbxContent>${choice}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice><mc:Fallback><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" style="width:100pt;height:50pt"><v:textbox><w:txbxContent>${fallback}</w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r>`
const byName = ([a = '']: readonly (string | undefined)[], [b = '']: readonly (string | undefined)[]): number =>
  a.localeCompare(b)
const everyone: readonly Role[] = ['viewer', 'commenter']
const shows = (file: OpenDocument, role: Role = 'viewer'): boolean =>
  everythingReached(file.reader, role).includes('SECRET')

describe('what a viewer of a document can reach', () => {
  it.each([
    [
      'a field in one hidden run',
      p(
        run('Open'),
        `<w:r><w:rPr>${gone}</w:rPr>${mark('begin')}${code(' QUOTE "SECRET" ')}${mark('separate')}<w:t>SECRET</w:t>${mark('end')}</w:r>`,
      ),
    ],
    ['a hidden field over several runs', p(run('Open'), field(' QUOTE "SECRET" ', 'SECRET', gone))],
    ['a hidden link in a field', p(run('Open'), field(' HYPERLINK "https://SECRET.example" ', 'SECRET', gone))],
    ['the other answer of a field that is shown', p(field(' IF 1 = 1 "Yes" "SECRET" ', 'Yes'))],
    [
      'a field inside the question of another',
      p(
        `<w:r>${mark('begin')}${code(' IF ')}</w:r>${field(' MERGEFIELD SECRET ', 'SECRET')}<w:r>${code(' = 1 "Yes" ')}${mark('separate')}<w:t>Yes</w:t>${mark('end')}</w:r>`,
      ),
    ],
    [
      'words among the orders of a field',
      p(`<w:r>${mark('begin')}${code(' PAGE ')}<w:t>SECRET</w:t>${mark('separate')}<w:t>1</w:t>${mark('end')}</w:r>`),
    ],
    ['an entry of an index', p(run('Open'), `<w:r>${mark('begin')}${code(' XE "SECRET" ')}${mark('end')}</w:r>`)],
    [
      'a simple field with a hidden result',
      p(run('Open'), `<w:fldSimple w:instr=" DOCPROPERTY SECRET ">${run('SECRET', gone)}</w:fldSimple>`),
    ],
    [
      'the address of a hidden link',
      p(run('Open'), `<w:hyperlink w:anchor="SECRET" w:tooltip="SECRET">${run('SECRET', gone)}</w:hyperlink>`),
    ],
    [
      'the name of a control around hidden words',
      p(
        run('Open'),
        `<w:sdt><w:sdtPr><w:alias w:val="SECRET"/><w:tag w:val="SECRET"/></w:sdtPr><w:sdtContent>${run('SECRET', gone)}</w:sdtContent></w:sdt>`,
      ),
    ],
    [
      'the choices of a list that nobody chose',
      p(
        `<w:sdt><w:sdtPr><w:dropDownList><w:listItem w:displayText="SECRET" w:value="SECRET"/></w:dropDownList></w:sdtPr><w:sdtContent>${run('Yes')}</w:sdtContent></w:sdt>`,
      ),
    ],
    [
      'the help of a form field',
      p(
        `<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="Text1"/><w:helpText w:type="text" w:val="SECRET"/><w:ddList><w:result w:val="0"/><w:listEntry w:val="Yes"/><w:listEntry w:val="SECRET"/></w:ddList></w:ffData></w:fldChar>${code(' FORMDROPDOWN ')}${mark('end')}</w:r>`,
      ),
    ],
    ['words that are hidden twice', p(run('Open'), run('SECRET', '<w:vanish/><w:specVanish/>'))],
    [
      'a hidden equation',
      p(
        run('Open'),
        `<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><w:rPr>${gone}</w:rPr><m:t>SECRET</m:t></m:r></m:oMath>`,
      ),
    ],
    ['a deletion without its frame', p(run('Open'), '<w:r><w:delText>SECRET</w:delText></w:r>')],
    ['hidden words in a text box', p(shape(p(run('Open'), run('SECRET', gone)), p(run('Open'), run('SECRET', gone))))],
    ['other words for old programs', p(shape(p(run('Open')), p(run('SECRET'))))],
    [
      'a hidden row of a table',
      `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${p(run('Open'))}</w:tc></w:tr><w:tr><w:trPr><w:hidden/></w:trPr><w:tc><w:tcPr/>${p(run('SECRET'))}</w:tc></w:tr></w:tbl>${p()}`,
    ],
    [
      'a tag of a smart word',
      p(
        `<w:smartTag w:uri="SECRET" w:element="SECRET"><w:smartTagPr><w:attr w:name="SECRET" w:val="SECRET"/></w:smartTagPr>${run('Open')}</w:smartTag>`,
      ),
    ],
  ])('P11 keeps %s from a viewer and a commenter, and the document still opens', (_what, body) => {
    const file = from(`${body}${p(run('Last'))}`)
    for (const role of everyone) expect(shows(file, role)).toBe(false)
    expect(file.reader.blocks.length).toBe(openSnapshot(snapshotFor(file.reader, 'viewer')).blocks.length)
  })
  it('P11 shows a viewer each block where it is after a move into, out of and inside a content control', () => {
    const start = from(
        `${p(run('A'))}<w:sdt><w:sdtPr><w:id w:val="17"/></w:sdtPr><w:sdtContent>${p(run('B'))}${p(run('C'))}</w:sdtContent></w:sdt>${p(run('D'))}${p(run('E'))}`,
      ),
      before = start.save(),
      names = [1, 2, 3, 4, 5].map((n) => `paragraph ${n}`)
    const wrong = names.flatMap((block) =>
      names
        .flatMap((beside) => [{ before: beside }, { after: beside }])
        .flatMap((where) => {
          const file = new OpenArtifact<DocReader, Doc>(doc, before),
            made = file.request([{ edit: 'moveBlocks', blocks: [block], where }], request, settling)
          return 'refusal' in made
            ? []
            : (['viewer', 'commenter'] as const)
                .filter(
                  (role) =>
                    viewerDiffers(doc.open(before), file.reader, changeFor(made, role, file.reader), role) !==
                    undefined,
                )
                .map((role) => `${role}: ${block} ${JSON.stringify(where)}`)
        }),
    )
    expect(wrong).toEqual([])
  })
  it('P11 forgets a header that was replaced and a footnote that was taken out', () => {
    const file = from(p(run('ABC')) + p(run('Last')))
    does(file, { edit: 'setHeaderFooter', kind: 'header', content: [{ paragraph: 'SECRET' }] })
    expect(shows(file)).toBe(true)
    does(file, { edit: 'setHeaderFooter', kind: 'header', content: [{ paragraph: 'public' }] })
    does(
      file,
      { edit: 'addFootnote', at: 'paragraph 1', text: 'SECRET' },
      { edit: 'setText', at: 'paragraph 1', text: 'XYZ' },
    )
    expect([shows(file), shows(file, 'commenter')]).toEqual([false, false])
  })
  it('P11 forgets a footnote whose mark is hidden, and a first page that is not used', () => {
    const file = from(
      p(run('ABC'), '<w:r><w:rPr><w:vanish/></w:rPr><w:footnoteReference w:id="2"/></w:r>') + p(run('Last')),
    )
    does(file, { edit: 'setHeaderFooter', kind: 'header', pages: 'first', content: [{ paragraph: 'SECRET' }] })
    expect(shows(file)).toBe(true)
    const full = openSnapshot(file.save()),
      last = full.sections.at(-1)
    if (last?.properties === undefined) throw new Error('No section')
    full.change(last.id, (e) => ({
      ...e,
      children: e.children
        .map((c) => (typeof c === 'string' || c.name !== 'w:sectPr' ? c : withoutTitlePage(c)))
        .filter((c) => typeof c === 'string' || c.name !== 'w:titlePg'),
    }))
    expect(everythingReached(full, 'viewer')).not.toContain('SECRET')
  })
  it('P11 forgets the link of words that are no longer there', () => {
    const file = from(p(run('ABC')) + p(run('Last')))
    does(
      file,
      { edit: 'setHyperlink', at: 'paragraph 1', to: 'https://example.com/SECRET' },
      { edit: 'setHyperlink', at: 'paragraph 1', to: null },
    )
    expect(shows(file)).toBe(false)
  })
  it('P11 T10 names a search result after the words of a heading that are shown', () => {
    const file = from(
      `<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr>${run('Deal')}${run('SECRET', gone)}</w:p>${p(run('Shown'))}`,
    )
    expect(
      searchEntries(file.reader)
        .filter((e) => e.role === 'viewer')
        .map((e) => [e.title, e.text]),
    ).toEqual([
      ['Deal', 'Deal'],
      ['Deal', 'Shown'],
    ])
    expect(
      searchEntries(file.reader)
        .filter((e) => e.role === 'editor')
        .map((e) => e.title),
    ).toEqual(['DealSECRET'])
  })
  it('P11 L06 keeps the link, the source and the place of a comment at hidden words to editors', () => {
    const file = from(p(run('Net ')) + p(run('Seen and '), run('SECRET', gone)) + p(run('Last')))
    does(
      file,
      { edit: 'linkTo', at: 'paragraph 1', part: { from: 4, to: 4 }, artifact: 'a_hidden', address: 'Model!C12' },
      { edit: 'citeSource', at: 'paragraph 1', web: 'https://example.com/kept', quote: '48.2' },
    )
    does(
      file,
      { edit: 'citeSource', at: 'paragraph 2 "SECRET"', web: 'https://example.com/', note: 'SECRET', quote: 'SECRET' },
      { edit: 'citeSource', at: 'paragraph 2 "Seen"', web: 'https://example.com/seen' },
      { edit: 'addComment', at: 'paragraph 2 "SECRET"', text: 'Is this right?' },
      { edit: 'addComment', at: 'paragraph 2 "Seen"', text: 'And this?' },
    )
    const seen = openSnapshot(snapshotFor(file.reader, 'commenter'))
    expect([shows(file), shows(file, 'commenter')]).toEqual([false, false])
    expect(seen.margin.sources.map((s) => [s.web, seen.addressOf(s.at)]).toSorted(byName)).toEqual([
      ['https://example.com/kept', 'paragraph 1'],
      ['https://example.com/seen', 'paragraph 2 "Seen"'],
    ])
    expect(seen.margin.comments.map((c) => [c.text, seen.addressOf(c.at)]).toSorted(byName)).toEqual([
      ['And this?', 'paragraph 2 "Seen"'],
    ])
    expect(seen.margin.links.map((l) => l.shown)).toEqual(['48.2'])
  })
  const other = 'Quite other words',
    setText = (at: string): RawEdit => ({ edit: 'setText', at, text: other, linksMayGo: true })
  const fromWordWith = (file: OpenDocument, was: string, is: string): void => {
    const mine = file.save(),
      gave = writeDocument(file.reader).bytes,
      main = 'word/document.xml',
      came = packFiles(
        [...unpackFiles(gave)].map(([path, bytes]) => ({
          path,
          bytes: path === main ? bytesOfText(textOfBytes(bytes).replaceAll(was, is)) : bytes,
          squeeze: true,
        })),
      )
    const told = cameBack({ mine, gave, came, name: 'Read.docx', now: settling.now, ids: request.ids })
    if ('refused' in told) throw new Error(told.message)
    const taken = file.accept(told.edits, settling, {}, 'undo')
    if ('refusal' in taken) throw new Error(taken.refusal.message)
  }
  const rewritten: readonly (readonly [string, string, readonly RawEdit[]])[] = [
    ['hidden words', 'paragraph 2 "SECRET"', [setText('paragraph 2')]],
    ['words that are partly hidden', 'paragraph 2 "Open SECRET"', [setText('paragraph 2')]],
    [
      'a hidden paragraph that joined another',
      'paragraph 3',
      [{ edit: 'joinParagraphs', first: 'paragraph 2' }, setText('paragraph 2')],
    ],
  ]
  it.each(rewritten)(
    'P11 L06 keeps a source and a comment on %s from others when somebody writes new words there',
    (_what, at, edits) => {
      const file = from(
        p(run('First')) + p(run('Open '), run('SECRET', gone)) + p(run('SECRET', gone)) + p(run('Last')),
      )
      does(
        file,
        { edit: 'citeSource', at, web: 'https://example.com/SECRET', note: 'SECRET' },
        { edit: 'addComment', at, text: 'SECRET?' },
      )
      const before = file.save(),
        done = edits.map((edit) => does(file, edit))
      expect(everythingReached(file.reader, 'viewer')).toContain(other)
      expect(everyone.map((role) => shows(file, role))).toEqual([false, false])
      expect(file.reader.margin.comments.map((c) => c.text)).toEqual(['SECRET?'])
      for (const change of done.toReversed()) file.takeBack(change)
      expect(file.save()).toEqual(before)
    },
  )
  it.each([
    ['words', 'paragraph 2 "SECRET"'],
    ['paragraph', 'paragraph 3'],
  ])(
    'P11 F11 keeps a source and a comment on a hidden %s from others when Word gives other words back',
    (_what, at) => {
      const file = from(
        p(run('First')) + p(run('Open '), run('SECRET', gone)) + p(run('SECRET', gone)) + p(run('Last')),
      )
      does(
        file,
        { edit: 'citeSource', at, web: 'https://example.com/SECRET', note: 'SECRET' },
        { edit: 'addComment', at, text: 'SECRET?' },
      )
      fromWordWith(file, `<w:rPr>${gone}</w:rPr><w:t xml:space="preserve">SECRET</w:t>`, `<w:t>${other}</w:t>`)
      expect(everythingReached(file.reader, 'viewer').split(other).length).toBeGreaterThan(2)
      expect(everyone.map((role) => shows(file, role))).toEqual([false, false])
      expect(file.reader.margin.comments.map((c) => c.text)).toEqual(['SECRET?'])
    },
  )
  it.each<readonly [string, (file: OpenDocument) => void]>([
    ['is joined with one that they see', (file) => void does(file, { edit: 'joinParagraphs', first: 'paragraph 2' })],
    [
      'gets a picture',
      (file) =>
        void does(file, { edit: 'addPicture', where: { in: 'paragraph 2' }, upload: 'u_logo', description: 'Logo' }),
    ],
    [
      'gets words in Word that they see',
      (file) => fromWordWith(file, 'SECRET</w:t></w:r>', `SECRET</w:t></w:r>${run(other)}`),
    ],
  ])('P11 L06 keeps a source and a comment on a hidden paragraph from others when it %s', (_what, change) => {
    const file = from(p(run('First')) + p(run('SECRET', gone)) + p(run('Last')))
    does(
      file,
      { edit: 'citeSource', at: 'paragraph 2', web: 'https://example.com/SECRET', note: 'SECRET' },
      { edit: 'addComment', at: 'paragraph 2', text: 'SECRET?' },
    )
    change(file)
    expect(everyone.map((role) => shows(file, role))).toEqual([false, false])
    expect(file.reader.margin.comments.map((c) => file.reader.addressOf(c.at))).toEqual(['paragraph 2 "SECRET"'])
    expect(file.reader.margin.sources.map((c) => file.reader.addressOf(c.at))).toEqual(['paragraph 2 "SECRET"'])
  })
  it('P11 M01 keeps a comment that Word put on hidden words from others, also when the words change', () => {
    const file = from(p(run('Open '), run('SECRET', gone)) + p(run('Last')))
    does(
      file,
      { edit: 'addComment', at: 'paragraph 1 "SECRET"', text: 'SECRET?' },
      { edit: 'addComment', at: 'paragraph 1 "Open"', text: 'Why open?' },
    )
    const fromWord = new OpenArtifact<DocReader, Doc>(
        doc,
        saveSnapshot(readDocument(writeDocument(file.reader).bytes, 'Read').doc),
      ),
      seen = (): readonly string[] =>
        openSnapshot(snapshotFor(fromWord.reader, 'commenter')).margin.comments.map((c) => c.text)
    expect(fromWord.reader.margin.comments.map((c) => fromWord.reader.addressOf(c.at) ?? '').toSorted()).toEqual([
      'paragraph 1 "Open"',
      'paragraph 1 "SECRET"',
    ])
    expect([seen(), shows(fromWord, 'commenter')]).toEqual([['Why open?'], false])
    does(fromWord, setText('paragraph 1'))
    expect([seen().includes('SECRET?'), shows(fromWord, 'commenter')]).toEqual([false, false])
    expect(fromWord.reader.margin.comments.map((c) => c.text).toSorted()).toEqual(['SECRET?', 'Why open?'])
  })
  it('P11 L06 forgets a linked number that is hidden', () => {
    const file = from(p(run('Net ')) + p(run('Last')))
    does(
      file,
      { edit: 'linkTo', at: 'paragraph 1', part: { from: 4, to: 4 }, artifact: 'a_hidden', address: 'Model!C12' },
      { edit: 'setTextStyle', at: 'paragraph 2', style: { bold: true } },
    )
    const hidden = new OpenArtifact<DocReader, Doc>(doc, hiddenNumber(file.save()))
    for (const role of everyone)
      expect(['48.2', 'a_hidden', 'C12'].filter((x) => everythingReached(hidden.reader, role).includes(x))).toEqual([])
  })
  it('P11 W06 copies no hidden words into a reference or a table of contents', () => {
    const heading = (...inside: readonly string[]): string =>
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:outlineLvl w:val="0"/></w:pPr>${inside.join('')}</w:p>`
    const file = from(heading(run('Deal '), run('SECRET', gone), run('terms')) + p(run('See ')) + p(run('Last')))
    does(
      file,
      { edit: 'addReference', at: 'paragraph 2', to: 'paragraph 1' },
      { edit: 'insertContents', where: 'start' },
      { edit: 'setText', at: 'paragraph 3', part: { from: 0, to: 4 }, text: 'Our deal' },
      { edit: 'updateContents' },
    )
    expect(file.reader.blocks.slice(1).map((b) => file.reader.inline(b.element).text)).toEqual([
      expect.stringContaining('Our deal terms'),
      'Our deal SECRETterms',
      'See Our deal terms',
      'Last',
    ])
    for (const role of everyone) expect(shows(file, role)).toBe(false)
  })
  it.each([
    ['shown again', gone, '', [false, true]],
    ['hidden', '', gone, [true, false]],
  ])('P11 sends only what a viewer may see when a review leaves words %s', (_how, now, old, seen) => {
    const file = from(
        p(
          run('Open '),
          run(
            'SECRET',
            `${now}<w:rPrChange w:id="1" w:author="Ann" w:date="2026-11-03T09:00:00Z"><w:rPr>${old}</w:rPr></w:rPrChange>`,
          ),
        ) + p(run('Last')),
      ),
      first = shows(file),
      start = file.save()
    const done = does(file, { edit: 'reviewChanges', changes: 'all', accept: false })
    expect([first, shows(file)]).toEqual(seen)
    for (const role of ['viewer', 'commenter'] as const) {
      const told = changeFor(done, role, file.reader)
      expect(JSON.stringify(told).includes('SECRET')).toBe(seen[1])
      expect(viewerDiffers(openSnapshot(start), file.reader, told, role)).toBeUndefined()
    }
  })
  it('P11 sends nothing when somebody changes a footnote or a header that nobody is shown', () => {
    const told = (file: OpenDocument, edit: RawEdit): string => {
      const done = does(file, edit)
      return JSON.stringify(changeFor(done, 'viewer', file.reader))
    }
    const writes = (file: DocReader, part: string): RawEdit => ({
        edit: 'setText',
        at:
          file.stories
            .filter((s) => s.path.includes(part))
            .flatMap((s) => [...everyElement(s.container)])
            .filter((e) => e.name === 'w:p')
            .at(-1)?.attributes['k'] ?? '',
        text: 'SECRET',
      }),
      nothing = (said: string): void => {
        expect(said).toContain('"edits":[]')
        expect(said).not.toContain('SECRET')
      }
    const noted = (): OpenDocument => {
        const file = from(p(run('ABC')) + p(run('Last')))
        does(file, { edit: 'addFootnote', at: 'paragraph 1', text: 'A note' })
        return file
      },
      seen = noted(),
      loose = noted(),
      unseen = new OpenArtifact<DocReader, Doc>(doc, hiddenNumber(noted().save(), 'w:r'))
    expect(told(seen, writes(seen.reader, 'footnotes'))).toContain('SECRET')
    nothing(told(unseen, writes(unseen.reader, 'footnotes')))
    does(loose, { edit: 'setText', at: 'paragraph 1', text: 'Without' })
    nothing(told(loose, writes(loose.reader, 'footnotes')))
    const first = from(p(run('ABC')) + p(run('Last')))
    does(first, { edit: 'setHeaderFooter', kind: 'header', pages: 'first', content: [{ paragraph: 'Was here' }] })
    const full = openSnapshot(first.save()),
      last = full.sections.at(-1)
    if (last === undefined) throw new Error('No section')
    expect(told(first, writes(full, 'header'))).toContain('SECRET')
    full.change(last.id, (e) => ({
      ...e,
      children: e.children
        .map((c) => (typeof c === 'string' || c.name !== 'w:sectPr' ? c : withoutTitlePage(c)))
        .filter((c) => typeof c === 'string' || c.name !== 'w:titlePg'),
    }))
    nothing(told(new OpenArtifact<DocReader, Doc>(doc, saveSnapshot(full)), writes(full, 'header')))
  })
  it('P11 says nothing of a hidden place in a live change', () => {
    const body = p(run('Seen and '), run('SECRET', gone)) + p(run('Far')) + p(run('Last')),
      told = (edit: RawEdit, role: Role = 'viewer'): string => {
        const file = from(body),
          recorded = does(file, edit)
        return JSON.stringify(changeFor(recorded, role, file.reader))
      }
    expect(
      told({ edit: 'citeSource', at: 'paragraph 1 "SECRET"', web: 'https://example.com/', note: 'SECRET' }),
    ).not.toContain('SECRET')
    expect(told({ edit: 'citeSource', at: 'paragraph 3', web: 'https://example.com/open' })).toContain(
      'example.com/open',
    )
    expect(told({ edit: 'addComment', at: 'paragraph 3', text: 'Open' }, 'commenter')).toContain('Open')
    expect(told({ edit: 'addComment', at: 'paragraph 1 "SECRET"', text: 'Open' }, 'commenter')).toContain('"edits":[]')
  })
})
const hiddenNumber = (bytes: Uint8Array, what = 'w:sdt'): Uint8Array => {
  const full = openSnapshot(bytes),
    at = full.blocks[0]?.id
  if (at === undefined) throw new Error('No paragraph')
  full.change(at, (e) => ({
    ...e,
    children: e.children.map((c) => (typeof c === 'string' || c.name !== what ? c : hiddenRuns(c))),
  }))
  return saveSnapshot(full)
}
const hiddenRuns = (e: ElementLike): ElementLike =>
  e.name === 'w:r'
    ? {
        ...e,
        children: [
          { name: 'w:rPr', attributes: {}, children: [{ name: 'w:vanish', attributes: {}, children: [] }] },
          ...e.children.filter((c) => typeof c === 'string' || c.name !== 'w:rPr'),
        ],
      }
    : { ...e, children: e.children.map((c) => (typeof c === 'string' ? c : hiddenRuns(c))) }
const withoutTitlePage = (e: ElementLike): ElementLike => ({
  ...e,
  children: e.children.filter((c) => typeof c === 'string' || c.name !== 'w:titlePg'),
})
type ElementLike = Parameters<Parameters<Doc['change']>[1]>[0]
