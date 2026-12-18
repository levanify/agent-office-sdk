import type { ReactNode } from 'react'
import { Press, usePart, usePartOfFile, useRead } from '@office/draw/editor'
import { quotedSheet, writeBox } from '../model/address.ts'
import { boxIn } from '../model/boxes.ts'
import { addressesOf } from './command-edits.ts'
import { Chosen, Part, Tick, Written, type Open } from './panel-fields.tsx'
import { setPageSetup } from './raw-edits.ts'

const papers = [{ value: 'A4', says: 'A4', number: 9 }, { value: 'A3', says: 'A3', number: 8 }, { value: 'A5', says: 'A5', number: 11 }, { value: 'letter', says: 'Letter', number: 1 }, { value: 'legal', says: 'Legal', number: 5 }, { value: 'tabloid', says: 'Tabloid', number: 3 }] as const
const sides = [{ side: 'top', says: 'Top' }, { side: 'bottom', says: 'Bottom' }, { side: 'left', says: 'Left' }, { side: 'right', says: 'Right' }] as const
const words = { P: '{page}', N: '{pages}', D: '{date}', T: '{time}', F: '{file}', A: '{sheet}' } as const
export function headingWords(code: string | undefined): { readonly left: string; readonly centre: string; readonly right: string } {
  const found = { left: '', centre: '', right: '' }
  let side: keyof typeof found = 'centre'
  for (const [part] of (code ?? '').matchAll(/&&|&[LCRPNDTFA]|&"[^"]*"|&\d+|&[A-Z]|[^&]+|&/g)) {
    if (part === '&L' || part === '&C' || part === '&R') { side = part === '&L' ? 'left' : part === '&C' ? 'centre' : 'right'; continue }
    const word = Object.entries(words).find(([letter]) => part === `&${letter}`)
    if (word !== undefined) found[side] += word[1]; else if (part === '&&') found[side] += '&'; else if (!part.startsWith('&')) found[side] += part
  }
  return found
}
export function PagePanel({ view }: Open): ReactNode {
  const sheet = usePartOfFile(view.host, () => view.sheet), shown = usePart(view.followers, 'state', () => view.sheet), may = usePart(view.followers, 'state', () => view.canEdit), breaks = usePart(view.followers, 'state', () => view.breaksShown), page = usePartOfFile(view.host, () => view.sheet.parts.page), off = !may
  const set = (change: Readonly<Record<string, unknown>>, says: string): void => { view.edit([setPageSetup(sheet.name, change)], says) }, name = `${quotedSheet(shown.name)}!`
  const written = useRead(view.host, () => {
    const lines = (area: typeof page.repeatRows, of: 'rows' | 'columns'): string => { const box = area === undefined ? undefined : boxIn(sheet, area); return box === undefined ? '' : writeBox(box, of) }
    return { areas: page.printAreas.flatMap((area) => { const box = boxIn(sheet, area); return box === undefined ? [] : [writeBox(box)] }), repeatRows: lines(page.repeatRows, 'rows'), repeatColumns: lines(page.repeatColumns, 'columns') }
  }), { areas } = written
  const fit = page.fitWide !== undefined || page.fitTall !== undefined, whole = (text: string): number => Math.max(0, Math.min(1_000, Math.round(Number(text)))), heads = { header: headingWords(page.header), footer: headingWords(page.footer) }
  const heading = (of: 'header' | 'footer', says: string): ReactNode => <div className="ao-thirds" role="group" aria-label={says}>{(['left', 'centre', 'right'] as const).map((side) => <Written key={side} says={`${says}, ${side}`} value={heads[of][side]} off={off} onDone={(text) => { set({ [of]: { ...heads[of], [side]: text } }, says) }} />)}</div>
  const repeat = (of: 'repeatRows' | 'repeatColumns', says: string, hint: string): ReactNode => <Written says={says} hint={hint} value={written[of]} off={off} onDone={(text) => { set({ [of]: text.trim() === '' ? null : `${name}${text.trim().includes(':') ? text.trim() : `${text.trim()}:${text.trim()}`}` }, says) }} />
  return <>
    <Part title="What to print">
      <p>{areas.length === 0 ? 'Every cell with something in it' : areas.join(', ')}</p>
      <div className="ao-row"><Press says="Print the chosen cells" look="plain" off={off} onPress={() => { set({ printArea: addressesOf(view) }, 'Set the print area') }} /><Press says="Print everything" look="plain" off={off || areas.length === 0} onPress={() => { set({ printArea: null }, 'Print everything') }} /></div>
      <Tick says="Show page breaks on the sheet" on={breaks} onTurn={view.showBreaks} />
    </Part>
    <Part title="Page">
      <div className="ao-pair"><Chosen says="Paper" value={papers.find((p) => p.number === page.paper)?.value ?? 'other'} options={[...papers, ...(papers.some((p) => p.number === page.paper) ? [] : [{ value: 'other', says: 'Another size' } as const])]} off={off} onChoose={(paper) => { if (paper !== 'other') set({ paper }, 'Paper size') }} /><Chosen says="Direction" value={page.landscape ? 'landscape' : 'portrait'} options={[{ value: 'portrait', says: 'Upright' }, { value: 'landscape', says: 'On its side' }]} off={off} onChoose={(way) => { set({ landscape: way === 'landscape' }, 'Page direction') }} /></div>
      <Tick says="Fit to a number of pages" on={fit} off={off} onTurn={(on) => { set(on ? { fitWide: 1, fitTall: 0 } : { scale: page.scale ?? 100 }, 'Fit to pages') }} />
      {fit ? <div className="ao-pair"><Written says="Pages across" kind="number" value={String(page.fitWide ?? 1)} off={off} onDone={(text) => { set({ fitWide: whole(text), fitTall: page.fitTall ?? 1 }, 'Fit to pages') }} /><Written says="Pages down, 0 for any" kind="number" value={String(page.fitTall ?? 1)} off={off} onDone={(text) => { set({ fitTall: whole(text), fitWide: page.fitWide ?? 1 }, 'Fit to pages') }} /></div>
        : <Written says="Size, in percent" kind="number" value={String(page.scale ?? 100)} off={off} onDone={(text) => { set({ scale: Math.min(400, Math.max(10, whole(text))) }, 'Print size') }} />}
    </Part>
    <Part title="On every page">{repeat('repeatRows', 'Rows at the top', '1:2')}{repeat('repeatColumns', 'Columns at the left', 'A:A')}{heading('header', 'Header')}{heading('footer', 'Footer')}<p className="ao-quiet">{'{page}, {pages}, {date}, {time}, {file} and {sheet} are filled in when it prints'}</p></Part>
    <Part title="Margins, in inches"><div className="ao-pair ao-four">{sides.map(({ side, says }) => <Written key={side} says={says} kind="number" value={String(page.margins[side])} off={off} onDone={(text) => { const size = Number(text); if (text.trim() !== '' && size >= 0 && size <= 10) set({ margins: { [side]: size } }, 'Margins') }} />)}</div>
      <Tick says="Centre across the page" on={page.centredAcross} off={off} onTurn={(on) => { set({ centredAcross: on }, 'Centre across') }} /><Tick says="Centre down the page" on={page.centredDown} off={off} onTurn={(on) => { set({ centredDown: on }, 'Centre down') }} /></Part>
    <Part title="Also print"><Tick says="Grid lines" on={page.gridLines} off={off} onTurn={(on) => { set({ gridLines: on }, 'Print grid lines') }} /><Tick says="Row numbers and column letters" on={page.headings} off={off} onTurn={(on) => { set({ headings: on }, 'Print headings') }} /></Part>
  </>
}
