import { Result } from 'effect'
import { readAs } from '@office/core'
import { themeColours } from '../model/style-input.ts'
import { useState, type ReactNode } from 'react'
import { PagePainter } from '@office/draw'
import { Chosen, Entry, Part, Press, surfaceOf, Tick, usePart, useRead } from '@office/draw/editor'
import { deckPages } from '../layout/pages.ts'
import {
  changedTheme,
  designFor,
  designPath,
  fontNames,
  ThemeColors,
  ThemeFonts,
  type ThemeTokens,
  type Filling,
} from '../model/theme-tokens.ts'
import type { Open } from './panel-fields.tsx'
import { setTheme } from './raw-edits.ts'

type Current = ThemeTokens & { readonly slides: readonly string[] }
type Color = keyof ThemeTokens['colors']
const labels: Readonly<Record<Color, string>> = {
  dark1: 'Dark 1',
  light1: 'Light 1',
  dark2: 'Dark 2',
  light2: 'Light 2',
  accent1: 'Accent 1',
  accent2: 'Accent 2',
  accent3: 'Accent 3',
  accent4: 'Accent 4',
  accent5: 'Accent 5',
  accent6: 'Accent 6',
  hyperlink: 'Hyperlink',
  followedHyperlink: 'Visited hyperlink',
}
const roles: Readonly<Record<keyof ThemeTokens['fonts'], string>> = {
  heading: 'Heading',
  body: 'Body',
  headingEastAsian: 'East Asian heading',
  bodyEastAsian: 'East Asian body',
  headingComplex: 'Complex script heading',
  bodyComplex: 'Complex script body',
}

function Preview({ view, slide, tokens }: Open & { readonly slide: string; readonly tokens: ThemeTokens }): ReactNode {
  const index = Number(slide.slice(6)) - 1
  const draw = (canvas: HTMLCanvasElement | null): void => {
    if (canvas === null) return
    const surface = surfaceOf(canvas)
    const deck = view.deck.copied()
    const entry = deck.slides[index]
    const path = entry === undefined ? undefined : designPath(deck, entry)
    if (path === undefined || surface === undefined) return
    const before = deck.tree(path)
    const next = before === undefined ? undefined : changedTheme(before, tokens)
    if (next === undefined) return
    deck.putTree(path, next)
    const page = deckPages(deck, view.fonts).page(index)
    if (page === undefined) return
    const painter = new PagePainter({ path: (path) => new Path2D(path), picture: view.pictures.picture }, view.fonts)
    const { context, width, height } = surface
    context.fillStyle = '#ffffff'
    context.fillRect(0, 0, width, height)
    context.save()
    context.scale(width / page.width, height / page.height)
    painter.draw(context, page.instructions)
    context.restore()
  }
  return (
    <canvas
      ref={draw}
      role="img"
      aria-label={'Theme preview for ' + slide}
      style={{ width: '100%', aspectRatio: String(view.deck.size.width / view.deck.size.height) }}
    />
  )
}

function ThemeEditor({ view, initialDesign }: Open & { readonly initialDesign: Current }): ReactNode {
  const [all, setAll] = useState(false)
  const [copy, copyAll] = useState(false)
  const [key, pick] = useState<Color>('accent1')
  const [colors, setColors] = useState(initialDesign.colors)
  const [fonts, setFonts] = useState(initialDesign.fonts)
  const { number, slides: count } = usePart(view.followers, 'state', () => view.look)
  const [preview, show] = useState('')
  const slides = all ? Array.from({ length: count }, (_, i) => 'Slide ' + String(i + 1)) : initialDesign.slides
  const shown = slides.includes(preview) ? preview : 'Slide ' + String(number)
  const patch: { readonly colors: Filling<ThemeTokens['colors']>; readonly fonts: Filling<ThemeTokens['fonts']> } = {
    colors: {},
    fonts: {},
  }
  for (const k of themeColours) if ((all && copy) || colors[k] !== initialDesign.colors[k]) patch.colors[k] = colors[k]
  for (const k of fontNames) if ((all && copy) || fonts[k] !== initialDesign.fonts[k]) patch.fonts[k] = fonts[k]
  const changed = Object.keys(patch.colors).length + Object.keys(patch.fonts).length > 0
  const valid = Result.isSuccess(readAs(ThemeColors, patch.colors)) && Result.isSuccess(readAs(ThemeFonts, patch.fonts))
  const font = (name: keyof ThemeTokens['fonts']) => (
    <Entry
      key={name}
      says={roles[name] + ' font'}
      value={fonts[name] ?? ''}
      onChange={(value) => setFonts({ ...fonts, [name]: value })}
    />
  )
  return (
    <Part title="Theme">
      <Tick says="Apply to all slide masters" on={all} onTurn={setAll} />
      {all ? <Tick says="Copy every color and typeface" on={copy} onTurn={copyAll} /> : null}
      <p role="status" aria-label="Affected slides">
        {slides.length === 1 ? 'One slide uses this design.' : String(slides.length) + ' slides share these changes.'}{' '}
        Explicit overrides stay fixed.
      </p>
      <Chosen
        says="Preview slide"
        value={shown}
        options={slides.map((value) => ({ value, says: value }))}
        onChoose={show}
      />
      {valid ? (
        <Preview view={view} slide={shown} tokens={patch} />
      ) : (
        <p>Use #RRGGBB colors and enter a heading and body font.</p>
      )}
      <Chosen
        says="Theme color"
        value={key}
        options={themeColours.map((value) => ({ value, says: labels[value] }))}
        onChoose={pick}
      />
      <Entry
        says="Theme hex color"
        value={colors[key] ?? ''}
        onChange={(value) => setColors({ ...colors, [key]: value })}
      />
      <div className="ao-pair">
        {font('heading')}
        {font('body')}
      </div>
      <details>
        <summary>Additional typefaces</summary>
        {fontNames.filter((name) => name !== 'heading' && name !== 'body').map(font)}
        <p>Leave a script blank to use font fallback.</p>
      </details>
      <Press
        says="Apply theme"
        look="main"
        off={!valid || !changed}
        onPress={() => {
          view.edit([setTheme(all ? 'all' : { slide: view.choice.slide }, patch)], 'Change slide theme')
        }}
      />
    </Part>
  )
}
export function ThemePanel({ view }: Open): ReactNode {
  const { slide, number, canEdit } = usePart(view.followers, 'state', () => view.look)
  const [open, setOpen] = useState(false)
  const current = useRead(view.host, ({ reader }) => {
    const entry = reader.slides[number - 1]
    return !open || entry === undefined ? undefined : designFor(reader, entry)
  })
  if (!canEdit || !view.can('setTheme') || number === 0) return null
  if (!open) return <Press says="Edit theme" look="plain" onPress={() => setOpen(true)} />
  return (
    <>
      {current === undefined ? (
        <p>The selected slide has no editable design.</p>
      ) : (
        <ThemeEditor key={slide + JSON.stringify(current)} view={view} initialDesign={current} />
      )}
      <Press says="Close theme" look="plain" onPress={() => setOpen(false)} />
    </>
  )
}
