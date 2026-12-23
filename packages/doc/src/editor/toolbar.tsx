import type { MouseEvent, ReactNode } from 'react'
import {
  BarGap,
  Choice,
  Colours,
  IconPress,
  Menu,
  isApple,
  usePart,
  usePartOfFile,
  useRead,
  type MenuItem,
} from '@office/draw/editor'
import { makeList, restyle } from './command-edits.ts'
import { command, mayRun, run, type CommandName } from './commands.ts'
import { shownKeys } from './doc-keys.ts'
import { cellNames, itemsOf } from './menu-choices.ts'
import { bulletLooks, fontNames, fontSizes, highlights, lineSpacings, numberLooks } from './names.data.ts'
import type { Open } from './panel-fields.tsx'
import { isRestricted } from '../model/word-forms.ts'
import { setParagraphStyle } from './raw-edits.ts'
import { inkFor } from './style-names.ts'

function Do({ view, name }: Open & { readonly name: CommandName }): ReactNode {
  const look = usePart(view.followers, 'state', () => view.lookShown),
    known = command(name),
    { says, icon, on } = known,
    keys = shownKeys(name, isApple())
  return (
    <IconPress
      says={keys === undefined ? says : `${says} (${keys})`}
      icon={icon ?? 'more'}
      {...(on === undefined ? {} : { on: on(look) })}
      off={!mayRun(look, known)}
      onPress={() => {
        run(view, name)
      }}
    />
  )
}
function History({ view }: Open): ReactNode {
  const canUndo = usePartOfFile(view.host, (v) => v.canUndo),
    canRedo = usePartOfFile(view.host, (v) => v.canRedo),
    typing = usePart(view.followers, 'state', () => view.writing.writer.draft !== undefined),
    apple = isApple()
  return (
    <>
      <IconPress
        says={`Undo (${shownKeys('undo', apple) ?? ''})`}
        icon="undo"
        off={!canUndo && !typing}
        onPress={() => {
          run(view, 'undo')
        }}
      />
      <IconPress
        says={`Redo (${shownKeys('redo', apple) ?? ''})`}
        icon="redo"
        off={!canRedo}
        onPress={() => {
          run(view, 'redo')
        }}
      />
    </>
  )
}
function StyleChoice({ view }: Open): ReactNode {
  const {
      paragraph: { style },
      canEdit,
    } = usePart(view.followers, 'state', () => view.lookShown),
    { names } = usePart(view.followers, 'state', () => view.styles),
    standard = names[0] ?? 'Normal',
    now = style ?? standard,
    all = names.includes(now) ? names : [now, ...names]
  return (
    <Choice
      says="Style"
      value={now}
      options={all.map((n) => ({ value: n, says: n }))}
      off={!canEdit}
      width={124}
      onChoose={(named) => {
        view.edit([setParagraphStyle(view.chosenParagraphs, { named })], `Style ${named}`)
      }}
    />
  )
}
function Looks({ view }: Open): ReactNode {
  const look = usePart(view.followers, 'state', () => view.lookShown),
    { text, canEdit } = look,
    off = !canEdit,
    names = [...new Set([text.font, ...fontNames])],
    sizes = [...new Set<number>([Math.round(text.size * 10) / 10, ...fontSizes])].sort((a, b) => a - b),
    facts = usePart(view.followers, 'state', () => view.styles)
  return (
    <>
      <span className="ao-bar-part" data-until="4">
        <Choice
          says="Font"
          value={text.font}
          options={names.map((n) => ({ value: n, says: n }))}
          off={off}
          width={112}
          onChoose={(font) => {
            restyle(view, { font }, { font }, 'Change the font')
          }}
        />
        <Choice
          says="Font size"
          value={String(Math.round(text.size * 10) / 10)}
          options={sizes.map((n) => ({ value: String(n), says: String(n) }))}
          off={off}
          width={58}
          onChoose={(n) => {
            restyle(view, { size: Number(n) }, { size: Number(n) }, 'Change the font size')
          }}
        />
      </span>
      <BarGap />
      <Do view={view} name="bold" />
      <Do view={view} name="italic" />
      <Do view={view} name="underline" />
      <Menu
        says="More looks of text"
        icon="down"
        off={off}
        items={itemsOf(view, look, [
          'strike',
          'raised',
          'lowered',
          'allCapitals',
          'smallCapitals',
          'line',
          'larger',
          'smaller',
          'line',
          'plain',
        ])}
      />
      <Colours
        says="Text colour"
        icon="textColour"
        value={text.colour}
        off={off}
        theme={facts.swatches}
        none="As the style says"
        onChoose={(colour) => {
          restyle(
            view,
            { colour: colour === null ? null : inkFor(facts, colour) },
            { colour: colour ?? '#000000' },
            'Text colour',
          )
        }}
      />
      <Menu
        says="Highlight"
        icon="fill"
        off={off}
        items={highlights.map(({ says, value }) => ({
          says,
          on: value !== null && text.highlight?.toUpperCase() === value,
          onPress: () => {
            restyle(view, { highlight: value }, { highlight: value ?? undefined }, 'Highlight')
          },
        }))}
      />
    </>
  )
}
function Paragraphs({ view }: Open): ReactNode {
  const look = usePart(view.followers, 'state', () => view.lookShown),
    {
      paragraph: { align, line },
      canEdit,
    } = look,
    off = !canEdit,
    icon =
      align === 'centre' ? 'alignCentre' : align === 'right' ? 'alignRight' : align === 'left' ? 'alignLeft' : 'justify'
  const spacing: readonly MenuItem[] = [
    ...lineSpacings.map((n) => ({
      says: n === 1 ? 'Single' : String(n),
      on: line === n,
      onPress: () => {
        view.restyleParagraphs({ lineSpacing: n }, 'Line spacing')
      },
    })),
    {
      says: 'More about this paragraph',
      lineAbove: true,
      onPress: () => {
        if (view.panel !== 'paragraph') view.openPanel('paragraph')
      },
    },
  ]
  const signs: readonly MenuItem[] = bulletLooks.map(({ value, says }) => ({
      says,
      onPress: () => {
        makeList(view, { sign: value }, 'bullet', false)
      },
    })),
    numbers: readonly MenuItem[] = [
      ...numberLooks.map(({ value, says }) => ({
        says,
        onPress: () => {
          makeList(view, { numbers: value }, 'numbers', false)
        },
      })),
      ...itemsOf(view, look, ['restart', 'continue']).map((item, i) => ({ ...item, lineAbove: i === 0 })),
    ]
  return (
    <>
      <span className="ao-bar-part" data-until="2">
        <BarGap />
        <Menu
          says="Align text"
          icon={icon}
          off={off}
          items={itemsOf(view, look, ['left', 'centre', 'right', 'justify'])}
        />
        <Do view={view} name="bullets" />
        <Menu says="Kinds of bullets" icon="down" off={off} items={signs} />
        <Do view={view} name="numbers" />
        <Menu says="Kinds of numbers" icon="down" off={off} items={numbers} />
      </span>
      <span className="ao-bar-part" data-until="1">
        <Do view={view} name="outdent" />
        <Do view={view} name="indent" />
        <Menu says="Line spacing" icon="wrap" off={off} items={spacing} />
      </span>
    </>
  )
}
const moved = [
  { until: 2, names: ['left', 'centre', 'right', 'justify', 'line', 'bullets', 'numbers', 'line'] },
  { until: 1, names: ['outdent', 'indent', 'paragraph'] },
] as const
export type InsertDialog =
  'code' | 'equation' | 'bookmark' | 'subject' | 'control' | 'form' | 'fields' | 'fragments' | 'slots' | 'merge'
export function Toolbar({ view, onInsert }: Open & { readonly onInsert: (name: InsertDialog) => void }): ReactNode {
  const look = usePart(view.followers, 'state', () => view.lookShown),
    outsideParagraph =
      look.where !== 'body' ||
      look.table !== undefined ||
      look.picture !== undefined ||
      view.over.from.block !== view.over.to.block,
    restricted = usePart(view.followers, 'state', () => isRestricted(view.doc)),
    owns = useRead(view.host, () => view.host.memberDirectory !== undefined),
    keep = (event: MouseEvent): void => {
      if (!(event.target instanceof HTMLSelectElement) && !(event.target instanceof HTMLInputElement))
        event.preventDefault()
    }
  return (
    <div data-round="bar" className="ao-bar ao-doc-bar" role="toolbar" aria-label="Editing" onMouseDown={keep}>
      {look.canEdit ? (
        <>
          <History view={view} />
          <BarGap />
          <StyleChoice view={view} />
          <Looks view={view} />
          <Paragraphs view={view} />
          <span className="ao-bar-more">
            <Menu
              says="More"
              icon="more"
              items={moved.flatMap(({ until, names }) =>
                itemsOf(view, look, names).map((item) => ({ ...item, until })),
              )}
            />
          </span>
          <BarGap />
        </>
      ) : null}
      <span className="ao-bar-part ao-doc-menus">
        {look.canEdit ? (
          <Menu
            says="Insert"
            shown="Insert"
            items={[
              ...itemsOf(view, look, [
                'table',
                'picture',
                'chart',
                'webLink',
                'fileLink',
                'line',
                'pageBreak',
                'columnBreak',
                'sectionBreak',
                'line',
                'footnote',
                'caption',
                'reference',
                'publication',
                'contents',
                'special',
              ]),
              ...(view.can('control')
                ? [
                    {
                      says: 'Choice or status',
                      off: outsideParagraph || restricted,
                      onPress: () => onInsert('control'),
                    },
                  ]
                : []),
              ...(restricted || owns ? [{ says: 'Protected form', onPress: () => onInsert('form') }] : []),
              ...(view.can('bookmark')
                ? [{ says: 'Bookmark', off: outsideParagraph, onPress: () => onInsert('bookmark') }]
                : []),
              ...(view.can('endnote')
                ? [
                    {
                      says: 'Endnote',
                      off: outsideParagraph,
                      onPress: () => {
                        if (view.panel !== 'notes') view.openPanel('notes')
                      },
                    },
                  ]
                : []),
              ...(view.can('equation')
                ? [
                    {
                      says: 'Equation',
                      off: outsideParagraph,
                      onPress: () => onInsert('equation'),
                    },
                  ]
                : []),
              {
                says: 'Code sample',
                off: outsideParagraph,
                onPress: () => onInsert('code'),
              },
              {
                says: 'Subject index',
                off: look.where !== 'body' || look.table !== undefined || look.picture !== undefined,
                onPress: () => onInsert('subject'),
              },
              {
                says: 'Word fields',
                off: look.where !== 'body' || look.picture !== undefined,
                onPress: () => onInsert('fields'),
              },
              {
                says: 'Fragments',
                off: look.where !== 'body' || look.picture !== undefined,
                onPress: () => onInsert('fragments'),
              },
              { says: 'Template data', off: false, onPress: () => onInsert('slots') },
              { says: 'Merge recipients', off: false, onPress: () => onInsert('merge') },
            ]}
          />
        ) : null}
        {look.canEdit ? (
          <Menu
            says="Layout"
            shown="Layout"
            items={itemsOf(view, look, ['page', 'edges', 'line', 'styles', 'paragraph', 'line', 'updateContents'])}
          />
        ) : null}
        {look.table !== undefined && look.canEdit ? (
          <Menu says="Table" shown="Table" items={itemsOf(view, look, [...cellNames, 'line', 'tableLook'])} />
        ) : null}
        <Menu
          says="Review"
          shown="Review"
          items={itemsOf(view, look, [
            'comment',
            'changes',
            'line',
            'source',
            'sources',
            'links',
            'notes',
            'line',
            'checks',
          ])}
        />
      </span>
      <BarGap />
      <Do view={view} name="outline" />
      <Do view={view} name="find" />
    </div>
  )
}
