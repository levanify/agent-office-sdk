import { fileFormats } from '@office/core'
export interface DeckForm { readonly main: string; readonly plain: string; readonly type: string; readonly ending: 'pptx' | 'pptm' | 'potx' | 'potm' | 'ppsx' | 'ppsm' }
const office = 'application/vnd.openxmlformats-officedocument.presentationml', macros = 'application/vnd.ms-powerpoint'
const show = `${office}.presentation`, template = `${office}.template`, slideshow = `${office}.slideshow`
export const usualForm: DeckForm = { main: `${show}.main+xml`, plain: `${show}.main+xml`, type: show, ending: 'pptx' } as const
export const deckForms: readonly DeckForm[] = [
  usualForm, { main: `${template}.main+xml`, plain: `${template}.main+xml`, type: template, ending: 'potx' }, { main: `${slideshow}.main+xml`, plain: `${slideshow}.main+xml`, type: slideshow, ending: 'ppsx' },
  { main: `${macros}.presentation.macroEnabled.main+xml`, plain: `${show}.main+xml`, type: `${macros}.presentation.macroEnabled.12`, ending: 'pptm' }, { main: `${macros}.template.macroEnabled.main+xml`, plain: `${template}.main+xml`, type: `${macros}.template.macroEnabled.12`, ending: 'potm' },
  { main: `${macros}.slideshow.macroEnabled.main+xml`, plain: `${slideshow}.main+xml`, type: `${macros}.slideshow.macroEnabled.12`, ending: 'ppsm' },
] as const
export const endings = fileFormats.deck.endings
export const formOf = (type: string): DeckForm | undefined => deckForms.find((f) => f.main.toLowerCase() === type.toLowerCase())
