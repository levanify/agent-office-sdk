export const levels = ['breaks', 'needs approval', 'test with agents'] as const
export type Level = (typeof levels)[number]
export const instead = {
  gone: 'Keep it, and add the new one beside it. Accept both for as long as somebody sends the old one',
  needed: 'Make it optional, and choose what happens without it, so that nothing changes for those who do not send it',
  missing: 'Keep sending it. If there is nothing to say, send the same thing as before',
  closed: 'Leave it as open or as closed as it was',
  stricter: 'Keep the old limit. Refuse only what never worked, with a message from the edit or action itself',
  words: 'Keep every old word. A new word for an answer goes into a new field, or where we said that words may grow',
  form: 'Keep the old form, and add the new one beside it with a fixed word of its own',
  kind: 'Keep the old kind of value, and add a new field for the new one',
  meaning: 'Take a name that nobody can have used yet',
  default: 'Keep the old default, and let those who want the new one ask for it',
  order: 'Keep the old order, and add a field that asks for another',
  role: 'Keep the old role. If it has to change, add a new action or edit',
  more: 'Ask the owner. More people could do this than before',
  acts: 'Add a new action. People agreed to what the old one does',
  wording: 'Let agents do the fixed tasks with the old and the new words, and compare',
  unclear: 'A person has to look. Say it with words that this check knows, or teach them to the check',
  record: 'Give the new form a new version, and keep reading the old one for good',
  back: 'Let one release read it before the next one writes it',
  example: 'This worked with the last release. Accept it again',
} as const
export type Fault = keyof typeof instead
export const hurts = {
  actions: 'every agent, and every application that uses the API',
  edits: 'agents and applications that make this edit',
  refusals: 'applications that act on this word',
  versions: 'customers whose integration speaks it',
  browser: 'people whose page is still from the last release',
  recorded: 'everyone: their history would not open any more',
  addresses: 'everyone who saved this address',
  components: 'applications that show our editors',
} as const
export type Part = keyof typeof hurts
