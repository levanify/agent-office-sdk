import * as Option from 'effect/Option'
import * as Schema from 'effect/Schema'
import * as SchemaTransformation from 'effect/SchemaTransformation'

const day = String.raw`(?:(?:\d\d[2468][048]|\d\d[13579][26]|\d\d0[48]|[02468][048]00|[13579][26]00)-02-29|\d{4}-(?:(?:0[13578]|1[02])-(?:0[1-9]|[12]\d|3[01])|(?:0[469]|11)-(?:0[1-9]|[12]\d|30)|(?:02)-(?:0[1-9]|1\d|2[0-8])))`,
  minute = String.raw`(?:[01]\d|2[0-3]):[0-5]\d`,
  zone = String.raw`(?:Z|([+-](?:[01]\d|2[0-3]):[0-5]\d))`,
  exact = String.raw`${minute}:[0-5]\d(?:\.\d+)?`
export const isCalendarDate = Schema.isPattern(new RegExp(`^${day}$`), { message: 'Invalid ISO date', format: 'date' })
export const calendarDate = Schema.String.check(isCalendarDate)
export const isMoment = Schema.isPattern(new RegExp(String.raw`^${day}T(?:${minute}:[0-5]\d(?:\.\d+)?(?:Z))$`), {
  message: 'Invalid ISO datetime',
  format: 'date-time',
})
export const date = Schema.Date.annotate({ wanted: 'date' })
export const isLocalTime = Schema.isPattern(
  new RegExp(String.raw`^${day}T(?:${exact}${zone}|${minute}(?::[0-5]\d(?:\.\d+)?)?)$`),
  { message: 'Invalid ISO datetime' },
)
const readsAs = Schema.decodeUnknownOption(Schema.URLFromString)
const fits = (text: string, protocol: string): boolean =>
  (!protocol.startsWith('http') || /^https?:\/\//i.test(text)) &&
  Option.isSome(readsAs(text)) &&
  (protocol === '' || new RegExp(`^${protocol}:`, 'i').test(text))
type Protocol = 'https?' | 'file' | ''
export const isAddress = (protocol: Protocol = '') =>
  Schema.makeFilter<string>((text) => fits(text, protocol), { message: 'Invalid URL' })
const tidy = SchemaTransformation.transform<string, string>({
  decode: (text) => text.trim().replaceAll(/[\t\n\r]/g, ''),
  encode: (text) => text,
})
export const address = (protocol: Protocol = '') =>
  Schema.String.pipe(Schema.decodeTo(Schema.String.check(isAddress(protocol)).annotate({ format: 'uri' }), tidy))
