export const when = (moment: string): string => {
  const at = new Date(moment)
  return Number.isNaN(at.getTime())
    ? ''
    : new Intl.DateTimeFormat(undefined, { dateStyle: 'medium', timeStyle: 'short' }).format(at)
}
export const short = (text: string): string => (text.length > 60 ? `${text.slice(0, 58)}...` : text)
