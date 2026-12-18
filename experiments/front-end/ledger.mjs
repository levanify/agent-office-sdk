// What should happen, written the simplest way we could: a list of texts, and where each one is. It shares no code with the editor, and it never asks the editor what is allowed.
export const ledger = (at) => ({ at, texts: [], others: [], gone: [], online: true, count: 0 })
const find = (l, where) => l.texts.filter((t) => t.where === where)
export const field = (l) => find(l, 'field')[0]
export const asked = (l) => field(l) ? undefined : find(l, 'question')[0]
export const waiting = (l) => find(l, 'waiting')
export function record(old, e) {
  const l = { ...old, texts: old.texts.map((t) => ({ ...t })) }, typing = field(l), question = asked(l), mayType = (c) => ![...l.others, ...l.gone].includes(c)
  // A text that moves goes to the end, so each list is in the order in which things happened.
  const move = (t, where, more = {}) => { l.texts = [...l.texts.filter((x) => x !== t), Object.assign(t, { where }, more)] }, drop = (t) => { l.texts = l.texts.filter((x) => x !== t) }
  const number = () => ({ id: ++l.count })
  const taken = (why) => { if (typing?.at === e.at) move(typing, 'question', { why, ...number() }) }
  if (e.kind === 'key' && typing) typing.text += e.letter
  if (e.kind === 'erase' && typing) typing.text = typing.text.substring(0, Math.max(0, typing.text.length - 1))
  if (e.kind === 'key' && !typing && !question && mayType(l.at)) l.texts.push({ at: l.at, text: e.letter, where: 'field', mine: false })
  if ((e.kind === 'enter' || e.kind === 'pick' && !l.gone.includes(e.at)) && typing) move(typing, 'waiting', number())
  if (e.kind === 'pick' && !question && !l.gone.includes(e.at)) l.at = e.at
  if (e.kind === 'escape' && typing) drop(typing)
  if (e.kind === 'leave' && question?.id === e.id) drop(question)
  if (e.kind === 'putIn' && question?.id === e.id && mayType(e.at)) { move(question, 'field', { at: e.at, mine: false, why: undefined, id: undefined }); l.at = e.at }
  if (e.kind === 'held' && l.online && typing?.at === e.at) typing.mine = true
  if (e.kind === 'theyHold') { l.others = [...new Set([...l.others, e.at])]; taken('locked') }
  if (e.kind === 'theyLetGo') l.others = l.others.filter((c) => c !== e.at)
  if (e.kind === 'theyDelete') { l.gone = [...new Set([...l.gone, e.at])]; taken('deleted') }
  if (e.kind === 'offline') { l.online = false; if (typing) typing.mine = false }
  if (e.kind === 'online') l.online = true
  const answered = l.online && waiting(l).find((t) => t.id === e.id)
  if (e.kind === 'accepted' && answered) drop(answered)
  if (e.kind === 'refused' && answered) move(answered, 'question', { why: 'refused' })
  return l
}
