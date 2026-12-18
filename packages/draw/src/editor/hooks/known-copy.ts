const name = 'ao-last-copy'
const refuse = (): undefined => undefined
function inStore<Found>(go: (store: Storage) => Found): Found | undefined { try { return go(globalThis.localStorage) } catch { return refuse() } }
export function rememberCopy(id: string): void { inStore((store) => { store.setItem(name, id) }) }
export const isOurCopy = (id: string): boolean => id !== '' && inStore((store) => store.getItem(name)) === id
