import { sharedName } from '../model/ids.ts'

const relationLike = /^rId\d{1,6}$|^r[0-9a-z]+x[0-9a-z]+$/
const pathLike = /^word\/(?:document|styles|numbering|settings|footnotes|endnotes|header\d{0,4}|footer\d{0,4}|theme\/theme(?:Override)?\d{0,4}|charts\/(?:chart|chartEx|style|colors|themeOverride)\d{0,4}|diagrams\/(?:data|layout|quickStyle|colors|drawing)\d{0,4}|drawings\/drawing\d{0,4})\.xml$/
export const relationForAll = (id: string): string => (relationLike.test(id) ? id : `rIdN${sharedName(id)}`)
export const pathForAll = (path: string): string => (path === '' || pathLike.test(path) ? path : `word/${/^word\/(header|footer)/.exec(path)?.[1] ?? 'part'}${sharedName(path)}.xml`)
