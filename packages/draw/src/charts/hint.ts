import { rightForm } from './packages/server/src/actions/takes-in-words.ts'
import { doc } from './packages/doc/src/public.ts'
import { deck } from './packages/deck/src/public.ts'
import { sheet } from './packages/sheet/src/public.ts'
for (const [t,n,p] of [[doc,'insertBlocks','blocks[2].table.content is missing. "rows" is not known in blocks[2].table'],[doc,'setTableCells','style.fill is not right'],[sheet,'setStyle','fill is not right'],[deck,'setTextStyle','style.colour.opacity is missing'],[sheet,'setCells','values is missing']] as const) { const r = rightForm(t.edits.find((e:any)=>e.name===n)!.input, p, 99999); console.log(n, r?.length, r) }
