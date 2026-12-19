import { comparedWithExcel, sources, workbooksIn } from './public-workbooks.ts'
for (const [source, folder] of Object.entries(sources)) {
  const files = await workbooksIn(`./reference/${folder}`); let excel = 0, bad = 0, same = 0; const odd: string[] = []
  for (const f of files) { try { const w = await comparedWithExcel(f); if (w === undefined) continue; excel++; for (const c of w.cells) if (c.is === 'same') same++; else odd.push(`${f.split('/').at(-1)} ${c.is} ${c.place} ${c.formula.slice(0, 90)} excel ${c.excel.slice(0, 30)} ours ${c.ours.slice(0, 30)}`) } catch (e) { bad++; odd.push(`CANNOT ${f.split('/').at(-1)} ${String(e).slice(0, 150)}`) } }
  console.log(`== ${source}: ${files.length} files, ${excel} by Excel, ${bad} cannot, ${same} same, ${odd.length} odd`); for (const o of odd) console.log(o)
}
