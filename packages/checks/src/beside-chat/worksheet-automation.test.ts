import { expect, it } from 'vitest'
import { sheetWith } from '../server/changed-in-office.ts'
import { builtPage } from './built-pages.ts'
import { cellsOf, until } from './hands.ts'
import { Site } from './site.ts'

const guest = `
import {actionClient, isRefusal, refuse} from '@office/core'
import {workbooks} from '../../../packages/sheet/src/public.ts'
import {useState} from 'react'

function good(reply){
  if(isRefusal(reply)) throw new Error(reply.refused)
  return reply
}
export function OurApp({server}){
  const [status,show]=useState('Ready')
  const [change,remember]=useState()
  const id=location.pathname.split('/').at(-1)
  const client=actionClient(async(name,body)=>{
    const response=await fetch(server+'/v1/'+name,{method:'POST',headers:{'content-type':'application/json'},credentials:'include',body:JSON.stringify(body)})
    const reply=await response.json()
    return reply.error?refuse(reply.error.refused,reply.error.message):reply
  })
  const read=async(draft)=>good(await client.act('fetch',{id,what:'content',place:'Sheet1!A1:C1',...(draft?{draft}:{})}))
  async function run(mode){
    const before=await read()
    const changeId=before.generation+'-'+crypto.randomUUID()
    if(mode==='undo'){
      good(await client.act('undo',{of:[change],changeId}))
      remember(undefined)
    }else{
      const recipe=[{input:'revenue',at:'Sheet1!A1'},{input:'cost',at:'Sheet1!B1'}]
      const report=good(await workbooks.prepareReport(client,{id,mode,revision:before.revision,recipe,inputs:{revenue:17,cost:5},changeId}))
      const result=good(await report.send()),repeat=good(await report.send())
      if(!result.change||result.change!==repeat.change||result.draft!==repeat.draft) throw new Error('retry mismatch')
      if(mode==='preview'){
        if(!result.draft)throw new Error('missing draft')
        show('preview '+(await read(result.draft)).cells[0].map(cell=>cell.value).join(', '))
        return
      }
      const history=good(await client.act('fetch',{id,what:'history'}))
      const entries=history.changes.filter(item=>item.id===result.change)
      if(entries.length!==1||entries[0].request!==result.request)throw new Error('history mismatch')
      remember(result.change)
    }
    show(mode+' '+(await read()).cells[0].map(cell=>cell.value).join(', '))
  }
  const start=(mode)=>run(mode).catch(error=>show(error.message))
  return <main>
    <button onClick={()=>start('preview')}>Preview report</button>
    <button onClick={()=>start('apply')}>Apply report</button>
    <button disabled={!change} onClick={()=>start('undo')}>Undo report</button>
    <output>{status}</output>
  </main>
}
`
const appFolder = await builtPage('app', guest)

it('T12 runs the same authorized margin report in a browser host and confirms retry history and undo [cap:SH-83]', async () => {
  const site = await Site.open({ appFolder })
  try {
    const { boss, shared } = await site.found()
    const id = await sheetWith(boss, 'Report', [[10, 4, '=A1-B1']], shared)
    const { page, context } = await site.as(boss, '/files/' + id)
    const original = (await boss.read(id))['revision']
    const values = () => cellsOf(boss, id, 'Sheet1!A1:C1')
    const click = async (name: string, expected: string) => {
      await page.getByRole('button', { name }).click()
      await until(() => page.getByRole('status').innerText(), expected)
    }
    await click('Preview report', 'preview 17, 5, 12')
    expect(await values()).toEqual([[10, 4, 6]])
    expect((await boss.read(id))['revision']).toBe(original)
    await click('Apply report', 'apply 17, 5, 12')
    expect(await values()).toEqual([[17, 5, 12]])
    expect((await boss.read(id))['revision']).toBe(Number(original) + 1)
    await click('Undo report', 'undo 10, 4, 6')
    expect(await values()).toEqual([[10, 4, 6]])
    await context.close()
  } finally {
    await site.close()
  }
}, 120000)
