import { expect, it } from 'vitest'
import { run } from '../../factory/closed/programs.ts'
import { ourRepository } from './small-repository.ts'

it('R07 serves an editor address without a spare browser and shares a pending launch across opens', async () => {
  const probe = `
import { chromium } from 'playwright-core'
import { servePage } from './run/sheet-editor-page.mjs'
let launches=0
chromium.launch=async()=>{launches++;await new Promise(go=>setTimeout(go,40));throw Error('simulated unavailable browser')}
const served=await servePage()
try{
 const result=await fetch(served.address)
 console.log('address',result.status,launches)
 await result.text()
 const tasks=await Promise.allSettled([served.open(),served.open()])
 console.log('opens',launches,tasks.map(t=>t.status==='rejected'?t.reason.message:t.status).join(','))
}finally{await served.close()}
console.log('closed',await fetch(served.address).then(()=>false,()=>true))
`
  const ran = await run(process.execPath, ['--no-env-file', '--no-install', '-e', probe], {
    in: ourRepository + 'packages/checks',
    minutes: 1,
  })
  expect(ran.out).toContain('address 200 0')
  expect(ran.out).toContain('opens 1 simulated unavailable browser,simulated unavailable browser')
  expect(ran.out).toContain('closed true')
  expect(ran.code).toBe(0)
}, 75_000)
