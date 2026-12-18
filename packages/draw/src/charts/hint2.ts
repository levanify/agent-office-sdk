import { doc } from './packages/doc/src/public.ts'
import { z } from 'zod'
const s: any = z.toJSONSchema(doc.edits.find((e:any)=>e.name==='insertBlocks')!.input, {io:'input',unrepresentable:'any',reused:'inline'})
console.log(JSON.stringify(s.properties.blocks).slice(0,300)); console.log(JSON.stringify(s.properties.blocks.items?.anyOf?.map((x:any)=>[Object.keys(x), Object.keys(x.properties??{})])))
