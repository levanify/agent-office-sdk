export const guest = `
import {OfficeProvider,OfficeWorkspace} from '@office/react'

const consent=async(scope)=>{
  document.documentElement.dataset.consent=scope.kind
  const mode=localStorage.getItem('fixture')
  if(mode==='decline')return undefined
  const data=new Uint8Array(32).fill(mode==='other'?89:67)
  return crypto.subtle.importKey('raw',data,'AES-GCM',false,['encrypt','decrypt'])
}
export function OurApp({server}){
  return <OfficeProvider server={server} recoverEdits={consent}><OfficeWorkspace boardFrames ownApp /></OfficeProvider>
}
`
