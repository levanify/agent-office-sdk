import { Activity, useState, type ReactNode } from 'react'
import { IconPress, Press } from '@office/draw/editor'
import type { Me } from '../connection/person-pages.ts'
import type { Screen } from '../connection/office.ts'
import { Nothing, Trouble, Waiting } from '../controls/loads.tsx'
import { BinScreen, SharedScreen } from '../files/bin-screen.tsx'
import { FilesScreen } from '../files/files-screen.tsx'
import { SearchScreen } from '../files/search-screen.tsx'
import { useConnection, useOffice, useOfficeView } from '../hooks/use-office.ts'
import { useStore } from '../hooks/use-store.ts'
import { ApprovalQuestion, ApprovalScreen } from '../review/approval.tsx'
import { DraftScreen } from '../review/draft-screen.tsx'
import { FileScreen } from './file-screen.tsx'
import { Rail, SearchBox } from './rail.tsx'
import { SettingsScreen } from './settings.tsx'
import { ChooseOrganisation, SignIn } from './sign-in.tsx'
import { TabStrip } from './tab-strip.tsx'

export interface WorkspaceProps { readonly files: boolean; readonly ownApp: boolean }
export function Workspace({ files, ownApp }: WorkspaceProps): ReactNode {
  const { session } = useConnection(), office = useOffice(), signed = useStore(session)
  switch (signed.state) {
    case 'asking': return <div className="ao-shell"><main className="ao-main"><Waiting says="Getting your files" lines={8} /></main></div>
    case 'unreachable': return <div className="ao-shell"><main className="ao-main"><Nothing title="The server cannot be reached"><Trouble failure={signed.failure} onAgain={() => { void session.again() }} /></Nothing></main></div>
    case 'in': return <Inside me={signed.me} files={files} ownApp={ownApp} />
    case 'choosing': return <div className="ao-shell ao-door"><ChooseOrganisation arrival={signed.arrival} /></div>
    case 'out': return <div className="ao-shell ao-door">{ownApp ? <SignIn again={signed.again} /> : <Nothing title="You are not signed in">{office.settings.signIn === undefined ? <p>Sign in to this site again</p> : <Press says="Sign in" look="main" onPress={office.renew} />}</Nothing>}</div>
  }
}
function Inside({ me, files, ownApp }: { readonly me: Me; readonly files: boolean; readonly ownApp: boolean }): ReactNode {
  const office = useOffice(), { screen, recent } = useOfficeView(), [rail, setRail] = useState<boolean | undefined>(undefined), here = screen.at === 'file' ? screen.id : undefined
  return <div className="ao-shell" data-rail={files ? rail === undefined ? undefined : rail ? 'shown' : 'hidden' : 'never'}>
    {files ? <Rail me={me} ownApp={ownApp} /> : null}
    <main className="ao-main">
      <TabStrip rail={rail} onRail={() => { setRail(rail === false) }} places={[
        { says: 'Files', icon: 'folder', onPress: () => { office.show({ at: 'files' }) } }, { says: 'Shared with me', icon: 'people', onPress: () => { office.show({ at: 'shared' }) } },
        { says: 'Bin', icon: 'bin', onPress: () => { office.show({ at: 'bin' }) } }, { says: 'Settings', icon: 'settings', lineAbove: true, onPress: () => { office.show({ at: 'settings' }) } },
      ]} />
      {me.notice === undefined ? null : <ul className="ao-notices" role="status"><li>{me.notice}</li></ul>}
      {recent.map((id) => <Activity key={id} mode={id === here ? 'visible' : 'hidden'}><FileScreen id={id} /></Activity>)}
      {here === undefined ? <div className="ao-screen"><div className="ao-narrow-search"><SearchBox /></div><Shown screen={screen} me={me} /></div> : null}
    </main>
    <ApprovalQuestion /><Sayings />
  </div>
}
function Shown({ screen, me }: { readonly screen: Screen; readonly me: Me }): ReactNode {
  switch (screen.at) {
    case 'files': return <FilesScreen folder={screen.folder} />
    case 'search': return <SearchScreen query={screen.query} />
    case 'bin': return <BinScreen />
    case 'shared': return <SharedScreen />
    case 'review': return <DraftScreen file={screen.file} draft={screen.draft} />
    case 'approval': return <ApprovalScreen id={screen.id} />
    case 'settings': return <SettingsScreen me={me} />
    case 'file': return null
  }
}
function Sayings(): ReactNode {
  const { sayings } = useConnection(), now = useStore(sayings)
  return <ul className="ao-sayings" role="status">{now.map((saying) => <li key={saying.id}><span>{saying.message}</span><IconPress says="Close this message" icon="close" onPress={() => { sayings.put(now.filter((s) => s.id !== saying.id)) }} /></li>)}</ul>
}
