import type { ReactNode } from 'react'
import { WorkspaceInside, type EntryProps } from './entry.tsx'
import { SignIn } from './sign-in.tsx'

export function OwnApp(props: Omit<EntryProps, 'signIn'>): ReactNode {
  return <WorkspaceInside {...props} signIn={SignIn} />
}
