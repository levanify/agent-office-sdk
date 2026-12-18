import type { ReactNode } from 'react'
import { oldPage } from '../connection/failure.ts'
import { loadPageAgain } from '../hooks/page.ts'

export function OldPage(): ReactNode {
  return <div className="ao-trouble" role="alert"><p>{oldPage().message}</p><button type="button" className="ao-press" data-look="main" onClick={loadPageAgain}>Load the page again</button></div>
}
