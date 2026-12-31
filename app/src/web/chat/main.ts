import { beginWith, type NotDone } from '@office/draw/editor/effect'
import { createElement } from 'react'
import { createRoot } from 'react-dom/client'
import { ChatPage, signedIn } from './chat-page.tsx'

const officeServer = (): string =>
  document.querySelector<HTMLMetaElement>('meta[name="office-server"]')?.content ?? 'http://localhost:4100'
const chatModel = (): string | undefined =>
  document.querySelector<HTMLMetaElement>('meta[name="office-model"]')?.content
if (chatModel() !== undefined) document.title = 'Office chat'
document.querySelectorAll('.page').forEach((place, at) => {
  const root = createRoot(place, { identifierPrefix: 'page-' + String(at) + '-' })
  const connect = () => {
    root.render(createElement('p', { role: 'status' }, 'Opening Office…'))
    beginWith(
      signedIn(),
      (token) => root.render(createElement(ChatPage, { server: officeServer(), model: chatModel(), token })),
      report,
    )
  }
  function report({ cause }: NotDone): void {
    const detail =
      cause instanceof TypeError ? 'Could not reach Office. Check your connection.' : 'Could not sign in to Office.'
    root.render(
      createElement(
        'section',
        { role: 'alert' },
        createElement('p', null, detail),
        createElement('button', { type: 'button', onClick: connect }, 'Try again'),
      ),
    )
  }
  connect()
})
