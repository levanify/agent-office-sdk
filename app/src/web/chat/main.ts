import { createElement } from 'react'
import { createRoot } from 'react-dom/client'
import { ChatPage } from './chat-page.tsx'

const officeServer = (): string => document.querySelector<HTMLMetaElement>('meta[name="office-server"]')?.content ?? 'http://localhost:4100'
createRoot(document.querySelector('#page') ?? document.body).render(createElement(ChatPage, { server: officeServer() }))
