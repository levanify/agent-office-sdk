import { createElement } from 'react'
import { createRoot } from 'react-dom/client'
import { ChatPage } from './chat-page.tsx'

const officeServer = (): string => document.querySelector<HTMLMetaElement>('meta[name="office-server"]')?.content ?? 'http://localhost:4100'
const chatModel = (): string | undefined => document.querySelector<HTMLMetaElement>('meta[name="office-model"]')?.content
if (chatModel() !== undefined) document.title = 'Office chat'
document.querySelectorAll('.page').forEach((place, at) => { createRoot(place, { identifierPrefix: `page-${at}-` }).render(createElement(ChatPage, { server: officeServer(), model: chatModel() })) })
