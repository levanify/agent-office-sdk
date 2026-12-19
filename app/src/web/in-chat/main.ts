import { createElement } from 'react'
import { createRoot } from 'react-dom/client'
import { FileInChat, openInChat } from '@office/react'

createRoot(document.querySelector('#app') ?? document.body).render(createElement(FileInChat, { session: openInChat(window) }))
