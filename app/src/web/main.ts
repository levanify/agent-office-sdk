import { createElement } from 'react'
import { createRoot } from 'react-dom/client'
import { OurApp } from './our-app.tsx'

createRoot(document.querySelector('#app') ?? document.body).render(createElement(OurApp, { server: window.location.origin }))
