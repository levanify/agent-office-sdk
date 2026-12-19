import { readFileSync } from 'node:fs'
import { createRequire, registerHooks } from 'node:module'
import { fileURLToPath } from 'node:url'

const { transformSync } = await import(createRequire(import.meta.resolve('vite')).resolve('rolldown/utils'))
registerHooks({ load: (url, context, next) => {
  if (url.endsWith('.css')) return { format: 'module', source: '', shortCircuit: true }
  if (!url.endsWith('.tsx')) return next(url, context)
  const path = fileURLToPath(url), { code, errors } = transformSync(path, readFileSync(path, 'utf8'))
  if (errors.length > 0) throw new Error(`${path}: ${errors[0].message}`)
  return { format: 'module', source: code, shortCircuit: true }
} })
