import { isRefusal, refuse } from '@office/core'
import { Hono } from 'hono'
import { actionCalled } from '../actions/handlers.ts'
import { perform } from '../actions/perform.ts'
import { answered, jsonOf, refused } from './answers.ts'
import { keyOf } from './caller.ts'
import type { Doors } from './doors.ts'

const mostActions = 600
export function actionRoutes(doors: Doors): Hono {
  const app = new Hono()
  app.get('/v1/description', (c) => {
    const edits = new Map([...doors.types].map(([name, type]) => [name, type.edits.map(({ name: edit, says, role, refuses, input, example }) => ({ name: edit, does: says, role, refuses, input, example }))]))
    c.header('cache-control', 'public, max-age=300')
    return c.json(doors.contract.describe(doors.version, edits))
  })
  app.post('/v1/:action', async (c, next) => {
    const name = actionCalled(c.req.param('action')), key = keyOf(c, doors)
    if (name === undefined) { await next(); return undefined }
    if (isRefusal(key)) return refused(c, key)
    if (!doors.pace.isWithin(`key ${key}`, mostActions)) return refused(c, refuse('too_many', 'This is too much at once. Wait a minute'))
    const raw = await jsonOf(c)
    return isRefusal(raw) ? refused(c, raw) : answered(c, await perform(doors.desk, { key }, name, raw))
  })
  return app
}
