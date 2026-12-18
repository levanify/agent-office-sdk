import { isRefusal } from '@office/core'
import { Hono } from 'hono'
import { actionCalled } from '../actions/handlers.ts'
import { perform } from '../actions/perform.ts'
import { answered, jsonOf, refused } from './answers.ts'
import { keyOf } from './caller.ts'
import { describeAll } from './description.ts'
import type { Doors } from './doors.ts'

export function actionRoutes(doors: Doors): Hono {
  const app = new Hono()
  app.get('/v1/description', (c) => {
    c.header('cache-control', 'public, max-age=300')
    return c.json(describeAll(doors.contract, doors.version, doors.types))
  })
  app.post('/v1/:action', async (c, next) => {
    const name = actionCalled(c.req.param('action')), key = keyOf(c, doors)
    if (name === undefined) { await next(); return undefined }
    if (isRefusal(key)) return refused(c, key)
    const raw = await jsonOf(c)
    return isRefusal(raw) ? refused(c, raw) : answered(c, await perform(doors.desk, { key }, name, raw))
  })
  return app
}
