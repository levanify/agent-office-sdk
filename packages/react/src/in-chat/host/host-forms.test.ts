import { Result, Schema } from 'effect'
import { readAs } from '@office/core'
import { describe, expect, it } from 'vitest'
import { Greeting, HostContext, Message, ToolResult } from './host-forms.ts'

describe('what a chat app sends', () => {
  it('T22 reads each kind of message with only the fields that the standard asks for', () => {
    for (const message of [
      { jsonrpc: '2.0', id: 1, result: {} },
      { jsonrpc: '2.0', id: 1, error: { code: -32_000 } },
      { jsonrpc: '2.0', method: 'ping', id: 'a' },
      { jsonrpc: '2.0', method: 'ui/notifications/tool-result' },
    ])
      expect(Result.isSuccess(readAs(Message, message))).toBe(true)
    for (const other of [undefined, 'hello', { method: 'ping' }, { jsonrpc: '1.0', method: 'ping' }])
      expect(Result.isSuccess(readAs(Message, other))).toBe(false)
    expect(Schema.decodeUnknownSync(Greeting)({})).toEqual({})
    expect(Schema.decodeUnknownSync(ToolResult)({ content: [] })).toEqual({ content: [] })
  })
  it('T22 loses only the part that it cannot read', () => {
    expect(
      Schema.decodeUnknownSync(HostContext)({
        theme: 'sepia',
        displayMode: 'inline',
        safeAreaInsets: { top: 'x', left: 4 },
        containerDimensions: { height: -1, maxWidth: 300 },
      }),
    ).toEqual({
      theme: undefined,
      displayMode: 'inline',
      safeAreaInsets: { top: undefined, left: 4 },
      containerDimensions: { height: undefined, maxWidth: 300 },
    })
  })
})
