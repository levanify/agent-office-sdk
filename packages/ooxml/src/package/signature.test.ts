import { describe, expect, it } from 'vitest'
import { bytesOfText } from '../xml/encoding.ts'
import { isSigned, withoutSignature } from './signature.ts'

describe('a file that is no Office package', () => {
  it.each(['a,b\n1,2\n', '', 'PK but not a package'])('F10 has no signature and stays as it is: %j', (text) => {
    const bytes = bytesOfText(text)
    expect(isSigned(bytes)).toBe(false)
    expect(withoutSignature(bytes)).toBe(bytes)
  })
})
