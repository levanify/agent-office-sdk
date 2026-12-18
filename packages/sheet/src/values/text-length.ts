import type { ErrorValue } from '../model/cell.ts'
import { failures } from './value.ts'

export const longestText = 32_767
export const fitting = (text: string): string | ErrorValue => text.length > longestText ? failures.value : text
