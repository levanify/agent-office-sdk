import { localCell } from './sheet-address.ts'
export const spillBlocker = localCell.optional().describe('First cell in this sheet blocking the array, in A1 notation')
