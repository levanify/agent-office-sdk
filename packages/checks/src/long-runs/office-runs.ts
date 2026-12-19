import type { LongRun } from './frame.ts'
import { faults } from './faults.ts'
import { twoOrganisations } from './two-organisations.ts'

export const officeRuns: Readonly<Record<string, LongRun>> = { 'office-faults': faults, 'office-organisations': twoOrganisations }
