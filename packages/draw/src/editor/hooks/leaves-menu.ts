import type { KeyboardEvent } from 'react'

export const leavesMenu = ({ key, currentTarget }: KeyboardEvent): boolean =>
  key === 'Escape' && currentTarget.ownerDocument.querySelector('[popover="auto"]:popover-open') !== null
