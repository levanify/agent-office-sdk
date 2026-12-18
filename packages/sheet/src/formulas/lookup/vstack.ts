import { largest } from '../../model/extremes.ts'
import { made } from '../../values/block-parts.ts'
import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const vstack = defineFunction({
  name: 'VSTACK', takes: ['array*'], least: 1, gives: 'block', errors: 'swallowed',
  calculate: (desk, blocks) => {
    const columns = largest(blocks.map((b) => b.columns), 0), owners = blocks.flatMap((block) => Array.from({ length: block.rows }, (_, row) => ({ block, row })))
    return made(desk, owners.length, columns, (r, c) => { const owner = owners[r]; return owner === undefined || c >= owner.block.columns ? failures.missing : owner.block.at(owner.row, c) })
  },
})
