export function codeWorkload() {
  const days = Array.from({ length: 77 }, (_, i) => '    ' + (i + 1)).join(',\n')
  const samples = Array.from({ length: 128 }, (_, i) => ({
    source: '{\n\t"batch": ' + (i + 1) + ',  \n\n  "days": [\n' + days + '\n  ]\n}  ',
    language: i % 2 === 0 ? 'json' : 'plain',
    theme: i % 2 === 0 ? 'dark' : 'light',
  }))
  const edits = [
    { edit: 'insertBlocks', where: 'start', blocks: samples.map(() => ({ paragraph: 'Sample' })) },
    ...samples.map((text, index) => ({ edit: 'setText', at: 'paragraph ' + (index + 1), text })),
  ]
  return { samples, edits }
}
