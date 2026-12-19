export interface Saved { readonly name: string; readonly text: string }
export function filesInGuide(guide: string): readonly Saved[] {
  return [...guide.matchAll(/[Ss]ave this as `([\w.-]+)`[^\n]*\n\n```\w*\n([\s\S]*?)\n```/g)].map(([, name = '', text = '']) => ({ name, text: `${text}\n` }))
}
export const mistakes: readonly Saved[] = [
  { name: 'wrong-server.ts', text: "import { startServer } from '@office/server'\n\nawait startServer({ address: 4200 })\n" },
  { name: 'wrong-page.tsx', text: "import { ArtifactCard } from '@office/react'\n\nexport const card = <ArtifactCard id=\"art_1\" kind=\"painting\" title=\"Budget\" />\n" },
]
