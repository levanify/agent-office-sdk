import type { ReactNode } from 'react'
import { isFile, type Found } from '../connection/library.ts'
import { KindIcon } from '../controls/kind-icon.tsx'
import { Loads, Nothing } from '../controls/loads.tsx'
import { PreviewTag, previewTag } from '../controls/preview.tsx'
import { useMoments } from '../hooks/moment.ts'
import { useConnection, useOffice } from '../hooks/use-office.ts'
import { LastChanged } from './last-changed.tsx'

interface Group {
  readonly file: Found
  readonly places: readonly Found[]
}
const grouped = (found: readonly Found[]): readonly Group[] =>
  [...new Map(found.map((f) => [f.id, f])).values()].map((file) => ({
    file,
    places: found.filter((f) => f.id === file.id && f.place !== undefined),
  }))
export function SearchScreen({ query }: { readonly query: string }): ReactNode {
  const { library } = useConnection(),
    office = useOffice(),
    moments = useMoments()
  const open = ({ id, kind, place }: Found): void => {
    if (isFile(kind)) office.open(id, place)
    else office.show({ at: 'files', folder: id })
  }
  return (
    <section className="ao-files" aria-label="Search">
      <header className="ao-files-head">
        <h1 className="ao-crumbs">
          <span>Results for &quot;{query}&quot;</span>
        </h1>
      </header>
      <Loads key={query} from={library.found.of(query)} says="Searching" lines={8}>
        {(found) =>
          found.length === 0 ? (
            <Nothing title="Nothing found">
              <p>Search looks at names, headings and text in everything you can open</p>
            </Nothing>
          ) : (
            <ul className="ao-found">
              {grouped(found).map(({ file, places }) => (
                <li key={file.id}>
                  <div className="ao-found-head">
                    <button
                      type="button"
                      className="ao-found-file"
                      aria-description={previewTag(file.kind)}
                      onClick={() => {
                        open({ ...file, place: undefined })
                      }}
                    >
                      <KindIcon kind={file.kind} />
                      <span>{file.title}</span>
                      <PreviewTag kind={file.kind} unheard />
                    </button>
                    <LastChanged entry={file} moments={moments} />
                  </div>
                  {places.map((place) => (
                    <button
                      key={`${place.place ?? ''} ${place.text ?? ''}`}
                      type="button"
                      className="ao-found-place"
                      onClick={() => {
                        open(place)
                      }}
                    >
                      <b>{place.place}</b>
                      <span>{place.text}</span>
                    </button>
                  ))}
                </li>
              ))}
            </ul>
          )
        }
      </Loads>
    </section>
  )
}
