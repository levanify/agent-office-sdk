import { useState } from 'react'
import { isRefusal, type Refusal } from '@office/core'
import { photoPixels, Press } from '@office/draw/editor'
import { scanEan13 } from '../read/ean-13.ts'

export function BarcodeScan({ label, change }: { readonly label: string; readonly change: (code: string) => void }) {
  const [scan, set] = useState<string | Refusal>()
  const examine = async (file: File) => {
    set('pending')
    const image = await photoPixels(file)
    set(isRefusal(image) ? image : scanEan13(image))
  }
  return (
    <div className="ao-record-scan">
      <label>
        Scan a barcode from a photo
        <input
          type="file"
          aria-label={'Scan ' + label}
          accept="image/png,image/jpeg"
          capture="environment"
          disabled={scan === 'pending'}
          onChange={(event) => {
            const file = event.currentTarget.files?.[0]
            event.currentTarget.value = ''
            if (file !== undefined) void examine(file)
          }}
        />
      </label>
      <small>The photo stays on this device.</small>
      {scan === undefined ? null : scan === 'pending' ? (
        <small role="status">Reading photo…</small>
      ) : isRefusal(scan) ? (
        <p role="alert">{scan.message}</p>
      ) : (
        <Press
          says={'Use ' + scan}
          onPress={() => {
            change(scan)
            set(undefined)
          }}
        />
      )}
    </div>
  )
}
