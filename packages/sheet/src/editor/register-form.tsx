import { Result } from 'effect'
import { readAs, workbookRegistration } from '@office/core'
import { useState, type ReactNode } from 'react'
import { Chosen, Entry, Part, Press } from '@office/draw/editor'
import { signatureOf, type Signature } from '../changing/registered-formula.ts'
import { useEditAsOpened, type Open } from './panel-fields.tsx'
import { setName } from './raw-edits.ts'

export function RegisterForm({ view, onDone }: Open & { readonly onDone: () => void }): ReactNode {
  const edit = useEditAsOpened(view)
  const [provider, setProvider] = useState(''),
    [word, setWord] = useState(''),
    [version, setVersion] = useState('1')
  const [inputs, setInputs] = useState(''),
    [returns, setReturns] = useState<Signature['returns']>('number'),
    [expression, setExpression] = useState('')
  const [problem, report] = useState('')
  const name = 'AO_' + provider.trim() + '_' + word.trim() + '_v' + version.trim()
  const save = (): void => {
    const parameters = inputs.split(',').map((input) => {
      const parts = input.trim().split(/\s+/)
      return { name: parts[0], type: parts.length === 1 ? 'number' : parts.length === 2 ? parts[1] : undefined }
    })
    const signature = readAs(signatureOf, { package: provider.trim(), parameters, version: Number(version), returns })
    if (
      Result.isFailure(signature) ||
      !/^[A-Za-z][A-Za-z0-9]{0,23}$/.test(word.trim()) ||
      String(Number(version)) !== version.trim()
    ) {
      report(
        'Use a package and function name beginning with a letter, a positive version and 1 to 8 parameters of type number, text or boolean.',
      )
      return
    }
    if (edit([setName(name, expression.trim(), { signature: signature.success })], 'Register ' + name)) onDone()
  }
  return (
    <Part title="Workbook function">
      <Entry says="Package" hint="Sales" value={provider} onChange={setProvider} />
      <Entry says="Function name" hint="Gross" value={word} onChange={setWord} />
      <Entry says="Version" value={version} onChange={setVersion} />
      <Entry says="Parameters" hint="price number, units number" value={inputs} onChange={setInputs} />
      <Chosen
        says="Returns"
        value={returns}
        options={[
          { value: 'number', says: 'Number' },
          { value: 'text', says: 'Text' },
          { value: 'boolean', says: 'Boolean' },
        ]}
        onChoose={setReturns}
      />
      <Entry says="Expression" hint="=ROUND(price*units,2)" value={expression} onChange={setExpression} />
      <p className="ao-quiet">
        {word.trim() !== '' && provider.trim() !== '' ? name : 'AO_Sales_Gross_v1'} uses only its parameters. Separate
        them with commas. The default type is number. Changes need a new version.
      </p>
      <p className="ao-quiet">
        Use up to {workbookRegistration.limits.parameters} parameters. After =, enter at most{' '}
        {workbookRegistration.limits.characters} characters and {workbookRegistration.limits.tokens} tokens.
      </p>
      {problem === '' ? null : <p role="alert">{problem}</p>}
      <div className="ao-panel-buttons">
        <Press says="Cancel" look="plain" onPress={onDone} />
        <Press says="Register" look="main" off={expression.trim() === ''} onPress={save} />
      </div>
    </Part>
  )
}
