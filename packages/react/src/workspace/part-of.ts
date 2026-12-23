import { oldPage } from '../connection/failure.ts'

export const partOf = <T>(part: Promise<T>): Promise<T> =>
  part.catch(() => {
    throw oldPage()
  })
