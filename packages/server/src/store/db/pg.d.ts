declare module 'pg' {
  interface Result { readonly rows: readonly unknown[]; readonly rowCount: number | null }
  interface PoolClient {
    readonly query: (text: string | { readonly name?: string; readonly text: string; readonly values: readonly unknown[] }) => Promise<Result>
    readonly release: (broken?: boolean | Error) => void
    on(event: 'error', listener: (error: Error) => void): void
    on(event: 'notification', listener: (news: { readonly channel: string; readonly payload: string | undefined }) => void): void
    on(event: 'notice', listener: (notice: { readonly message: string | undefined }) => void): void
  }
  class Pool {
    constructor(options: { readonly connectionString: string; readonly max?: number; readonly idleTimeoutMillis?: number; readonly connectionTimeoutMillis?: number; readonly query_timeout?: number })
    connect(): Promise<PoolClient>
    end(): Promise<void>
    query(query: { readonly text: string; readonly values?: readonly unknown[] }): Promise<Result>
    on(event: 'error', listener: (error: Error) => void): void
    on(event: 'connect', listener: (client: PoolClient) => void): void
  }
  export { Pool, PoolClient }
}
