export function postgres(address: string, task: 'maintenance' | 'verification' | 'app' | 'door' | 'work' | 'news', max: number, report?: (error: Error) => void): Bun.SQL {
  return new Bun.SQL(address, {
    adapter: 'postgres', max, idleTimeout: 10, connectionTimeout: task === 'news' ? 5 : 15, connection: { application_name: 'office-' + task },
    onclose(error) { if (error !== null && !('code' in error && error.code === 'ERR_POSTGRES_IDLE_TIMEOUT')) report?.(error) },
  })
}
