// bun --no-env-file --no-install packages/checks/run/backup.mjs <new folder>
// Writes the database and the stored files of this computer into a new folder, as they are at one moment. The server may go on. The command itself is the one that customers have.
await import('../../../app/src/server/backup.ts')
