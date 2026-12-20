// bun --no-env-file --no-install packages/checks/run/restore.mjs <folder of a backup> [--open-without-knowing] [--as-it-was]
// Puts a backup in the place of the database and the stored files of this computer. Stop the server first. The command itself is the one that customers have.
await import('../../../app/src/server/restore.ts')
