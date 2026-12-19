const quick = 5_000, calm = 15_000, slow = 30_000, quickTimes = 12, calmTimes = 28
export const waitFor = (quiet: number): number => (quiet < quickTimes ? quick : quiet < calmTimes ? calm : slow)
