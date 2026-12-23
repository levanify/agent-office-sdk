export function instantOf(said: string): number | undefined {
  const found = /^(\d{4})-(\d\d)-(\d\d)(?:T(\d\d):(\d\d):(\d\d)(?:\.\d+)?(?:Z|([+-])(\d\d):(\d\d))?)?$/.exec(said)
  if (found === null) return undefined
  const [year = 0, month = 0, day = 0, hour = 0, minute = 0, second = 0] = found
      .slice(1, 7)
      .map((part: string | undefined) => Number(part ?? 0)),
    midnight = Date.UTC(year, month - 1, day),
    ahead = (found[7] === '-' ? -1 : 1) * (Number(found[8] ?? 0) * 60 + Number(found[9] ?? 0)),
    at = midnight + ((hour * 60 + minute - ahead) * 60 + second) * 1_000
  return Number.isFinite(at) &&
    new Date(midnight).toISOString().startsWith(said.slice(0, 10)) &&
    hour < 24 &&
    minute < 60 &&
    second < 60
    ? at
    : undefined
}
