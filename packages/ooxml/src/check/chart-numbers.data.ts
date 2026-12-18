export interface NumberLimit { readonly least: number; readonly most: number; readonly whole: boolean }
const whole = (least: number, most: number): NumberLimit => ({ least, most, whole: true }), count = whole(0, 4_294_967_295)
export const chartNumbers: ReadonlyMap<string, NumberLimit> = new Map([
  ['c:idx', count], ['c:order', count], ['c:ptCount', count], ['c:axId', count], ['c:crossAx', count], ['c:explosion', count], ['c:period', whole(2, 4_294_967_295)],
  ['c:gapWidth', whole(0, 500)], ['c:gapDepth', whole(0, 500)], ['c:overlap', whole(-100, 100)], ['c:holeSize', whole(1, 90)], ['c:firstSliceAng', whole(0, 360)], ['c:bubbleScale', whole(0, 300)], ['c:secondPieSize', whole(5, 200)],
  ['c:size', whole(2, 72)], ['c:lblOffset', whole(0, 1000)], ['c:tickLblSkip', whole(1, 4_294_967_295)], ['c:tickMarkSkip', whole(1, 4_294_967_295)], ['c:logBase', { least: 2, most: 1000, whole: false }],
  ['c:style', whole(1, 48)], ['c:rotX', whole(-90, 90)], ['c:rotY', whole(0, 360)], ['c:hPercent', whole(5, 500)], ['c:depthPercent', whole(20, 2000)], ['c:perspective', whole(0, 240)],
])
