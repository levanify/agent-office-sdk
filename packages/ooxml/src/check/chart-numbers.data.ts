export const chartNumbers: ReadonlyMap<string, readonly [least: number, most: number, decimals?: 'decimals']> = new Map([
  ['c:idx', [0, 4_294_967_295]], ['c:order', [0, 4_294_967_295]], ['c:ptCount', [0, 4_294_967_295]], ['c:axId', [0, 4_294_967_295]], ['c:crossAx', [0, 4_294_967_295]], ['c:explosion', [0, 4_294_967_295]], ['c:period', [2, 4_294_967_295]],
  ['c:gapWidth', [0, 500]], ['c:gapDepth', [0, 500]], ['c:overlap', [-100, 100]], ['c:holeSize', [1, 90]], ['c:firstSliceAng', [0, 360]], ['c:bubbleScale', [0, 300]], ['c:secondPieSize', [5, 200]],
  ['c:size', [2, 72]], ['c:lblOffset', [0, 1000]], ['c:tickLblSkip', [1, 4_294_967_295]], ['c:tickMarkSkip', [1, 4_294_967_295]], ['c:logBase', [2, 1000, 'decimals']],
  ['c:style', [1, 48]], ['c:rotX', [-90, 90]], ['c:rotY', [0, 360]], ['c:hPercent', [5, 500]], ['c:depthPercent', [20, 2000]], ['c:perspective', [0, 240]],
])
