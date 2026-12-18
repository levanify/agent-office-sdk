export type IconShape = 'up' | 'side' | 'down' | 'up_side' | 'down_side' | 'light' | 'framed_light' | 'diamond' | 'triangle' | 'flag' | 'tick' | 'cross' | 'exclamation' | 'tick_disc' | 'cross_disc' | 'exclamation_disc' | 'star_full' | 'star_half' | 'star_empty' | 'rise' | 'flat' | 'fall'
  | 'bars1' | 'bars2' | 'bars3' | 'bars4' | 'bars0' | 'pie0' | 'pie1' | 'pie2' | 'pie3' | 'pie4' | 'boxes0' | 'boxes1' | 'boxes2' | 'boxes3' | 'boxes4'
const red = '#D65532', yellow = '#EDB845', green = '#68A490', grey = '#7F7F7F', black = '#404040', pink = '#F0B5A6', blue = '#4472C4'
export const iconSets: ReadonlyMap<string, readonly (readonly [IconShape, string])[]> = new Map([
  ['3Arrows', [['down', red], ['side', yellow], ['up', green]]], ['3ArrowsGray', [['down', grey], ['side', grey], ['up', grey]]], ['3Flags', [['flag', red], ['flag', yellow], ['flag', green]]],
  ['3TrafficLights1', [['light', red], ['light', yellow], ['light', green]]], ['3TrafficLights2', [['framed_light', red], ['framed_light', yellow], ['framed_light', green]]], ['3Signs', [['diamond', red], ['triangle', yellow], ['light', green]]],
  ['3Symbols', [['cross_disc', red], ['exclamation_disc', yellow], ['tick_disc', green]]], ['3Symbols2', [['cross', red], ['exclamation', yellow], ['tick', green]]],
  ['4Arrows', [['down', red], ['down_side', yellow], ['up_side', yellow], ['up', green]]], ['4ArrowsGray', [['down', grey], ['down_side', grey], ['up_side', grey], ['up', grey]]], ['4RedToBlack', [['light', black], ['light', grey], ['light', pink], ['light', red]]],
  ['4Rating', [['bars1', blue], ['bars2', blue], ['bars3', blue], ['bars4', blue]]], ['4TrafficLights', [['light', black], ['light', red], ['light', yellow], ['light', green]]],
  ['5Arrows', [['down', red], ['down_side', yellow], ['side', yellow], ['up_side', yellow], ['up', green]]], ['5ArrowsGray', [['down', grey], ['down_side', grey], ['side', grey], ['up_side', grey], ['up', grey]]],
  ['5Rating', [['bars0', blue], ['bars1', blue], ['bars2', blue], ['bars3', blue], ['bars4', blue]]], ['5Quarters', [['pie0', black], ['pie1', black], ['pie2', black], ['pie3', black], ['pie4', black]]],
  ['3Stars', [['star_empty', yellow], ['star_half', yellow], ['star_full', yellow]]], ['3Triangles', [['fall', red], ['flat', yellow], ['rise', green]]], ['5Boxes', [['boxes0', blue], ['boxes1', blue], ['boxes2', blue], ['boxes3', blue], ['boxes4', blue]]],
])
export const iconPaths: Readonly<Record<'up' | 'side' | 'down' | 'up_side' | 'down_side' | 'diamond' | 'triangle' | 'flag' | 'tick' | 'cross' | 'exclamation' | 'rise' | 'flat' | 'fall' | 'star' | 'half_star', string>> = {
  up: 'M8 1L14 8H10.5V15H5.5V8H2Z', down: 'M8 15L2 8H5.5V1H10.5V8H14Z', side: 'M15 8L8 14V10.5H1V5.5H8V2Z', up_side: 'M13.5 2.5V11.5L10.4 8.8L5.2 14L2 10.8L7.2 5.6L4.5 2.5Z', down_side: 'M13.5 13.5H4.5L7.2 10.4L2 5.2L5.2 2L10.4 7.2L13.5 4.5Z',
  diamond: 'M8 1L15 8L8 15L1 8Z', triangle: 'M8 1.5L15 14.5H1Z', flag: 'M2.5 1H4V2L14 5.5L4 9.5V15H2.5Z', tick: 'M2 8.5L4.2 6.3L6.8 8.9L12 3L14 5L6.8 13Z', cross: 'M3 4.8L4.8 3L8 6.2L11.2 3L13 4.8L9.8 8L13 11.2L11.2 13L8 9.8L4.8 13L3 11.2L6.2 8Z',
  exclamation: 'M6.5 2H9.5L9 10H7ZM6.7 11.5H9.3V14H6.7Z', rise: 'M8 4L15 12H1Z', flat: 'M1 6.5H15V9.5H1Z', fall: 'M8 12L1 4H15Z',
  star: 'M8 1L10.1 5.6L15 6.2L11.4 9.6L12.3 14.5L8 12.1L3.7 14.5L4.6 9.6L1 6.2L5.9 5.6Z', half_star: 'M8 1V12.1L3.7 14.5L4.6 9.6L1 6.2L5.9 5.6Z',
}
