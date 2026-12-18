export const ruleKinds = [
  { value: 'value', says: 'A value is' }, { value: 'text', says: 'A text' }, { value: 'date', says: 'A date is' }, { value: 'highest', says: 'Among the largest' }, { value: 'lowest', says: 'Among the smallest' }, { value: 'average', says: 'Against the average' },
  { value: 'duplicates', says: 'More than once in the cells' }, { value: 'unique', says: 'Only once in the cells' }, { value: 'blanks', says: 'Empty cells' }, { value: 'notBlanks', says: 'Cells that are not empty' }, { value: 'errors', says: 'Errors' }, { value: 'noErrors', says: 'Cells without an error' },
  { value: 'formula', says: 'A formula is true' }, { value: 'colourScale', says: 'A scale of colours' }, { value: 'bar', says: 'Bars in the cells' }, { value: 'icons', says: 'Icons' },
] as const
export const compareNames = [{ value: 'greaterThan', says: 'Greater than' }, { value: 'greaterThanOrEqual', says: 'At least' }, { value: 'lessThan', says: 'Less than' }, { value: 'lessThanOrEqual', says: 'At most' }, { value: 'between', says: 'Between' }, { value: 'notBetween', says: 'Not between' }, { value: 'equal', says: 'Equal to' }, { value: 'notEqual', says: 'Not equal to' }] as const
export const textNames = [{ value: 'contains', says: 'Has in it' }, { value: 'notContains', says: 'Does not have in it' }, { value: 'beginsWith', says: 'Begins with' }, { value: 'endsWith', says: 'Ends with' }] as const
export const periodNames = [{ value: 'today', says: 'Today' }, { value: 'yesterday', says: 'Yesterday' }, { value: 'tomorrow', says: 'Tomorrow' }, { value: 'last7Days', says: 'In the last 7 days' }, { value: 'lastWeek', says: 'Last week' }, { value: 'thisWeek', says: 'This week' }, { value: 'nextWeek', says: 'Next week' }, { value: 'lastMonth', says: 'Last month' }, { value: 'thisMonth', says: 'This month' }, { value: 'nextMonth', says: 'Next month' }] as const
export const averageNames = [{ value: 'above', says: 'Above' }, { value: 'aboveEqual', says: 'Above or equal' }, { value: 'below', says: 'Below' }, { value: 'belowEqual', says: 'Below or equal' }] as const
export const endNames = [{ value: 'min', says: 'The smallest' }, { value: 'max', says: 'The largest' }, { value: 'num', says: 'A number' }, { value: 'percent', says: 'Percent' }, { value: 'percentile', says: 'Percentile' }, { value: 'formula', says: 'A formula' }] as const
export const iconSetNames = [
  { value: '3TrafficLights1', says: '3 lights' }, { value: '3TrafficLights2', says: '3 framed lights' }, { value: '3Arrows', says: '3 arrows' }, { value: '3ArrowsGray', says: '3 grey arrows' }, { value: '3Triangles', says: '3 triangles' }, { value: '3Flags', says: '3 flags' }, { value: '3Signs', says: '3 signs' }, { value: '3Symbols', says: '3 marks in a disc' }, { value: '3Symbols2', says: '3 marks' }, { value: '3Stars', says: '3 stars' },
  { value: '4Arrows', says: '4 arrows' }, { value: '4ArrowsGray', says: '4 grey arrows' }, { value: '4RedToBlack', says: '4 red to black' }, { value: '4Rating', says: '4 ratings' }, { value: '4TrafficLights', says: '4 lights' },
  { value: '5Arrows', says: '5 arrows' }, { value: '5ArrowsGray', says: '5 grey arrows' }, { value: '5Rating', says: '5 ratings' }, { value: '5Quarters', says: '5 quarters' }, { value: '5Boxes', says: '5 boxes' },
] as const
export const lookPresets = [
  { says: 'Red', look: { fill: '#FFC7CE', colour: '#9C0006' } }, { says: 'Yellow', look: { fill: '#FFEB9C', colour: '#9C5700' } }, { says: 'Green', look: { fill: '#C6EFCE', colour: '#006100' } },
  { says: 'Blue', look: { fill: '#DDEBF7', colour: '#1F4E79' } }, { says: 'Grey', look: { fill: '#EDEDED', colour: '#595959' } }, { says: 'Bold', look: { bold: true } },
] as const
export const scalePresets = [
  { says: 'Red to green', colours: ['#F8696B', '#FFEB84', '#63BE7B'] }, { says: 'Green to red', colours: ['#63BE7B', '#FFEB84', '#F8696B'] }, { says: 'Blue to red', colours: ['#5A8AC6', '#FFFFFF', '#F8696B'] }, { says: 'White to green', colours: ['#FFFFFF', '#63BE7B'] }, { says: 'White to red', colours: ['#FFFFFF', '#F8696B'] }, { says: 'White to blue', colours: ['#FFFFFF', '#5A8AC6'] },
] as const
export const allowNames = [{ value: 'list', says: 'One of a list' }, { value: 'wholeNumber', says: 'A whole number' }, { value: 'number', says: 'A number' }, { value: 'date', says: 'A date' }, { value: 'time', says: 'A time' }, { value: 'textLength', says: 'A text of some length' }, { value: 'formula', says: 'What a formula allows' }, { value: 'anything', says: 'Anything, with help only' }] as const
export const wrongNames = [{ value: 'stop', says: 'Do not take it' }, { value: 'warn', says: 'Ask whether to keep it' }, { value: 'mention', says: 'Take it, and say so' }, { value: 'nothing', says: 'Take it and say nothing' }] as const
