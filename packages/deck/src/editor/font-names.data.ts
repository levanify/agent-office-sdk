export const fontNames = ['Arial', 'Calibri', 'Cambria', 'Courier New', 'Georgia', 'Helvetica', 'Tahoma', 'Times New Roman', 'Verdana'] as const
export const fontSizes = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 44, 48, 54, 60, 72, 96] as const
export const shapesToAdd = [
  { kind: 'rect', says: 'Rectangle' }, { kind: 'roundRect', says: 'Round rectangle' }, { kind: 'ellipse', says: 'Oval' }, { kind: 'triangle', says: 'Triangle' }, { kind: 'diamond', says: 'Diamond' }, { kind: 'chevron', says: 'Chevron' }, { kind: 'homePlate', says: 'Pentagon arrow' },
  { kind: 'rightArrow', says: 'Arrow right' }, { kind: 'leftArrow', says: 'Arrow left' }, { kind: 'upArrow', says: 'Arrow up' }, { kind: 'downArrow', says: 'Arrow down' }, { kind: 'leftBrace', says: 'Brace left' }, { kind: 'rightBrace', says: 'Brace right' }, { kind: 'wedgeRectCallout', says: 'Speech box' }, { kind: 'star5', says: 'Star' },
] as const
export const linesToAdd = [{ kind: 'line', says: 'Line' }, { kind: 'straightConnector1', says: 'Straight connector' }, { kind: 'bentConnector3', says: 'Connector with corners' }, { kind: 'curvedConnector3', says: 'Curved connector' }] as const
