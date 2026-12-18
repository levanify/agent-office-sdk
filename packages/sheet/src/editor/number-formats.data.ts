export const numberFormats = [
  { id: 'general', says: 'General', code: 'General' },
  { id: 'number', says: 'Number', code: '#,##0.00' },
  { id: 'whole', says: 'Whole number', code: '#,##0' },
  { id: 'brackets', says: 'Number, negatives in brackets', code: '#,##0_);(#,##0);"-"_)' },
  { id: 'currency', says: 'Currency', code: '"$"#,##0.00' },
  { id: 'accounting', says: 'Accounting', code: '_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)' },
  { id: 'multiple', says: 'Multiple', code: '0.0"x"' },
  { id: 'percent', says: 'Percent', code: '0.0%' },
  { id: 'points', says: 'Millions', code: '#,##0.0,,"m"' },
  { id: 'date', says: 'Date', code: 'd mmm yyyy' },
  { id: 'month', says: 'Month and year', code: 'mmm yy' },
  { id: 'time', says: 'Time', code: 'h:mm' },
  { id: 'science', says: 'Scientific', code: '0.00E+00' },
  { id: 'text', says: 'Text', code: '@' },
] as const
export const fontNames = ['Arial', 'Calibri', 'Cambria', 'Courier New', 'Georgia', 'Helvetica', 'Tahoma', 'Times New Roman', 'Verdana'] as const
export const fontSizes = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48] as const
export const numberCodes = ['General', '0', '0.00', '#,##0', '#,##0.0', '#,##0_);(#,##0)', '#,##0.0_);(#,##0.0);"-"_)', '0%', '0.0%', '0.0%;(0.0%)', '0.0"x"', '0.00"x"', '#,##0.0,', '#,##0.0,,', '"$"#,##0', '[$€-2] #,##0', '"£"#,##0', 'd mmm yyyy', 'yyyy-mm-dd', 'mmm yy', 'h:mm', '[h]:mm', '0.00E+00', '# ?/?', '@'] as const
export const lineNames = [{ value: 'thin', says: 'Thin' }, { value: 'medium', says: 'Medium' }, { value: 'thick', says: 'Thick' }, { value: 'double', says: 'Double' }, { value: 'hair', says: 'Hairline' }, { value: 'dotted', says: 'Dotted' }, { value: 'dashed', says: 'Dashed' }, { value: 'dashDot', says: 'Dash and dot' }, { value: 'mediumDashed', says: 'Medium dashed' }] as const
export const borderSides = [{ side: 'all', says: 'All' }, { side: 'outline', says: 'Outside' }, { side: 'inside', says: 'Inside' }, { side: 'top', says: 'Above' }, { side: 'bottom', says: 'Below' }, { side: 'left', says: 'Left' }, { side: 'right', says: 'Right' }, { side: 'diagonalUp', says: 'Rising' }, { side: 'diagonalDown', says: 'Falling' }] as const
