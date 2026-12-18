export const datePeriods = ['today', 'yesterday', 'tomorrow', 'last7Days', 'lastWeek', 'thisWeek', 'nextWeek', 'lastMonth', 'thisMonth', 'nextMonth'] as const
export const iconNames = ['3Arrows', '3ArrowsGray', '3Flags', '3TrafficLights1', '3TrafficLights2', '3Signs', '3Symbols', '3Symbols2', '3Stars', '3Triangles', '4Arrows', '4ArrowsGray', '4RedToBlack', '4Rating', '4TrafficLights', '5Arrows', '5ArrowsGray', '5Rating', '5Quarters', '5Boxes'] as const
export const periodFormulas: Readonly<Record<(typeof datePeriods)[number], string>> = {
  today: 'FLOOR(@,1)=TODAY()', yesterday: 'FLOOR(@,1)=TODAY()-1', tomorrow: 'FLOOR(@,1)=TODAY()+1',
  last7Days: 'AND(TODAY()-FLOOR(@,1)<=6,FLOOR(@,1)<=TODAY())',
  lastWeek: 'AND(TODAY()-ROUNDDOWN(@,0)>=(WEEKDAY(TODAY())),TODAY()-ROUNDDOWN(@,0)<(WEEKDAY(TODAY())+7))',
  thisWeek: 'AND(TODAY()-ROUNDDOWN(@,0)<=WEEKDAY(TODAY())-1,ROUNDDOWN(@,0)-TODAY()<=7-WEEKDAY(TODAY()))',
  nextWeek: 'AND(ROUNDDOWN(@,0)-TODAY()>(7-WEEKDAY(TODAY())),ROUNDDOWN(@,0)-TODAY()<=(14-WEEKDAY(TODAY())))',
  lastMonth: 'AND(MONTH(@)=MONTH(EDATE(TODAY(),0-1)),YEAR(@)=YEAR(EDATE(TODAY(),0-1)))',
  thisMonth: 'AND(MONTH(@)=MONTH(TODAY()),YEAR(@)=YEAR(TODAY()))',
  nextMonth: 'AND(MONTH(@)=MONTH(EDATE(TODAY(),0+1)),YEAR(@)=YEAR(EDATE(TODAY(),0+1)))',
}
export const stateFormulas = { blanks: 'LEN(TRIM(@))=0', notBlanks: 'LEN(TRIM(@))>0', errors: 'ISERROR(@)', noErrors: 'NOT(ISERROR(@))' } as const
export const stateKinds = { blanks: 'containsBlanks', notBlanks: 'notContainsBlanks', errors: 'containsErrors', noErrors: 'notContainsErrors', duplicates: 'duplicateValues', unique: 'uniqueValues' } as const
export const textKinds = { contains: 'containsText', notContains: 'notContainsText', beginsWith: 'beginsWith', endsWith: 'endsWith' } as const
export const textFormulas = { contains: 'NOT(ISERROR(SEARCH(#,@)))', notContains: 'ISERROR(SEARCH(#,@))', beginsWith: 'LEFT(@,LEN(#))=#', endsWith: 'RIGHT(@,LEN(#))=#' } as const
