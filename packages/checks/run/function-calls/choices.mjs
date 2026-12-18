const list = (text) => text.split(' ')
/** What can stand in an input. The cells are in calculator/function-cells.data.ts. */
export const choices = {
  number: list('0 1 -1 2.5 -2.5 0.1 3 7 -7 10 1000 1E+10 1.005 -0.5 "3" TRUE 1/3 1E-9 45.678 -1234.5678 S7 S8 S9 S11 T4 T5 99999 12 0.05 8.7*100 1.15*100'),
  awkward: list('"x" T2 T6 T10 T8 "" 1E+307 -1E+307 T3 T9'),
  digits: list('0 1 2 3 -1 -2 5 2.9 -0.5 T4 -4'), step: list('1 2 0.1 0.25 -1 -2 5 10 0 3 0.05 -0.1 1000 7'), count: list('0 1 2 3 5 -1 2.7 100 T4 4'), place: list('1 2 3 4 0 -1 1.9 12 13 5'),
  truth: list('TRUE FALSE 1 0 O1 O2 "true" T4 1>2 2>1'),
  text: ['"apple pie"', '"Hello World"', '"a,b;c,,d"', 'U1', 'U2', 'U6', 'U9', 'U10', '""', 'T4', '1234.5', 'TRUE', '"mississippi"', '"  two   spaces "', '"it\'s a 2-way street"', 'S7', '"ABC abc"'],
  letters: ['"p"', '"a"', '"l"', '","', '"ss"', '"A"', '" "', '"z"', '""', '"-"', '"issi"', 'U11'], like: ['"p*e"', '"?b"', '"a"', '"~*"', '"*"', '"w?r"', '"S"', '"i*i"', '"-y"', '"2"'],
  numbers: ['S1:S12', 'V1:V12', 'R2:R13', 'S20:U22', '{1,2,3}', '{4;5;6}', 'S1', '5', '-2', 'S1:S5', 'X1:X12', 'V3:V9'], mixed: ['T1:T5', 'T2:T4', 'T1:T12', '"4"', '"x"', 'TRUE', 'T2', 'T4', 'Y1:Y3', '{1,"2",TRUE}', 'S50:S53'],
  truths: ['TRUE', 'FALSE', '1', '0', 'O1:O12', 'O1:O1', 'O2', 'S1:S12', 'S12', '2>1', 'T3', 'T1', 'O5:O6', 'T2', 'T4', '"x"', '"true"', 'T1:T5', 'T6'],
  value: ['1', '"a"', 'TRUE', '""', 'T1', 'T2', 'T3', 'T4', 'T5', 'T6', 'T8', 'T10', '1/0', 'NA()', '#REF!', '#NUM!', '-3.5', '"5"', 'U1', 'S1', '#NULL!', '#VALUE!', '#NAME?'],
  format: ['"0"', '"0.00"', '"#,##0"', '"#,##0.00"', '"0%"', '"0.0%"', '"0.00E+00"', '"$#,##0.00"', '"#,##0;(#,##0)"', '"#,##0.0,"', '"#,##0.0,,"', '"000000"', '"0.0x"', '"#.##"', '"0.0#"', '"# ?/?"', '"# ??/??"', '"""n""0"', '"#,##0.00;[Red]-#,##0.00;""-"""', '"0;-0;;@"', '"\\a0"', '"00-00"', '"[>100]""big"";""small"""', '"0.00;(0.00);""zero"""', '"0.00_)"', '"#,##0_);(#,##0)"', '"@"', '"General"', '"0.???"'],
  dateFormat: ['"yyyy-mm-dd"', '"d/m/yy"', '"mmm yyyy"', '"mmmm d, yyyy"', '"dddd"', '"ddd dd mmm"', '"h:mm"', '"hh:mm:ss"', '"h:mm AM/PM"', '"[h]:mm"', '"[mm]:ss"', '"yyyy-mm-dd hh:mm"', '"m/d/yyyy"', '"mm"', '"mmmmm"', '"ss.00"', '"yy"', '"d"', '"mmm-yy"'],
  date: list('45292 45351.5 1 59 61 36526 45657.999 0.25 0.75 43831.123456 2958465 44197 45000.5 32'),
  wanted: ['1', '4', '5', '33', '100', '0', '101', '4.5', '"4"', '-1', 'V6', '12', 'T4', 'T6'], wantedWord: ['"cat"', '"CAT"', '"c"', '"zebra"', '"aa"', '"lark"', '"fox"', '"f*"', 'W5', '"k"'], sign: list('0 1 -1'),
  block: ['S20:U22', 'S1:U4', 'X1:Y6', 'Y1:Y12', 'X1:X12', '{1,2,3;4,5,6}', 'S24:X24', 'X1:Y12'], square: ['S20:U22', '{2,0;0,4}', '{1,2;3,4}', '{3}', '{1,1;1,1}', 'S20:T22', '{2,1,0;1,3,1;0,1,4}', '{0,1;1,0}', 'S1:T2'],
  row: list('1 2 5 100 1048576 0 1048577 -1 3.7'), column: list('1 3 26 27 702 703 16384 0 16385 2.2'), sheet: ['"S"', '"Net income"', '"a\'b"', '"Q1"', '""', '"2024"'],
  total: list('1 2 3 4 5 6 7 8 9 10 11 101 102 103 104 109 111 0 12'), totalled: ['S1:S12', 'V1:V12', 'X1:Y12', 'S50:S52', 'T1:T3', 'Y1:Y12', 'T1:T12', 'R2:R5'], summary: list('1 2 3 4 5 6 7 8 9 10 11 12 13'), option: list('4 5 6 7'), ranked: list('14 15 16 17 18 19'), rankedPlace: list('1 2 3 0.5 0.25 0.9 0 4 13'),
  address: ['"S1"', '"T5"', '"$A$1"', '"S!$U$3"', '"Q!A1"', '"nonsense"', '"S!A"', '"\'S\'!V2"', '"S7"', '""', '"V" & 3', '"s!s2"'],
  range: ['S1:S12', 'S1:X12', 'T2', 'A:A', '3:3', 'S20:U22', '{1,2;3,4;5,6}', '7'],
  money: list('1234.567 -1234.567 0 -0.004 0.005 1E+12 999.995 -0.5 S11 12345678.125 44.4449'),
  typed: ['"12"', '" 12.5 "', '"1,234.50"', '"$5"', '"-$5.25"', '"(7)"', '"12%"', '"1e3"', '"1/2/2024"', '"2024-03-01"', '"12:30"', '"3 Jan 2024"', '"x"', '""', '"1.2.3"', '"6:45 PM"', '"-"', '"1 2"', '5', 'T4', '"1,23"', '"+3"', '".5"', '"5."', '"1 1/2"', '"0 3/4"', '"$1,000"', '"1E-2"', 'TRUE', 'T3', '"TRUE"'],
}
/** Random calls of one function. An input that ends in ? may be left away, with all that follow. A leading = is one fixed input. */
export function callsWith({ pick, whole, times }, name, inputs, count = 90) {
  const one = (input) => input.startsWith('=') ? input.slice(1) : pick(input.startsWith('number') && input.replace('?', '') === 'number' && whole(0, 5) === 0 ? choices.awkward : choices[input.replace('?', '')])
  return times(count, () => {
    const texts = []
    for (const input of inputs) { if (input.endsWith('?') && whole(0, 2) === 0) break; texts.push(one(input)) }
    return `${name}(${texts.join(',')})`
  })
}
export const cornersOf = (formula, rows, columns) => Array.from({ length: rows * columns }, (_, i) => `INDEX(${formula},${Math.floor(i / columns) + 1},${i % columns + 1})`)
