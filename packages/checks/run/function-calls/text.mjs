import { callsWith, choices } from './choices.mjs'
export const calls = (random) => {
  const { number, pick, times } = random, made = (name, ...inputs) => callsWith(random, name, inputs), each = (name) => [...choices.text, 'T6', 'T3', '"\u00c4pfel \u00fcber"', '"o\'neill-SMITH"'].map((text) => `${name}(${text})`)
  return {
    TEXT: [...choices.date.flatMap((d) => choices.dateFormat.map((f) => `TEXT(${d},${f})`)), ...choices.number.flatMap((n) => choices.format.map((f) => `TEXT(${n},${f})`)), ...times(200, () => `TEXT(${number(-100_000, 100_000)},${pick(choices.format)})`), ...['"abc"', '"12"', 'T4', 'T3', 'T6', 'T8', '"2024-01-05"'].flatMap((v) => ['"0"', '"0.0"', '"@"', '"0;0;0;@!"', '"yyyy"', '""'].map((f) => `TEXT(${v},${f})`)), 'TEXT(-1,"yyyy")', 'TEXT(2958466,"yyyy")', 'TEXT(5,1)'],
    VALUE: choices.typed.map((v) => `VALUE(${v})`), CONCAT: [...made('CONCAT', 'text', 'mixed?', 'numbers?'), 'CONCAT(U1:V3)', 'CONCAT(REPT("a",32767),"b")'], TEXTJOIN: [...made('TEXTJOIN', 'letters', 'truth', 'text', 'mixed?', 'numbers?'), 'TEXTJOIN(",",TRUE,X1:Y8)', 'TEXTJOIN(",",FALSE,X1:Y8)', 'TEXTJOIN({",",";"},TRUE,V1:V6)', 'TEXTJOIN("",TRUE,S:S)', 'TEXTJOIN(",",FALSE,S50:S53)'],
    LEN: [...each('LEN'), 'LEN(1/3)', 'SUM(LEN(U1:U12))'], MID: made('MID', 'text', 'place', 'count'), FIND: [...made('FIND', 'letters', 'text', 'place?'), 'FIND("","abc",4)', 'FIND("","abc",5)'], SEARCH: [...made('SEARCH', 'like', 'text', 'place?'), ...made('SEARCH', 'letters', 'text', 'place?')],
    SUBSTITUTE: [...made('SUBSTITUTE', 'text', 'letters', 'letters', 'place?'), 'SUBSTITUTE("aaa","aa","b")', 'SUBSTITUTE("a-a-a","-","+",2)'], REPLACE: made('REPLACE', 'text', 'place', 'count', 'letters'), TRIM: each('TRIM'), CLEAN: [...each('CLEAN'), 'CLEAN("a"&CHAR(7)&"b"&CHAR(10))', 'LEN(CLEAN(CHAR(127)&"a"))'], UPPER: each('UPPER'), LOWER: each('LOWER'), PROPER: each('PROPER'),
    REPT: [...made('REPT', 'letters', 'count'), 'REPT("ab",20000)', 'REPT("",99999999)'], CHAR: [...times(90, (i) => `CHAR(${33 + i})`), ...times(60, (i) => `CHAR(${160 + i})`), 'CHAR(0)', 'CHAR(256)', 'CHAR(128)', 'CHAR(150)', 'CHAR(65.9)', 'CHAR("x")'], CODE: [...each('CODE'), ...times(90, (i) => `CODE(CHAR(${33 + i}))`), 'CODE(CHAR(128))', 'CODE(CHAR(150))', 'CODE("\u2713")'],
    FIXED: [...made('FIXED', 'money', 'digits?', 'truth?'), 'FIXED(1234.5,128)'], DOLLAR: made('DOLLAR', 'money', 'digits?'),
    NUMBERVALUE: ['"2.500,27",",","."', '"3,5%",","', '"1 234,5",","," "', '"9%%"', '""', '"x"', '"1,2,3"', '"-4,25",","', '"1.5.2"', '"1.5,2"', '"$5"', '"1e3"', '"(3)"', '" 1 2 "', '"5",".","."', '"12,345.67"', '"1/2/2024"', 'T6', '"-5%"', '"5",""'].map((inputs) => `NUMBERVALUE(${inputs})`),
    TEXTBEFORE: [], TEXTAFTER: [], TEXTSPLIT: [],
  }
}
