export const publishedCases: Readonly<Record<string, readonly (readonly [formula: string, result: string | number | boolean])[]>> = {
  TEXTBEFORE: [
    ['TEXTBEFORE("Little Red Riding Hood\'s red hood","Red")', 'Little '], ['TEXTBEFORE("Little red Riding Hood\'s red hood","Red")', '#N/A'],
    ['TEXTBEFORE("Little red Riding Hood\'s red hood","red",2)', "Little red Riding Hood's "], ['TEXTBEFORE("Little red Riding Hood\'s red hood","red",-2)', 'Little '],
    ['TEXTBEFORE("Little red Riding Hood\'s red hood","red",3)', '#N/A'], ['TEXTBEFORE("Little red Riding Hood\'s red hood","RED",1,1)', 'Little '], ['TEXTBEFORE("Marcus Aurelius"," ")', 'Marcus'],
    ['TEXTBEFORE("Socrates"," ",,,0)', '#N/A'], ['TEXTBEFORE("Socrates"," ",,,1)', 'Socrates'], ['TEXTBEFORE("Socrates"," ",,,,"none")', 'none'], ['TEXTBEFORE("a b",{"x"," "})', 'a'],
    ['TEXTBEFORE("a b"," ",0)', '#VALUE!'],
  ],
  TEXTAFTER: [
    ['TEXTAFTER("Little Red Riding Hood\'s red hood","Red")', " Riding Hood's red hood"], ['TEXTAFTER("Little red Riding Hood\'s red hood","Red")', '#N/A'],
    ['TEXTAFTER("Little red Riding Hood\'s red hood","red",2)', ' hood'], ['TEXTAFTER("Little red Riding Hood\'s red hood","red",-2)', " Riding Hood's red hood"],
    ['TEXTAFTER("Little red Riding Hood\'s red hood","red",3)', '#N/A'], ['TEXTAFTER("Little red Riding Hood\'s red hood","RED",1,1)', " Riding Hood's red hood"],
    ['TEXTAFTER("Marcus Aurelius"," ")', 'Aurelius'], ['TEXTAFTER("Socrates"," ",,,0)', '#N/A'], ['TEXTAFTER("Socrates"," ",,,1)', ''], ['TEXTAFTER("Socrates"," ",,,,"none")', 'none'],
    ['TEXTAFTER("a-b c",{"-"," "},2)', 'c'], ['TEXTAFTER("a b"," ",0)', '#VALUE!'],
  ],
  TEXTSPLIT: [
    ['TEXTJOIN("|",FALSE,TEXTSPLIT("Dakota Lennon Sanchez"," "))', 'Dakota|Lennon|Sanchez'],
    ['TEXTJOIN("|",FALSE,TEXTSPLIT("Do. Or do not. There is no try. -Anonymous","."))', 'Do| Or do not| There is no try| -Anonymous'],
    ['TEXTJOIN("|",FALSE,TEXTSPLIT("Do. Or do not. There is no try. -Anonymous",{".","-"}))', 'Do| Or do not| There is no try| |Anonymous'],
    ['TEXTJOIN("|",FALSE,TEXTSPLIT("Do. Or do not. There is no try. -Anonymous",,"."))', 'Do| Or do not| There is no try| -Anonymous'],
    ['ROWS(TEXTSPLIT("Do. Or do not. There is no try. -Anonymous",,"."))', 4], ['COLUMNS(TEXTSPLIT("Do. Or do not. There is no try. -Anonymous","."))', 4], ['SUM(--TEXTSPLIT("1,2,3;4,5,6",",",";"))', 21],
    ['ROWS(TEXTSPLIT("1,2,3;4,5,6",",",";"))', 2], ['INDEX(TEXTSPLIT("1=a;2",  "=",";"),2,2)', '#N/A'], ['INDEX(TEXTSPLIT("1=a;2","=",";",,,"-"),2,2)', '-'],
    ['TEXTJOIN("|",FALSE,TEXTSPLIT("a,,b",",",,TRUE))', 'a|b'], ['TEXTJOIN("|",FALSE,TEXTSPLIT("a,,b",","))', 'a||b'], ['TEXTJOIN("|",FALSE,TEXTSPLIT("axbXc","x",,,1))', 'a|b|c'],
  ],
  VSTACK: [
    ['TEXTJOIN("|",FALSE,VSTACK({"A","B","C";"D","E","F"},{"AA","BB","CC";"DD","EE","FF"}))', 'A|B|C|D|E|F|AA|BB|CC|DD|EE|FF'], ['ROWS(VSTACK({1,2;3,4},{5,6}))', 3], ['COLUMNS(VSTACK({1,2;3,4},{5,6}))', 2],
    ['INDEX(VSTACK({1,2},{3}),2,2)', '#N/A'], ['INDEX(VSTACK({1,2},{3}),2,1)', 3], ['SUM(VSTACK(V1:V3,S1:S3))', 13], ['ROWS(VSTACK(1,2,3))', 3], ['INDEX(VSTACK(T4,1),1)', 0],
    ['INDEX(VSTACK(1/0,1),1)', '#DIV/0!'], ['INDEX(VSTACK(1/0,1),2)', 1], ['ROWS(VSTACK(S1:S3,S20:U22))', 6], ['COLUMNS(VSTACK(S1:S3,S20:U22))', 3],
  ],
  HSTACK: [
    ['TEXTJOIN("|",FALSE,HSTACK({"A","B","C";"D","E","F"},{"AA","BB","CC";"DD","EE","FF"}))', 'A|B|C|AA|BB|CC|D|E|F|DD|EE|FF'], ['COLUMNS(HSTACK({1;2},{3}))', 2], ['ROWS(HSTACK({1;2},{3}))', 2],
    ['INDEX(HSTACK({1;2},{3}),2,2)', '#N/A'], ['INDEX(HSTACK({1;2},{3}),1,2)', 3], ['SUM(HSTACK(V1:V3,S1:S3))', 13], ['COLUMNS(HSTACK(1,2,3))', 3], ['INDEX(HSTACK(T4,1),1)', 0],
    ['INDEX(HSTACK(1/0,1),1)', '#DIV/0!'], ['INDEX(HSTACK(1/0,1),2)', 1], ['COLUMNS(HSTACK(S1:S3,S20:U22))', 4], ['ROWS(HSTACK(S1:S4,S20:U22))', 4],
  ],
  TAKE: [
    ['TEXTJOIN("|",FALSE,TAKE({1,2,3;4,5,6;7,8,9},2))', '1|2|3|4|5|6'], ['TEXTJOIN("|",FALSE,TAKE({1,2,3;4,5,6;7,8,9},,2))', '1|2|4|5|7|8'],
    ['TEXTJOIN("|",FALSE,TAKE({1,2,3;4,5,6;7,8,9},-2))', '4|5|6|7|8|9'], ['TEXTJOIN("|",FALSE,TAKE({1,2,3;4,5,6;7,8,9},2,2))', '1|2|4|5'], ['TEXTJOIN("|",FALSE,TAKE({1,2,3;4,5,6;7,8,9},-1,-1))', '9'],
    ['TEXTJOIN("|",FALSE,TAKE({1,2,3;4,5,6;7,8,9},99))', '1|2|3|4|5|6|7|8|9'], ['TAKE({1,2,3;4,5,6;7,8,9},0)', '#CALC!'], ['TAKE({1,2,3;4,5,6;7,8,9},1,0)', '#CALC!'],
    ['SUM(TAKE({1,2,3;4,5,6;7,8,9},,-1))', 18], ['SUM(TAKE(S1:S12,3))', 6], ['SUM(TAKE(V1:V12,-2))', 180], ['ROWS(TAKE({1,2,3;4,5,6;7,8,9},2))', 2],
  ],
  DROP: [
    ['TEXTJOIN("|",FALSE,DROP({1,2,3;4,5,6;7,8,9},2))', '7|8|9'], ['TEXTJOIN("|",FALSE,DROP({1,2,3;4,5,6;7,8,9},,2))', '3|6|9'], ['TEXTJOIN("|",FALSE,DROP({1,2,3;4,5,6;7,8,9},-2))', '1|2|3'],
    ['TEXTJOIN("|",FALSE,DROP({1,2,3;4,5,6;7,8,9},2,2))', '9'], ['TEXTJOIN("|",FALSE,DROP({1,2,3;4,5,6;7,8,9},0))', '1|2|3|4|5|6|7|8|9'], ['DROP({1,2,3;4,5,6;7,8,9},3)', '#CALC!'],
    ['DROP({1,2,3;4,5,6;7,8,9},-99)', '#CALC!'], ['DROP({1,2,3;4,5,6;7,8,9},,3)', '#CALC!'], ['SUM(DROP({1,2,3;4,5,6;7,8,9},1,-1))', 24], ['SUM(DROP(V1:V12,10))', 180], ['SUM(DROP(S1:S12,-9))', 6],
    ['COLUMNS(DROP({1,2,3;4,5,6;7,8,9},,1))', 2],
  ],
  TOCOL: [
    ['TEXTJOIN("|",FALSE,TOCOL({"Ben","Peter","Mary","Sam";"John","Hillary","Jenny","James";"Agnes","Harry","Felicity","Joe"}))', 'Ben|Peter|Mary|Sam|John|Hillary|Jenny|James|Agnes|Harry|Felicity|Joe'],
    ['TEXTJOIN("|",FALSE,TOCOL({"Ben","Peter","Mary","Sam";"John","Hillary","Jenny","James";"Agnes","Harry","Felicity","Joe"},,TRUE))', 'Ben|John|Agnes|Peter|Hillary|Harry|Mary|Jenny|Felicity|Sam|James|Joe'],
    ['ROWS(TOCOL({"Ben","Peter","Mary","Sam";"John","Hillary","Jenny","James";"Agnes","Harry","Felicity","Joe"}))', 12],
    ['COLUMNS(TOCOL({"Ben","Peter","Mary","Sam";"John","Hillary","Jenny","James";"Agnes","Harry","Felicity","Joe"}))', 1], ['ROWS(TOCOL(X1:Y8))', 16], ['ROWS(TOCOL(X1:Y8,1))', 13],
    ['ROWS(TOCOL(T1:T12,2))', 10], ['ROWS(TOCOL(T1:T12,3))', 9], ['INDEX(TOCOL(T1:T12),4)', 0], ['INDEX(TOCOL(T1:T12),6)', '#N/A'], ['INDEX(TOCOL(X1:Y8,1),11)', 'd'], ['TOCOL(S50:S52,1)', '#CALC!'],
  ],
  TOROW: [
    ['TEXTJOIN("|",FALSE,TOROW({"Ben","Peter","Mary","Sam";"John","Hillary","Jenny","James";"Agnes","Harry","Felicity","Joe"}))', 'Ben|Peter|Mary|Sam|John|Hillary|Jenny|James|Agnes|Harry|Felicity|Joe'],
    ['TEXTJOIN("|",FALSE,TOROW({"Ben","Peter","Mary","Sam";"John","Hillary","Jenny","James";"Agnes","Harry","Felicity","Joe"},,TRUE))', 'Ben|John|Agnes|Peter|Hillary|Harry|Mary|Jenny|Felicity|Sam|James|Joe'],
    ['ROWS(TOROW({"Ben","Peter","Mary","Sam";"John","Hillary","Jenny","James";"Agnes","Harry","Felicity","Joe"}))', 1],
    ['COLUMNS(TOROW({"Ben","Peter","Mary","Sam";"John","Hillary","Jenny","James";"Agnes","Harry","Felicity","Joe"}))', 12], ['COLUMNS(TOROW(X1:Y8))', 16], ['COLUMNS(TOROW(X1:Y8,1))', 13],
    ['COLUMNS(TOROW(T1:T12,2))', 10], ['COLUMNS(TOROW(T1:T12,3))', 9], ['INDEX(TOROW(T1:T12),4)', 0], ['INDEX(TOROW(T1:T12),6)', '#N/A'], ['INDEX(TOROW(X1:Y8,1),11)', 'd'], ['TOROW(S50:S52,1)', '#CALC!'],
  ],
  AGGREGATE: [
    ['AGGREGATE(15,6,S1:S12)', '#VALUE!'], ['AGGREGATE(14,6,1/(S1:S12>3),1)', 1], ['AGGREGATE(9,6,T1:T12)', 11.7], ['AGGREGATE(9,4,T1:T12)', '#N/A'], ['AGGREGATE(9,4,{1,2})', '#VALUE!'],
  ],
  SUBTOTAL: [
    ['SUBTOTAL(9,V1:V4)', 11], ['SUBTOTAL(1,V1:V4)', 2.75], ['SUBTOTAL(9,T1:T3)', 10], ['SUBTOTAL(12,V1:V4)', '#VALUE!'], ['SUBTOTAL(0,V1:V4)', '#VALUE!'],
  ],
  DOLLAR: [
    ['DOLLAR(1234.567,2)', '$1,234.57'], ['DOLLAR(1234.567,-2)', '$1,200'], ['DOLLAR(-1234.567,-2)', '($1,200)'], ['DOLLAR(-0.123,4)', '($0.1230)'], ['DOLLAR(99.888)', '$99.89'],
  ],
  FIXED: [
    ['FIXED(1234.567,1)', '1,234.6'], ['FIXED(1234.567,-1)', '1,230'], ['FIXED(-1234.567,-1,TRUE)', '-1230'], ['FIXED(44.332)', '44.33'],
  ],
  TEXT: [
    ['TEXT(1234.567,"$#,##0.00")', '$1,234.57'], ['TEXT(0.285,"0.0%")', '28.5%'], ['TEXT(4.34,"# ?/?")', '4 1/3'], ['TRIM(TEXT(0.34,"# ?/?"))', '1/3'], ['TEXT(12200000,"0.00E+00")', '1.22E+07'],
    ['TEXT(1234567898,"[<=9999999]###-####;(###) ###-####")', '(123) 456-7898'], ['TEXT(123,"##0°00\'00\'\'")', "0°01'23''"], ['TEXT(0.1,"# ?/?")', '0    '], ['TEXT(-1.03,"# ??/??")', '-1  1/33'],
    ['TEXT(1,"yyyy-mm-dd")', '1900-01-01'], ['TEXT(60,"d mmm yyyy")', '29 Feb 1900'], ['TEXT(0,"d mmm yyyy")', '0 Jan 1900'], ['TEXT(-1,"yyyy")', '#VALUE!'], ['TEXT(2958466,"yyyy")', '#VALUE!'],
    ['TEXT(TRUE,"0.00")', 'TRUE'], ['TEXT(1/3,"General")', '0.333333333'],
  ],
  NUMBERVALUE: [
    ['NUMBERVALUE("2.500,27",",",".")', 2500.27], ['NUMBERVALUE("3.5%")', 0.035], ['NUMBERVALUE("")', 0], ['NUMBERVALUE("9%%")', 0.0009], ['NUMBERVALUE("1,2,3")', 123],
  ],
  CODE: [
    ['CODE("A")', 65], ['CODE("!")', 33], ['CODE("")', '#VALUE!'], ['CODE("€")', 128],
  ],
  CHAR: [
    ['CHAR(65)', 'A'], ['CHAR(128)', '€'], ['CHAR(169)', '©'], ['CHAR(0)', '#VALUE!'], ['CHAR(256)', '#VALUE!'],
  ],
  SUBSTITUTE: [
    ['SUBSTITUTE("Sales Data","Sales","Cost")', 'Cost Data'], ['SUBSTITUTE("Quarter 1, 2008","1","2",1)', 'Quarter 2, 2008'], ['SUBSTITUTE("Quarter 1, 2011","1","2",3)', 'Quarter 1, 2012'],
  ],
  REPLACE: [
    ['REPLACE("abcdefghijk",6,5,"*")', 'abcde*k'], ['REPLACE("2009",3,2,"10")', '2010'], ['REPLACE("123456",1,3,"@")', '@456'],
  ],
  FIND: [
    ['FIND("M","Miriam McGovern")', 1], ['FIND("m","Miriam McGovern")', 6], ['FIND("M","Miriam McGovern",3)', 8], ['FIND("","abc")', 1],
  ],
  SEARCH: [
    ['SEARCH("e","Statements",6)', 7], ['SEARCH("margin","Profit Margin")', 8], ['SEARCH("","abc")', 1],
  ],
  PROPER: [
    ['PROPER("this is a TITLE")', 'This Is A Title'], ['PROPER("2-way street")', '2-Way Street'], ['PROPER("76BudGet")', '76Budget'],
  ],
  CLEAN: [
    ['CLEAN(CHAR(9)&"Monthly report"&CHAR(10))', 'Monthly report'],
  ],
  REPT: [
    ['REPT("*-",3)', '*-*-*-'], ['REPT("ab",20000)', '#VALUE!'],
  ],
  CONCAT: [
    ['CONCAT("a",TRUE,1)', 'aTRUE1'], ['CONCAT(REPT("a",32767),"b")', '#VALUE!'],
  ],
  MOD: [
    ['MOD(3,2)', 1], ['MOD(-3,2)', 1], ['MOD(3,-2)', -1], ['MOD(-3,-2)', -1], ['MOD(1,0)', '#DIV/0!'],
  ],
  QUOTIENT: [
    ['QUOTIENT(5,2)', 2], ['QUOTIENT(4.5,3.1)', 1], ['QUOTIENT(-10,3)', -3], ['QUOTIENT(1,0)', '#DIV/0!'], ['QUOTIENT(TRUE,1)', '#VALUE!'],
  ],
  ROUNDUP: [
    ['ROUNDUP(3.2,0)', 4], ['ROUNDUP(76.9,0)', 77], ['ROUNDUP(3.14159,3)', 3.142], ['ROUNDUP(-3.14159,1)', -3.2], ['ROUNDUP(31415.92654,-2)', 31500],
  ],
  INT: [
    ['INT(8.9)', 8], ['INT(-8.9)', -9],
  ],
  CEILING: [
    ['CEILING(2.5,1)', 3], ['CEILING(-2.5,-2)', -4], ['CEILING(-2.5,2)', -2], ['CEILING(1.5,0.1)', 1.5], ['CEILING(0.234,0.01)', 0.24],
  ],
  'CEILING.MATH': [
    ['CEILING.MATH(24.3,5)', 25], ['CEILING.MATH(6.7)', 7], ['CEILING.MATH(-8.1,2)', -8], ['CEILING.MATH(-5.5,2,-1)', -6],
  ],
  FLOOR: [
    ['FLOOR(3.7,2)', 2], ['FLOOR(-2.5,-2)', -2], ['FLOOR(2.5,-2)', '#NUM!'], ['FLOOR(1.58,0.1)', 1.5], ['FLOOR(0.234,0.01)', 0.23], ['FLOOR(1,0)', '#DIV/0!'],
  ],
  'FLOOR.MATH': [
    ['FLOOR.MATH(24.3,5)', 20], ['FLOOR.MATH(6.7)', 6], ['FLOOR.MATH(-8.1,2)', -10], ['FLOOR.MATH(-5.5,2,-1)', -4],
  ],
  LOG: [
    ['LOG(10)', 1], ['LOG(8,2)', 3], ['ROUND(LOG(86,2.7182818),7)', 4.4543473], ['LOG(7,1)', '#DIV/0!'],
  ],
  POWER: [
    ['POWER(5,2)', 25], ['ROUND(POWER(98.6,3.2),3)', 2401077.222], ['ROUND(POWER(4,5/4),9)', 5.656854249], ['POWER(0,0)', '#NUM!'], ['POWER(0,-1)', '#DIV/0!'], ['POWER(0.1,1000)', 0],
  ],
  RAND: [
    ['RAND()<1', true], ['RAND()>=0', true], ['RAND(1)', '#VALUE!'],
  ],
  ROWS: [
    ['ROWS(C1:E4)', 4], ['ROWS({1,2,3;4,5,6})', 2], ['ROWS(A1:B3*2)', 3], ['ROWS(7)', 1], ['ROWS(A:A)', 1048576],
  ],
  COLUMNS: [
    ['COLUMNS(C1:E4)', 3], ['COLUMNS({1,2,3;4,5,6})', 3], ['COLUMNS(A1:B3*2)', 2], ['COLUMNS(7)', 1], ['COLUMNS(3:3)', 16384],
  ],
  RANDBETWEEN: [
    ['RANDBETWEEN(4,4)', 4], ['RANDBETWEEN("2",2)', 2], ['RANDBETWEEN(0,-1)', '#NUM!'],
    ['RANDBETWEEN(-7.9,-7)', -7], ['RANDBETWEEN(5,1)', '#NUM!'],
  ],
  LOOKUP: [
    ['LOOKUP(4.19,{4.14;4.19;5.17;5.77;6.39},{"red";"orange";"yellow";"green";"blue"})', 'orange'], ['LOOKUP(5.75,{4.14;4.19;5.17;5.77;6.39},{"red";"orange";"yellow";"green";"blue"})', 'yellow'],
    ['LOOKUP(7.66,{4.14;4.19;5.17;5.77;6.39},{"red";"orange";"yellow";"green";"blue"})', 'blue'], ['LOOKUP(0,{4.14;4.19;5.17;5.77;6.39},{"red";"orange";"yellow";"green";"blue"})', '#N/A'],
    ['LOOKUP(534,{0;1;2;534;9999999999;-9999999999;-534;-2;-1},{1;2;3;4;5;6;7;8;9})', 4],
  ],
  HLOOKUP: [
    ['HLOOKUP("Axles",{"Axles","Bearings","Bolts";4,4,9;5,7,10;6,8,11},2,TRUE)', 4], ['HLOOKUP("Bearings",{"Axles","Bearings","Bolts";4,4,9;5,7,10;6,8,11},3,FALSE)', 7],
    ['HLOOKUP("B",{"Axles","Bearings","Bolts";4,4,9;5,7,10;6,8,11},3,TRUE)', 5], ['HLOOKUP("Bolts",{"Axles","Bearings","Bolts";4,4,9;5,7,10;6,8,11},4)', 11],
    ['HLOOKUP(3,{1,2,3;"a","b","c";"d","e","f"},2,TRUE)', 'c'], ['HLOOKUP("Axles",{"Axles","Bearings","Bolts";4,4,9;5,7,10;6,8,11},5,FALSE)', '#REF!'],
  ],
  ADDRESS: [
    ['ADDRESS(2,3)', '$C$2'], ['ADDRESS(2,3,2)', 'C$2'], ['ADDRESS(2,3,2,FALSE)', 'R2C[3]'], ['ADDRESS(2,3,1,FALSE,"[Book1]Sheet1")', "'[Book1]Sheet1'!R2C3"],
    ['ADDRESS(2,3,1,FALSE,"EXCEL SHEET")', "'EXCEL SHEET'!R2C3"],
  ],
  INDIRECT: [
    ['SUM(INDIRECT("C22",FALSE))', 336.5], ['COLUMNS(INDIRECT("R3",FALSE))', 16384], ['INDIRECT("R[-399]C[-7]",FALSE)', 1], ['INDIRECT("nothing here")', '#REF!'], ['INDIRECT("A0")', '#REF!'],
  ],
  FILTER: [
    ['FILTER(X1:X12,X1:X12>20)', '#CALC!'], ['FILTER(X1:X12,X1:X12>20,"none")', 'none'], ['FILTER(X1:X12,S1:S3)', '#VALUE!'], ['ROWS(FILTER(V1:V12,S1:S12))', 11], ['FILTER(X:X,Y:Y="e")', 9],
    ['ROWS(FILTER(X:X,Y:Y="a"))', 3],
  ],
  SORT: [
    ['INDEX(SORT(X1:X12),12)', 0], ['INDEX(SORT(X1:X12),1)', 1], ['TEXTJOIN("|",FALSE,SORT({3,"b",TRUE,1,"A",FALSE},1,1,TRUE))', '1|3|A|b|FALSE|TRUE'],
    ['TEXTJOIN("|",FALSE,SORT({3,"b",TRUE,1,"A",FALSE},1,-1,TRUE))', 'TRUE|FALSE|b|A|3|1'],
  ],
  UNIQUE: [
    ['TEXTJOIN("|",FALSE,UNIQUE({"a","A","b","a"},TRUE))', 'a|b'], ['TEXTJOIN("|",FALSE,UNIQUE({"a","A","b"},TRUE,TRUE))', 'b'], ['UNIQUE({1;1},,TRUE)', '#CALC!'],
  ],
  SEQUENCE: [
    ['TEXTJOIN("|",FALSE,SEQUENCE(4,5))', '1|2|3|4|5|6|7|8|9|10|11|12|13|14|15|16|17|18|19|20'], ['SEQUENCE(0)', '#CALC!'], ['SEQUENCE(-1)', '#VALUE!'], ['TEXTJOIN("|",FALSE,SEQUENCE(1,3,10,-5))', '10|5|0'],
  ],
  XLOOKUP: [
    ['XLOOKUP("4",V1:V12,W1:W12)', '#N/A'], ['XLOOKUP(99,V1:V12,W1:W12)', '#N/A'], ['XLOOKUP(4,V1:V12,W1:W12,1/0)', 'cat'], ['SUM(XLOOKUP(2,V1:V12,S1:S12):XLOOKUP(7,V1:V12,S1:S12))', 18],
  ],
  SWITCH: [
    ['SWITCH(2,1,"Sunday",2,"Monday",3,"Tuesday","No match")', 'Monday'], ['SWITCH(99,1,"Sunday",2,"Monday",3,"Tuesday")', '#N/A'], ['SWITCH(99,1,"Sunday",2,"Monday",3,"Tuesday","No match")', 'No match'],
  ],
  IFS: [
    ['IFS(93>89,"A",93>79,"B",TRUE,"F")', 'A'], ['IFS(58>89,"A",58>79,"B",TRUE,"F")', 'F'], ['IFS(FALSE,1)', '#N/A'],
  ],
  AND: [
    ['AND(S50)', '#VALUE!'], ['AND("true",1)', true],
  ],
  OR: [
    ['OR("true",0)', true],
  ],
  XOR: [
    ['XOR(3>0,2<9)', false], ['XOR(3>12,4>6)', false], ['XOR(3>12,4<6)', true],
  ],
  ISEVEN: [
    ['ISEVEN(-1)', false], ['ISEVEN(2.5)', true], ['ISEVEN(5)', false], ['ISEVEN(S50)', true], ['ISEVEN(TRUE)', '#VALUE!'],
  ],
  ISODD: [
    ['ISODD(-1)', true], ['ISODD(2.5)', false], ['ISODD(5)', true], ['ISODD(TRUE)', '#VALUE!'],
  ],
  TYPE: [
    ['TYPE("Smith")', 2], ['TYPE(TRUE)', 4], ['TYPE("a"+1)', 16], ['TYPE({1,2;3,4})', 64],
  ],
  'ERROR.TYPE': [
    ['ERROR.TYPE(#NULL!)', 1], ['ERROR.TYPE(1/0)', 2], ['ERROR.TYPE(NA())', 7], ['ERROR.TYPE(1)', '#N/A'],
  ],
  ISTEXT: [
    ['ISTEXT(T8)', true], ['ISTEXT(T4)', false],
  ],
}
