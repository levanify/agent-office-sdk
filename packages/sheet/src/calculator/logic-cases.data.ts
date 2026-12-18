export const logicCases: Readonly<Record<string, readonly (readonly [formula: string, result: string | number | boolean])[]>> = {
  'AND': [
    ['AND(2>1)', true], ['AND(FALSE)', false], ['AND(T4,1)', true], ['AND(T6,FALSE,O1:O12)', '#N/A'], ['AND(O2,"x",1)', '#VALUE!'], ['AND(0,T3,0)', false], ['AND(TRUE,0)', false],
    ['AND(O1:O12,T6,T1)', '#N/A'], ['AND(O2)', false], ['AND(FALSE,S1:S12,S1:S12)', false], ['AND(1)', true], ['AND(S12,T1:T5,O2)', false], ['AND(T6)', '#N/A'], ['AND(O1:O12,FALSE,"x")', '#VALUE!'],
    ['AND(O1:O12)', false], ['AND(O1:O12,T1)', false], ['AND(O5:O6,T6)', '#N/A'], ['AND(T6,T2,T4)', '#N/A'], ['AND(O5:O6,T3,T1)', false], ['AND(O1:O1,O5:O6,O1:O1)', false], ['AND(0,T4)', false],
    ['AND(O2,T1)', false], ['AND(1,0)', false], ['AND(TRUE,)', false],
  ],
  'OR': [
    ['OR(S1:S12)', true], ['OR(T4,T6,O2)', '#N/A'], ['OR(O1:O12,S1:S12)', true], ['OR(O1:O12)', true], ['OR(S12)', false], ['OR(O1:O12,O1:O1,T3)', true], ['OR(T4,T1,TRUE)', true], ['OR(T2)', '#VALUE!'],
    ['OR(S12,O1:O12,T6)', '#N/A'], ['OR(TRUE,O1:O12,"x")', '#VALUE!'], ['OR(FALSE)', false], ['OR(1,S12)', true], ['OR(T4,T2)', '#VALUE!'], ['OR(TRUE,T4,TRUE)', true], ['OR(T1:T5,2>1,T6)', '#N/A'],
    ['OR(T2,T6)', '#N/A'], ['OR(FALSE,T1:T5,"x")', '#VALUE!'], ['OR(0,S12,TRUE)', true], ['OR(T4)', '#VALUE!'], ['OR(O2,1,T4)', true], ['OR(2>1,T1:T5,0)', true], ['OR(T4,O2,O1:O1)', true],
    ['OR(S1:S12,S12,"x")', '#VALUE!'], ['OR(S50)', '#VALUE!'],
  ],
  'XOR': [
    ['XOR(O1:O1,0)', true], ['XOR(T4,O5:O6,FALSE)', false], ['XOR(O1:O1)', true], ['XOR("true","x",1)', '#VALUE!'], ['XOR(T6)', '#N/A'], ['XOR(T1:T5,"x")', '#VALUE!'], ['XOR(T1,O1:O12,T2)', false],
    ['XOR(T4)', '#VALUE!'], ['XOR(S12,T3)', true], ['XOR(T1,T3,O1:O12)', true], ['XOR(1)', true], ['XOR("x","x")', '#VALUE!'], ['XOR(O5:O6,O5:O6,0)', false], ['XOR(S12,S1:S12)', true],
    ['XOR(O1:O1,TRUE,T1:T5)', false], ['XOR(T4,S1:S12)', true], ['XOR(FALSE,O5:O6,"x")', '#VALUE!'], ['XOR(FALSE,"x",T2)', '#VALUE!'], ['XOR(T2,1)', true], ['XOR(TRUE,T3,0)', false],
    ['XOR(FALSE,T3,1)', false], ['XOR(TRUE,0,S12)', true], ['XOR(0)', false], ['XOR(O1:O12)', true],
  ],
  'IFS': [
    ['IFS("true",S9,1>2,"")', 0.5], ['IFS(0,T6,FALSE,S7)', '#N/A'], ['IFS(T4,-1E+307,2>1,U1)', 'apple'], ['IFS(O2,TRUE,TRUE,"it\'s a 2-way street")', 'it\'s a 2-way street'], ['IFS(T4,-7,O2,U6)', '#N/A'],
    ['IFS(2>1,7,1,1234.5)', 7], ['IFS(2>1,T4,O1,U6)', 0], ['IFS(T4,1E-9,O2,U1)', '#N/A'], ['IFS(O2,-1,2>1,S7)', 21], ['IFS(2>1,0,O2,U1)', 0], ['IFS(1>2,"x",0,1234.5)', '#N/A'],
    ['IFS(O1,TRUE,1>2,"mississippi")', true], ['IFS(O1,-7,FALSE,T4)', -7], ['IFS(O2,1/3,0,S7)', '#N/A'], ['IFS(FALSE,-2.5,FALSE,"ABC abc")', '#N/A'], ['IFS(FALSE,T5,1,U1)', 'apple'],
    ['IFS(TRUE,S9,FALSE,"apple pie")', 0.5], ['IFS(2>1,1.15*100,O2,U10)', 115], ['IFS(O2,S7,"true","  two   spaces ")', '  two   spaces '], ['IFS(1,0.1,"true",U2)', 0.1],
    ['IFS(T4,T8,O2,"Hello World")', '#N/A'], ['IFS(1,99999,"true","mississippi")', 99999], ['IFS(O1,T9,O2,"")', false], ['IFS(1/0,1,TRUE,2)', '#DIV/0!'],
  ],
  'SWITCH': [
    ['SWITCH(1,5,45.678,13,TRUE,S9)', 0.5], ['SWITCH(4,13,1000,-1,T4)', '#N/A'], ['SWITCH(12,5,T8,13,"it\'s a 2-way street",S11)', 2.675], ['SWITCH(0,0,"",12,"it\'s a 2-way street","")', ''],
    ['SWITCH(12,12,S7,1.9,U10,TRUE)', 21], ['SWITCH(2,2,1E-9,4,1234.5,1E-9)', 1e-9], ['SWITCH(2,0,2.5,-1,T4,1)', 1], ['SWITCH(2,1.9,1.005,2,1234.5,0.05)', 1234.5], ['SWITCH(2,1,1,0,"ABC abc")', '#N/A'],
    ['SWITCH(2,12,S11,0,"",1E+10)', 10000000000], ['SWITCH(-1,1,0.05,0,U10,T6)', '#N/A'], ['SWITCH(5,12,1E+10,1.9,"  two   spaces ")', '#N/A'], ['SWITCH(4,3,1,4,U6,-2.5)', 'a b  c '],
    ['SWITCH(-1,-1,T8,13,"Hello World")', ''], ['SWITCH(3,4,T6,4,TRUE,1/3)', 0.333333333333333], ['SWITCH(13,1.9,0.1,0,U1)', '#N/A'], ['SWITCH(1.9,4,1/3,0,"ABC abc",T4)', 0],
    ['SWITCH(4,3,S9,2,"mississippi",1000)', 1000], ['SWITCH(1,4,S8,2,1234.5)', '#N/A'], ['SWITCH(3,2,"",0,"ABC abc")', '#N/A'], ['SWITCH(0,0,S9,12,TRUE)', 0.5], ['SWITCH(2,1.9,0.1,-1,1234.5,S8)', -4],
    ['SWITCH(1,13,2.5,4,"it\'s a 2-way street",12)', 12], ['SWITCH("a","A",1)', 1],
  ],
  'IFNA': [
    ['IFNA(#NUM!,1)', '#NUM!'], ['IFNA(#NUM!,T2)', '#NUM!'], ['IFNA(TRUE,45.678)', true], ['IFNA("a",0.1)', 'a'], ['IFNA(#VALUE!,3)', '#VALUE!'], ['IFNA(U1,-0.5)', 'apple'], ['IFNA(1/0,1E+10)', '#DIV/0!'],
    ['IFNA(T8,12)', ''], ['IFNA("",1E+10)', ''], ['IFNA(#NUM!,-0.5)', '#NUM!'], ['IFNA(#NUM!,T4)', '#NUM!'], ['IFNA(T6,T3)', true], ['IFNA(#NAME?,S11)', '#NAME?'], ['IFNA(#REF!,0.05)', '#REF!'],
    ['IFNA(#VALUE!,1)', '#VALUE!'], ['IFNA(T5,"3")', '4'], ['IFNA(T3,-2.5)', true], ['IFNA(T1,S9)', 10], ['IFNA(NA(),S7)', 21], ['IFNA(T3,99999)', true], ['IFNA(TRUE,1)', true], ['IFNA("",T2)', ''],
    ['IFNA(U1,1E+10)', 'apple'], ['IFNA(1,-2.5)', 1],
  ],
  'TRUE': [
    ['TRUE()', true], ['TRUE()+1', 2],
  ],
  'FALSE': [
    ['FALSE()', false],
  ],
}
