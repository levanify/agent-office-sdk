export const informationCases: Readonly<Record<string, readonly (readonly [formula: string, result: string | number | boolean])[]>> = {
  'ISBLANK': [
    ['ISBLANK(1)', false], ['ISBLANK("a")', false], ['ISBLANK(TRUE)', false], ['ISBLANK("")', false], ['ISBLANK(T1)', false], ['ISBLANK(T2)', false], ['ISBLANK(T3)', false], ['ISBLANK(T4)', true],
    ['ISBLANK(T5)', false], ['ISBLANK(T6)', false], ['ISBLANK(T8)', false], ['ISBLANK(T10)', false], ['ISBLANK(1/0)', false], ['ISBLANK(NA())', false], ['ISBLANK(#REF!)', false], ['ISBLANK(#NUM!)', false],
    ['ISBLANK(-3.5)', false], ['ISBLANK("5")', false], ['ISBLANK(U1)', false], ['ISBLANK(S1)', false], ['ISBLANK(#NULL!)', false], ['ISBLANK(#VALUE!)', false], ['ISBLANK(#NAME?)', false],
  ],
  'ISERR': [
    ['ISERR(1)', false], ['ISERR("a")', false], ['ISERR(TRUE)', false], ['ISERR("")', false], ['ISERR(T1)', false], ['ISERR(T2)', false], ['ISERR(T3)', false], ['ISERR(T4)', false], ['ISERR(T5)', false],
    ['ISERR(T6)', false], ['ISERR(T8)', false], ['ISERR(T10)', true], ['ISERR(1/0)', true], ['ISERR(NA())', false], ['ISERR(#REF!)', true], ['ISERR(#NUM!)', true], ['ISERR(-3.5)', false],
    ['ISERR("5")', false], ['ISERR(U1)', false], ['ISERR(S1)', false], ['ISERR(#NULL!)', true], ['ISERR(#VALUE!)', true], ['ISERR(#NAME?)', true],
  ],
  'ISNA': [
    ['ISNA(1)', false], ['ISNA("a")', false], ['ISNA(TRUE)', false], ['ISNA("")', false], ['ISNA(T1)', false], ['ISNA(T2)', false], ['ISNA(T3)', false], ['ISNA(T4)', false], ['ISNA(T5)', false],
    ['ISNA(T6)', true], ['ISNA(T8)', false], ['ISNA(T10)', false], ['ISNA(1/0)', false], ['ISNA(NA())', true], ['ISNA(#REF!)', false], ['ISNA(#NUM!)', false], ['ISNA(-3.5)', false], ['ISNA("5")', false],
    ['ISNA(U1)', false], ['ISNA(S1)', false], ['ISNA(#NULL!)', false], ['ISNA(#VALUE!)', false], ['ISNA(#NAME?)', false],
  ],
  'ISTEXT': [
    ['ISTEXT(1)', false], ['ISTEXT("a")', true], ['ISTEXT(TRUE)', false], ['ISTEXT("")', true], ['ISTEXT(T1)', false], ['ISTEXT(T2)', true], ['ISTEXT(T3)', false], ['ISTEXT(T4)', false],
    ['ISTEXT(T5)', true], ['ISTEXT(T6)', false], ['ISTEXT(T8)', true], ['ISTEXT(T10)', false], ['ISTEXT(1/0)', false], ['ISTEXT(NA())', false], ['ISTEXT(#REF!)', false], ['ISTEXT(#NUM!)', false],
    ['ISTEXT(-3.5)', false], ['ISTEXT("5")', true], ['ISTEXT(U1)', true], ['ISTEXT(S1)', false], ['ISTEXT(#NULL!)', false], ['ISTEXT(#VALUE!)', false], ['ISTEXT(#NAME?)', false],
  ],
  'ISNONTEXT': [
    ['ISNONTEXT(1)', true], ['ISNONTEXT("a")', false], ['ISNONTEXT(TRUE)', true], ['ISNONTEXT("")', false], ['ISNONTEXT(T1)', true], ['ISNONTEXT(T2)', false], ['ISNONTEXT(T3)', true],
    ['ISNONTEXT(T4)', true], ['ISNONTEXT(T5)', false], ['ISNONTEXT(T6)', true], ['ISNONTEXT(T8)', false], ['ISNONTEXT(T10)', true], ['ISNONTEXT(1/0)', true], ['ISNONTEXT(NA())', true],
    ['ISNONTEXT(#REF!)', true], ['ISNONTEXT(#NUM!)', true], ['ISNONTEXT(-3.5)', true], ['ISNONTEXT("5")', false], ['ISNONTEXT(U1)', false], ['ISNONTEXT(S1)', true], ['ISNONTEXT(#NULL!)', true],
    ['ISNONTEXT(#VALUE!)', true], ['ISNONTEXT(#NAME?)', true],
  ],
  'ISLOGICAL': [
    ['ISLOGICAL(1)', false], ['ISLOGICAL("a")', false], ['ISLOGICAL(TRUE)', true], ['ISLOGICAL("")', false], ['ISLOGICAL(T1)', false], ['ISLOGICAL(T2)', false], ['ISLOGICAL(T3)', true],
    ['ISLOGICAL(T4)', false], ['ISLOGICAL(T5)', false], ['ISLOGICAL(T6)', false], ['ISLOGICAL(T8)', false], ['ISLOGICAL(T10)', false], ['ISLOGICAL(1/0)', false], ['ISLOGICAL(NA())', false],
    ['ISLOGICAL(#REF!)', false], ['ISLOGICAL(#NUM!)', false], ['ISLOGICAL(-3.5)', false], ['ISLOGICAL("5")', false], ['ISLOGICAL(U1)', false], ['ISLOGICAL(S1)', false], ['ISLOGICAL(#NULL!)', false],
    ['ISLOGICAL(#VALUE!)', false], ['ISLOGICAL(#NAME?)', false],
  ],
  'ISREF': [
    ['ISREF(1)', false], ['ISREF(TRUE)', false], ['ISREF("")', false], ['ISREF(T1)', true], ['ISREF(T2)', true], ['ISREF(T3)', true], ['ISREF(T4)', true], ['ISREF(T5)', true], ['ISREF(T6)', true],
    ['ISREF(T8)', true], ['ISREF(T10)', true], ['ISREF(1/0)', false], ['ISREF(NA())', false], ['ISREF(#NUM!)', false], ['ISREF(-3.5)', false], ['ISREF("5")', false], ['ISREF(U1)', true], ['ISREF(S1)', true],
    ['ISREF(#NULL!)', false], ['ISREF(#VALUE!)', false], ['ISREF(#NAME?)', false], ['ISREF(S1:S3)', true], ['ISREF(INDIRECT("S1"))', true], ['ISREF(OFFSET(S1,1,0))', true],
  ],
  'N': [
    ['N(1)', 1], ['N("a")', 0], ['N(TRUE)', 1], ['N("")', 0], ['N(T1)', 10], ['N(T2)', 0], ['N(T3)', 1], ['N(T4)', 0], ['N(T5)', 0], ['N(T6)', '#N/A'], ['N(T8)', 0], ['N(T10)', '#DIV/0!'],
    ['N(1/0)', '#DIV/0!'], ['N(NA())', '#N/A'], ['N(#REF!)', '#REF!'], ['N(#NUM!)', '#NUM!'], ['N(-3.5)', -3.5], ['N("5")', 0], ['N(U1)', 0], ['N(S1)', 1], ['N(#NULL!)', '#NULL!'], ['N(#VALUE!)', '#VALUE!'],
    ['N(#NAME?)', '#NAME?'], ['N("2024-01-01")', 0],
  ],
  'T': [
    ['T(1)', ''], ['T("a")', 'a'], ['T(TRUE)', ''], ['T("")', ''], ['T(T1)', ''], ['T(T2)', 'x'], ['T(T3)', ''], ['T(T4)', ''], ['T(T5)', '4'], ['T(T6)', '#N/A'], ['T(T8)', ''], ['T(T10)', '#DIV/0!'],
    ['T(1/0)', '#DIV/0!'], ['T(NA())', '#N/A'], ['T(-3.5)', ''], ['T("5")', '5'], ['T(U1)', 'apple'], ['T(S1)', ''],
  ],
  'TYPE': [
    ['TYPE(1)', 1], ['TYPE("a")', 2], ['TYPE("")', 2], ['TYPE(T1)', 1], ['TYPE(T2)', 2], ['TYPE(T4)', 1], ['TYPE(T5)', 2], ['TYPE(T6)', 16], ['TYPE(T10)', 16], ['TYPE(1/0)', 16], ['TYPE(NA())', 16],
    ['TYPE(#REF!)', 16], ['TYPE(#NUM!)', 16], ['TYPE(-3.5)', 1], ['TYPE("5")', 2], ['TYPE(U1)', 2], ['TYPE(S1)', 1], ['TYPE(#NULL!)', 16], ['TYPE(#VALUE!)', 16], ['TYPE(#NAME?)', 16], ['TYPE({1,2})', 64],
  ],
  'ERROR.TYPE': [
    ['ERROR.TYPE(1)', '#N/A'], ['ERROR.TYPE("a")', '#N/A'], ['ERROR.TYPE(TRUE)', '#N/A'], ['ERROR.TYPE("")', '#N/A'], ['ERROR.TYPE(T1)', '#N/A'], ['ERROR.TYPE(T2)', '#N/A'], ['ERROR.TYPE(T3)', '#N/A'],
    ['ERROR.TYPE(T4)', '#N/A'], ['ERROR.TYPE(T5)', '#N/A'], ['ERROR.TYPE(T6)', 7], ['ERROR.TYPE(T8)', '#N/A'], ['ERROR.TYPE(T10)', 2], ['ERROR.TYPE(1/0)', 2], ['ERROR.TYPE(NA())', 7],
    ['ERROR.TYPE(#REF!)', 4], ['ERROR.TYPE(#NUM!)', 6], ['ERROR.TYPE(-3.5)', '#N/A'], ['ERROR.TYPE("5")', '#N/A'], ['ERROR.TYPE(U1)', '#N/A'], ['ERROR.TYPE(S1)', '#N/A'], ['ERROR.TYPE(#NULL!)', 1],
    ['ERROR.TYPE(#VALUE!)', 3], ['ERROR.TYPE(#NAME?)', 5],
  ],
  'ISEVEN': [
    ['ISEVEN(2.5)', true], ['ISEVEN(7)', false], ['ISEVEN(T8)', '#VALUE!'], ['ISEVEN(-1)', false], ['ISEVEN(T2)', '#VALUE!'], ['ISEVEN(0.05)', true], ['ISEVEN(-2.5)', true], ['ISEVEN(12)', true],
    ['ISEVEN(-0.5)', true], ['ISEVEN(S11)', true], ['ISEVEN(-1E+307)', true], ['ISEVEN(S7)', false], ['ISEVEN(3)', false], ['ISEVEN(T6)', '#N/A'], ['ISEVEN(1E-9)', true], ['ISEVEN("x")', '#VALUE!'],
    ['ISEVEN(-7)', false], ['ISEVEN(1000)', true], ['ISEVEN(-1234.5678)', true], ['ISEVEN(0)', true], ['ISEVEN(99999)', false], ['ISEVEN(10)', true], ['ISEVEN(45.678)', false], ['ISEVEN(1/3)', true],
  ],
  'ISODD': [
    ['ISODD(-1)', true], ['ISODD(S7)', true], ['ISODD(S9)', false], ['ISODD(0.1)', false], ['ISODD(7)', true], ['ISODD(-2.5)', false], ['ISODD(-7)', true], ['ISODD(10)', false], ['ISODD(1E+307)', false],
    ['ISODD(1000)', false], ['ISODD(12)', false], ['ISODD(1E-9)', false], ['ISODD(3)', true], ['ISODD(S8)', false], ['ISODD(S11)', false], ['ISODD(45.678)', true], ['ISODD(1E+10)', false],
    ['ISODD(1)', true], ['ISODD(0)', false], ['ISODD(-1E+307)', false], ['ISODD(0.05)', false], ['ISODD(T10)', '#DIV/0!'], ['ISODD(1.005)', true], ['ISODD(1/3)', false],
  ],
  'ISFORMULA': [
    ['ISFORMULA(T6)', true], ['ISFORMULA(T1)', false], ['ISFORMULA(S50)', false], ['ISFORMULA(D1)', true], ['ISFORMULA(C11)', true], ['ISFORMULA(U1)', false], ['ISFORMULA(D2)', false],
    ['ISFORMULA(D3)', true], ['ISFORMULA(T10)', true], ['ISFORMULA(A1)', false], ['ISFORMULA(C1)', false], ['ISFORMULA(T4)', false],
  ],
  'NA': [
    ['NA()', '#N/A'], ['ISNA(NA())', true], ['IFERROR(NA(),3)', 3],
  ],
}
