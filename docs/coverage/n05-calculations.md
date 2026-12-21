# N05 calculation checks for V1

The four [registered formula specifications](specifications.json) retain their existing acceptance and release requirements. The saved Excel for Mac comparison on the V1 baseline matched 15,752 of 15,756 calls. These differences remain open.

| ID | Observation | Independent check and remaining evidence |
| --- | --- | --- |
| FN-DATEDIF | YD from 29 June 2011 to 1 March 2023 gave 246 days. Excel saved 245. | DATE normalizes 29 February 2023 to 1 March. Moving that month and day into the next year after the start crosses 29 February 2012. The last anniversary rule would break other saved results. Check both sides of 1 March for leap and ordinary start, following and end years on a fresh native grid. |
| FN-XIRR | Excel saved a near-zero rate after an initial zero cash flow. | A payment of 100 followed 365 days later by 110 has a 10% return. A rate near zero leaves a residual close to 10. Preserve the true root and the existing explicit test. Native resolution remains open. |
| FN-TREND | Excel saved about −1.78 × 10⁻¹⁴ at the second point of the fitted squares of 1 through 10. | The fitted line is 11x − 22. At x = 2 its value is zero. Keep the exact result and comparison threshold. Recheck the native rounding difference separately. |
| FN-CONCAT | Excel for Mac saved a rich calculation error for a 32,768-character result. | The protected scalar cases require #VALUE! for that same expression. Keep those answers and recheck native display, error identity and saved metadata at the length boundary. |

## FN-XIRR · scale independent rates

An authorized workbook calculation must return the same annualized rate after multiplying every nonzero flow by a common positive factor. The sum of the absolute amounts can exceed the finite number range even when every input and the result are finite. The initial guess must still pass the relative residual check. Use an initial zero, opposite signs a year apart, a deliberately different guess and both gains and losses. Change a precedent and recalculate. Verify the rate independently from the ratio of the two cash flows. Keep the refusal of a one-sided series. Preserve both workbook date systems and the existing bounded search.

## FN-TREND · single predictor units

Rescaling a single predictor and the requested coordinates by the same factor must preserve the predicted values. Exercise a large unit whose square overflows and a small unit whose square underflows. Use a line with a nonzero intercept and a fit through zero. The returned predictions must retain the requested layout, recalculate after input changes and propagate spreadsheet errors. Scaling the response must scale its predictions, including when an unscaled sum of otherwise finite observations would overflow. Preserve the prediction of zero for the fitted squares above. A native comparison on the additional scales remains outstanding.

## FN-CONCAT and FN-TEXTJOIN · sparse calculated arrays

Join cells in row order over the entire logical array. A physical blank in a direct range is omitted when skipping blanks. A transposed blank that yields zero, a computed false value or an error is a real output even beyond the last used row. Adding an unrelated cell outside the range cannot change the join. Update the output after an edit inside the range. Count the repeated values against the same 32,767-character limit without building an oversized string. Retain empty input handling and the existing separator order. This does not settle the native error identity disagreement above.

## FN-DATEDIF · YD across February

Use the number of whole months left after removing complete years. When the end day is earlier than the start day, borrow the length of the month before the actual end date. Only then apply the remaining months and days to the start date. Do not normalize a February 29 ending in a different year before comparing month and day. Exercise both directions across March, a February 29 end, a January wrap and an invalid interval in both date systems.

A fresh Excel for Mac 16.118 application-level evaluation used only literal arguments. The 97 YD probes combined starts in 2010–2012 with ends in 2023–2024, including leap days and both sides of March 1. The prior calculation matched 55 and the last-anniversary alternative matched 94. Borrowing from the actual preceding month matched all 97. The separate normalized and explicit March 1 forms both produced 245.

The same read-only diagnostic gave a near-zero XIRR with a leading zero for two guesses, and about 10% without that opening flow. A horizontal TREND gave the same small negative residual. The vertical literal was unavailable. ERROR.TYPE gave 14 for two different 32,768-character CONCAT results and 3 for REPT and the concatenation operator. The 32,767-character control succeeded. Keep those three disagreements open. These are scoped diagnostic observations. No workbook was opened, saved or recertified.

## FN-FREQUENCY, FN-LET and FN-LAMBDA · nested arrays in ordinary formulas

A computed histogram is already an array, including the last bin above the greatest bound. Carry it through unary operations, arithmetic, comparisons, scalar calls and IF when another function consumes the resulting array. A plain reference used as a scalar still intersects at the formula location. An explicit single-value operator must still select one value. Retain the same behavior if a computed count supplies a local binding or a function argument. Recalculate after changing a repeated input.

The Apache POI testRVA.xls examples use ordinary formulas at rows 39, 52, 74 and 80. The saved Excel numbers are 8, 1.875, 0.25 and 2. The first count comes from seven input bounds plus the overflow bin. Verify these cells independently after conversion, with expected answers read from the original workbook.

## FN-DGET · empty results

Rows matching a criterion contribute to DGET only when the selected result field is populated. Empty cells and formulas returning the empty string do not count. A single nonempty result wins, including zero, false, a space or an error. No populated result gives #VALUE! and more than one gives #NUM!. Recompute when the result field changes. The saved Apache POI DGet.xls workbook distinguishes each condition at rows 108–119. Counting and aggregation functions keep their own handling of empty values.

## FN-DGET · criteria columns and types

A logical criterion compares with logical values. Text such as FALSE or =TRUE must not select a Boolean. Ignore an unused criteria column only if its cells below the heading are physically blank. A formula yielding empty text is a real condition. It selects text values, including empty text, without matching a blank or numeric zero. A lone equals sign selects a physical blank. Spreadsheet errors in the criteria grid compare by error type.

Match a numeric criteria heading to a database heading by value, including numeric headings supplied as text. Numeric result fields still designate one-based column positions. Reject an unmatched heading or an error used as a heading for a populated condition. The Apache POI DGet.xls controls include rows 18, 52, 68–86 and 93–104. Keep criteria rows as alternatives and conditions on the same row conjunctive.

## FN-DGET · literal error precedents in converted worksheets

When a converted error cell contains a value and a normal, empty formula element, read the spreadsheet error as a typed value. A shared follower with empty formula text must still use its master. Preserve real expressions, arrays and data tables. Recalculate a DGET dependent on the imported table from its inputs, even if a different row contains a literal error. Recheck after a criterion change and an XLSX reopen. In a disposable copy of the converted DGet.xls fixture, removing only empty formula elements on error cells eliminated all 44 stale DGET results.

## FN-FREQUENCY · scalar and reference consumers of IF

The first histogram correction exposed a difference at testRVA.xls row 51 and left row 52 open. The original Excel file stores the legacy value token for IF in rows 51 and 52 and the reference token in rows 74 and 80. A plain scalar expression consuming a conditional reference should take one value. A reference-aware aggregation over that same conditional consumes its list. Adding a histogram as a sibling operand cannot retroactively turn the conditional into a vector. Check both operand orders. Preserve explicit array literals and modern dynamic evaluations. In Excel 16.118 the self-contained literal diagnostic gave 0.25 and 1.125 for the two dynamic expressions. These are independent of the legacy reference results.

## FN-DGET · relative comparisons in a criteria grid

When a criteria heading is blank or does not name a database field, a worksheet formula can select records directly. Support comparisons over individual cell references, literal values and arithmetic. Use the written references for the first record. For each following record advance relative rows by one and leave fixed rows unchanged. Only a true result selects a record. Keep matching a known field against the criterion value, even when a formula produced it.

Verify Apache POI DGet.xls row 46, where the first comparison sees the column heading and the second sees the first numeric entry. Exercise a moving reference outside the table and a fixed threshold. Edit a shifted precedent even when the visible criteria cell stays false, change the threshold, replace the comparison and remove its old inputs. Check mixed criteria and errors. Preserve #VALUE! for unmatched headings with literal values. References that the converter replaced with #NAME? cannot be recovered from a comparison.

## N05 focused replay at 210d76f7

The 30 focused calculation and reader test files passed 930 cases. Changed-source lint and the structural evidence check passed. All 97 saved literal YD probes matched the engine. The unchanged protected Mac Roman comparison matched 15,753 of 15,756 calls across 253 functions. FN-DATEDIF now agrees with the saved answer. FN-XIRR, FN-TREND and FN-CONCAT still disagree for the reasons above.

The targeted public replay used the original Excel caches, the converted input packages and the existing comparison rules. Of 68 compared cells in testRVA.xls, none had an unexplained difference. Of 163 compared cells in DGet.xls, four had unexplained differences.

| FN-DGET row | Observation | Evidence needed |
| --- | --- | --- |
| 41 | The double tilde in the exact criterion matches a single literal tilde. The saved Excel result is #VALUE! and the fixture flags a legacy Excel bug. | Check the exact criterion against literal single and double tildes in a native database grid before changing wildcard semantics. |
| 47–49 | The original binary formula tokens reference the names glasses, age and size. The converted package has no defined names and has #NAME? in each criterion instead. | Exercise named criteria with the original expressions preserved. The direct comparison support covers individual cell references and arithmetic. It cannot infer missing names or evaluate arbitrary formulas. |

This replay covers two workbooks. The broader public comparison, including its 227 insufficient-sample holds, and the remaining release checks stay open.

## FN-XIRR · discounted residuals

A small net present value relative to an undiscounted maturity payment does not establish a root. Compare the residual against the discounted size of the flows before accepting a guess. Keep existing limits on iterative searches and the previous stricter checks when discounting increases the scale.

One unit growing to 10¹⁴ units in fourteen 365-day years grows tenfold each year. Its annual rate is 9. A starting guess of 12 discounts the maturity payment to less than 0.03 units, leaving almost the whole initial payment uncovered. Recalculate for different guesses, reverse the payment signs and split the final payment into same-day installments. Use a second annual rate verified independently by repeated doubling.

## FN-XIRR · workbook calculation budget

Charge the logical input dimensions before expanding sparse references. Charge each discounted cash flow at every trial rate, including convergence checks. A constrained recalculation that runs out of work must report unfinished and must not publish a newly calculated answer. A subsequent edit with the usual budget should settle the workbook. Exercise a modest repeated payment schedule, a sparse reference with absent dates and an ordinary short control.

## SH-42 and FN-IRR · periodic payments

Use the same workbook budget for periodic and dated returns. Charge every payment used to test a candidate rate. Keep the direct result for two periodic payments. Check a long series that doubles the initial outlay after 250 periods and a two-payment control. An exhausted search must report unfinished. Recalculate after a guess change and verify the compounded result independently.

## N05 · XLSX persistence

Recheck FN-DATEDIF, FN-XIRR, FN-IRR, FN-TREND, FN-CONCAT and FN-DGET using generated workbook packages under both date systems. Verify stored expressions and cached results before restarting the calculator. Edit the inputs after reopening and recheck the changed values, spreadsheet errors and expressions after a second save. Inspect the generated packages for structural errors. This is retrospective internal persistence coverage only.

Three comparison holds also have pre-existing test constraints. The XIRR true-rate case in every-function.test.ts requires the leading-zero example to round to 0.1. The TREND entry in statistics-cases.data.ts for the second fitted value of L1:L10 against K1:K10 requires zero. Both published-cases.data.ts and excel-cases.data.ts require #VALUE! for CONCAT over the length limit. Resolving the competing native expectations requires a reference decision.

## FN-TREND · predictions outside the sample scale

For a line through the origin with observations y = 2x, a finite requested coordinate should produce twice that coordinate whenever the result is representable. Cover observations around 10²⁰⁰ and a target of 10⁻²⁰⁰, then reverse the scales. The ratio of the requested coordinate to the sample scale can underflow or overflow even though the prediction is finite. Verify a constant response and a truly out-of-range prediction separately.

## FN-TEXTJOIN · separators at the length limit

Keeping N blank fields emits N − 1 separators. A one-character separator must fit exactly between 32,768 blank cells. Adding one character or one more separator must produce the existing length error. Charge the actual emitted separator lengths, including empty entries in a repeating separator array. Preserve the separator position between blocks and distinguish skipping blanks from retaining them. Use sparse references without constructing a dense array of unused delimiters.

## SH-42 and FN-XIRR · admissible negative roots

For a positive return guess with cash flows indicating a loss, keep every negative trial strictly above −1. In even annual periods an invalid negative growth factor can have the same power as a valid positive growth factor. A receipt equal to one sixteenth of the initial outlay after four years has annual return −0.5, independent of the positive guess. Exercise a rate above 1, a boundary guess of 1, sign reversal and a noninteger return period. Preserve refusal of a supplied guess at or below −1.

## Focused evidence at c0ccc2c9

The 37 focused suites passed 937 cases with 10,780 assertions. All 32 changed TypeScript files passed lint and formatting checks. The structural audit had zero errors. All 1,492 registered entries remained on hold. The 15,753 matching protected answers and four unexplained results from the two public workbooks were unchanged.

Independent local checks covered 196 TREND forecasts on lines through the origin, 48 TEXTJOIN sequences with repeating delimiters and 216 two-payment XIRR schedules. The latter varied common payment scale, annual growth, elapsed years and guess. Six schedules previously gave returns below −1. All 216 now agreed with the annual growth minus one within 10⁻⁷. The XLSX case passed 28 assertions over both workbook date systems.

A second application-level Excel for Mac evaluation used only literal inputs. No workbook was opened or saved. The following observations are diagnostic and do not qualify as native release receipts.

- FN-XIRR matched all 20 long-dated tests to within 4 × 10⁻¹³ of the returned values. Four starting guesses covered fourteen-year growth factors of 10¹³ and 10¹⁴, the latter at two scales, and twenty and fifty years of annual doubling. The leading-zero disagreement is separate.
- FN-TREND matched the shifted-coordinate control of 15. Excel returned the same small negative residual with implicit and explicit coordinates for the fitted squares. On the line y = x with measurements at 1, 2 and 3 times 10⁻²⁰⁰ or 10²⁰⁰, extrapolating to the opposite scale returned the sample mean in Excel. The SDK returns the requested coordinate. Keep those two additional numerical differences open separately.
- FN-CONCAT matched ERROR.TYPE for division by zero and unavailable values even when they followed overlong text. An oversized REPT argument gave 3 in both engines. A CONCAT result over the limit with a logical suffix and a TEXTJOIN result over the limit with an empty separator both gave 14 in Excel and 3 in the SDK. These additional diagnostics share the open native overflow question.
