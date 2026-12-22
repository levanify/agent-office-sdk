# SH-43 · Units and complex numbers

## Contract

Start at `713b5026c7d77dc6e4095eca4ef675152f671296` and retain all
[existing examples](../../packages/sheet/src/calculator/functions.test.ts).
Cover both workbook date systems. Exercise discovery, editing, error
recovery, undo, redo, save and XLSX export and import through the public
workbook boundary. Check the actual formula results after edits on each
copy. The compound speed 36 km/h is 10 m/s. The product of 3 + 4j with
its conjugate is 25. Incompatible dimensions return `#N/A` and mixing
imaginary-unit suffixes returns `#NUM!`.

## Independent numerical controls

- FN-CONVERT preserves a quantity through unit aliases. Millikelvin is
  0.001 K and one Rankine degree is 5/9 K. Both scales have the same
  absolute zero. A positive input of 10⁻²⁰ cannot become zero or
  negative. Keep the Fahrenheit and Celsius offsets for ordinary cases.
- FN-IMDIV preserves a finite quotient even when an intermediate sum
  exceeds the range. For real x, x(1 + i)/(1 + i) is x,
  x(1 + j)/(1 − j) is xj, and x/(0.5 + 0.5j) is x − xj.
  Reject zero divisors and genuinely unrepresentable results.
- FN-IMPRODUCT preserves the result of multiplying by reciprocal real
  factors in succession. Test both orders of magnitude, zero factors,
  genuinely unrepresentable results and suffix mismatches.
- FN-IMSQRT and FN-IMPOWER use the principal square root. For positive
  x and z = x + xj, its real and imaginary components are the square
  roots of x(√2 + 1)/2 and x(√2 − 1)/2 respectively. Conjugation changes
  the sign of the imaginary component. Verify inverse fractional powers.
- FN-IMLN, FN-IMLOG, FN-IMLOG2 and FN-IMLOG10 use the principal
  logarithm. For z above, the real component in base e is ln(x) + ln(2)/2
  and the imaginary component is π/4. Divide by ln(base) for each other
  base. Zero, invalid bases and mixed suffixes retain their domain errors.
  At x = 1.4 × 10³⁰⁸, the magnitude itself exceeds the numeric range.
  The square root, its reciprocal and all four logarithms remain finite.
  The magnitude function must still report an error in this case.

These controls derive from unit definitions and algebra. They do not
supply independent native application qualification.
