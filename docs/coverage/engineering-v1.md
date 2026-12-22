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

## Focused evidence

The isolated cases at `39d65c3ccf80ceac83a945d16101c5a750f538d7`
captured nine calculation failures. The SDK case already passed.
At `41a4a3ab934d521894d91d43c0e728b2a736786f` all nine failures pass.

- FN-CONVERT had returned zero for 10⁻²⁰ K in millikelvin and a
  negative value for the reverse direction. Aliases preserve their
  quantity directly. Kelvin and Rankine use their common zero point.
- FN-IMDIV reserves headroom for two terms in the numerator. FN-IMPRODUCT
  keeps a separate scale in steps of 2⁵¹² when multiplying factors would
  otherwise exceed the range or collapse to zero. A factor stays below
  2⁵¹⁰ after rescaling so each sum of two products fits.
- FN-IMSQRT, FN-IMPOWER, FN-IMLN, FN-IMLOG, FN-IMLOG2 and FN-IMLOG10
  use scaled magnitudes. An unrepresentable magnitude still fails
  FN-IMABS. The independent components were calculated with 80-decimal-digit
  arithmetic using the identities above, then checked at 12 significant
  digits on both dates and both conjugates.

The [calculator cases](../../packages/sheet/src/calculator/engineering-scale.test.ts)
and [SDK workflow](../../packages/checks/src/engines/engineering-workbook.test.ts)
ran with the existing functions, complex extensions, circular, hyperbolic
and inverse-angle cases. All 127 passed in seven files with one worker.
The public workflow included FN-COMPLEX and FN-IMCONJUGATE. It changed
both speed and imaginary-unit suffix, exercised invalid dimensions,
undid and redid the changes and repeated the edits after native-format
export and internal re-import. The XLSX passed the package check.
Both engine and server strict types and all focused lint and format
checks passed. The prior 20 function bindings to the shared complex
implementation have current hashes. No previous evidence was removed.

The 17 additional retained inverse-angle, circular and hyperbolic cases
passed all 376 assertions. The focused proof review validated 61 file
digests and the recorded failure history across 31 claims. The transport
tests previously associated with these rows were outside this run.
The editor, agent, transport, permissions, concurrent operations, native
application, performance and combined release evidence remain open.
