import { convert } from '../formulas/engineering/convert.ts'
import { complex } from '../formulas/engineering/complex.ts'
import { imabs } from '../formulas/engineering/imabs.ts'
import { imaginary } from '../formulas/engineering/imaginary.ts'
import { imreal } from '../formulas/engineering/imreal.ts'
import { imargument } from '../formulas/engineering/imargument.ts'
import { imconjugate } from '../formulas/engineering/imconjugate.ts'
import { imsum } from '../formulas/engineering/imsum.ts'
import { improduct } from '../formulas/engineering/improduct.ts'
import { imsub } from '../formulas/engineering/imsub.ts'
import { imdiv } from '../formulas/engineering/imdiv.ts'

export const engineering = [convert, complex, imabs, imaginary, imreal, imargument, imconjugate, imsum, improduct, imsub, imdiv] as const
