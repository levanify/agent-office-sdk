import { callsWith } from './choices.mjs'
export const calls = (random) => {
  const { number, whole, times } = random, made = (name, ...inputs) => callsWith(random, name, inputs)
  const anything = (name) => [...made(name, 'number'), ...times(30, () => `${name}(${number(-1000, 1000)})`)], steps = (name, ...more) => [...made(name, 'number', 'step', ...more), ...times(60, () => `${name}(${number(-100, 100, 3)},${[0.01, 0.05, 0.1, 0.25, 0.5, 1, 2, 3, 10][whole(0, 8)]})`)]
  return {
    PRODUCT: [...made('PRODUCT', 'numbers', 'numbers?', 'mixed?'), 'PRODUCT(S50)', 'PRODUCT(1E+200,1E+200)'], SUMSQ: made('SUMSQ', 'numbers', 'numbers?', 'mixed?'),
    ROUNDUP: [...made('ROUNDUP', 'number', 'digits'), ...times(40, () => `ROUNDUP(${number(-100, 100, 5)},${whole(0, 4)})`), 'ROUNDUP(1.1*100,0)', 'ROUNDUP(2.22*100,0)'],
    CEILING: steps('CEILING'), FLOOR: steps('FLOOR'), 'CEILING.MATH': [...steps('CEILING.MATH', 'sign?'), 'CEILING.MATH(6.7)', 'CEILING.MATH(-5.5,,1)', 'CEILING.MATH(-5.5,2,-1)'], 'FLOOR.MATH': [...steps('FLOOR.MATH', 'sign?'), 'FLOOR.MATH(6.7)', 'FLOOR.MATH(-5.5,,1)', 'FLOOR.MATH(-5.5,2,-1)'],
    INT: [...anything('INT'), 'INT(0.1+0.7)', 'INT((0.1+0.7)*10)', 'INT(4.1*100)', 'INT(123456789-0.0000004)'], TRUNC: [...made('TRUNC', 'number', 'digits?'), ...times(30, () => `TRUNC(${number(-100, 100)},${whole(0, 3)})`)],
    MOD: [...made('MOD', 'number', 'step'), ...times(60, () => `MOD(${whole(-500, 500)},${whole(1, 12)})`), ...times(40, () => `MOD(${number(-100, 100, 2)},${[1, 0.25, 0.5, 2][whole(0, 3)]})`), 'MOD(5.2,1)', 'MOD(1E+16,3)'], QUOTIENT: made('QUOTIENT', 'number', 'step'), SIGN: anything('SIGN'),
    SQRT: anything('SQRT'), POWER: [...made('POWER', 'number', 'step'), ...times(60, () => `POWER(${number(0, 20)},${number(-4, 6)})`), 'POWER(-8,1/3)', 'POWER(0,0)', 'POWER(0,-1)', 'POWER(-8,0.5)', 'POWER(10,400)'],
    EXP: [...made('EXP', 'number'), ...times(60, () => `EXP(${number(-50, 50)})`), 'EXP(709)', 'EXP(710)', 'EXP(-800)'], LN: [...anything('LN'), ...times(60, () => `LN(${number(0, 2, 6)})`)], LOG: [...made('LOG', 'number', 'step?'), ...times(40, () => `LOG(${number(0, 500)},${whole(2, 12)})`), 'LOG(125,5)', 'LOG(8,2)', 'LOG(0.001)', 'LOG(81,1/3)'],
    LOG10: [...anything('LOG10'), 'LOG10(1000)', 'LOG10(1E+15)'], PI: ['PI()', 'PI()*2', 'ROUND(PI(),4)'],
    RAND: ['RAND()>=0', 'RAND()<1'], RANDBETWEEN: ['RANDBETWEEN(3,3)', 'RANDBETWEEN(5,1)', 'RANDBETWEEN(1.2,2)', 'RANDBETWEEN("x",2)', 'RANDBETWEEN(1,D1)', 'AND(RANDBETWEEN(-5,5)>=-5,RANDBETWEEN(-5,5)<=5)', 'RANDBETWEEN(-7.9,-7)', 'MOD(RANDBETWEEN(1,100),1)'],
  }
}
