import { callsWith } from './choices.mjs'
export const calls = (random) => {
  const made = (name, ...inputs) => callsWith(random, name, inputs)
  return {
    AND: [...made('AND', 'truths', 'truths?', 'truths?'), 'AND(S50)', 'AND(TRUE,)', 'AND({TRUE,FALSE})', 'AND({"TRUE"})'], OR: [...made('OR', 'truths', 'truths?', 'truths?'), 'OR(S50)', 'OR(FALSE,)'], XOR: made('XOR', 'truths', 'truths?', 'truths?'),
    IFS: [...made('IFS', 'truth', 'number', 'truth', 'text'), 'IFS(TRUE,1,1/0,2)', 'IFS(1/0,1,TRUE,2)', 'IFS("x",1)', 'IFS(FALSE,1/0,TRUE,3)'], SWITCH: [...made('SWITCH', 'place', 'place', 'number', 'place', 'text', 'number?'), 'SWITCH("a","A",1)', 'SWITCH(1,"1",5,6)', 'SWITCH(S50,0,"zero","else")', 'SWITCH(1/0,1,2,3)', 'SWITCH(2,1/0,1,2,5)', 'SWITCH(1,1,7,1/0,8)'],
    IFNA: [...made('IFNA', 'value', 'number'), 'IFNA(NA(),1/0)', 'IFNA(VLOOKUP(99,V1:W12,2,FALSE),"none")'], TRUE: ['TRUE()', 'TRUE()+1'], FALSE: ['FALSE()', 'FALSE()&""'],
  }
}
