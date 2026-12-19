export const startOfEach = [
  ['$ in millions', 'FY25', 'FY26', 'Growth'], ['Rent', 10, 12, '=C2-B2'], ['Travel', 20, 18, '=C3-B3'], ['Cloud', 30, 45, '=C4-B4'], ['Costs', '=SUM(B2:B4)', '=SUM(C2:C4)', '=C5-B5'],
  ['Price', 4, 5], ['Volume', 100, 110], ['Revenue', '=B6*B7', '=C6*C7'], ['Profit', '=B8-B5', '=C8-C5'],
] as const

export type Turned = 'main' | 'draft' | 'not compared'
export interface Answers { readonly turned: Turned; readonly pairs: readonly string[] }
export const answers: Readonly<Record<string, Answers>> = {
  'E09 different places': { turned: 'draft', pairs: [
    'B2=11 | C3=7 | | B2=11 C3=7 B5=61 C5=64', 'B2=11 | B3=25 | !B5 !B9 | B5=66 B9=334', 'B2=0 | C2=0 | !D2 | D2=0 B5=50 C5=63', 'C6=6 | C7=120 | !C8 | C8=720 C9=645', 'B4=31 | B7=90 | !B9 | B5=61 B8=360 B9=299',
    'C4=50 | B4=40 | !D4 !D5 | D4=10 B5=70 C5=80 D5=10', 'A2=Rental | C7=120 | | A2=Rental C8=600', 'A3=Trips | A4=Servers | | A3=Trips A4=Servers', 'F2=1 | G2=2 | | F2=1 G2=2', 'F2=1 | F3=2 | | F2=1 F3=2', 'B2=11 | F2=7 | | B2=11 F2=7',
    'C2=13 | C3=19 | !C5 | C5=77 C9=473', 'C2=13 | C6=6 | !C9 | C5=76 C8=660 C9=584', 'B3=21 | C3=21 | !D3 | D3=0', 'B2=12 | C4=40 | !D5 | B5=62 C5=70 D5=8', 'B6=3 | C6=4 | | B8=300 C8=440', 'B7=50 | C7=60 | | B8=200 C8=300',
    'B2=11, B3=21 | B4=31 | !B5 | B5=63', 'B2=11 | B3=21, B4=31 | !B5 | B5=63', 'B2=1, C2=2 | B3=3, C3=4 | !B5 !C5 !D5 | B5=34 C5=51 D5=17', 'F5==B5*2 | B2=11 | | F5=122', 'F5==B5*2 | F6==C5*2 | | F5=120 F6=150', 'B9=5 | B2=11 | | B9=5 B5=61',
    'B2=1 | C5=80 | !D5 | B5=51 D5=29', 'A7=Units | A8=Sales | | A7=Units A8=Sales', 'C4=0 | B4=0 | !D4 | D4=0 B5=30 C5=30', 'B6=0 | B7=0 | | B8=0 B9=-60',
  ] },
  'E09 the same change on both sides': { turned: 'draft', pairs: [
    'B2=11 | B2=11 | | B2=11 B5=61', 'A2=Rental | A2=Rental | | A2=Rental', 'B2=11, C2=13 | B2=11 | | B2=11 C2=13', 'B2=11 | B2=11, C3=7 | | B5=61 C3=7', '-3 | -3 | | A3=Cloud B4=40 C4=57', 'B2:C2~ | B2:C2~ | | B2= C2= B5=50 C5=63', 'B2:C2% | B2:C2% | | B2=10 C2=12',
    'B5=70 | B5=70 | | B5=70 B9=330', 'F5==B5*2 | F5==B5*2 | | F5=120', '-C | -C | | C2=#REF! B2=10', '-2:3 | -2:3 | | A2=Cloud B3=30',
  ] },
  'E10 two different numbers for one cell': { turned: 'main', pairs: [
    'B2=11 | B2=12 | ?B2 | B2=12 B5=62', 'C7=120 | C7=130 | ?C7 | C8=650', 'B2=11 | B2==C2*2 | ?B2 | B2=24 B5=74', 'B5=70 | B5=80 | ?B5 | B5=80 B9=320', 'B5=70 | B5==SUM(B2:B3) | ?B5 | B5=30', 'B5==SUM(B2:B3) | B5==B2+B4 | ?B5 | B5=40', 'D2==B2 | D2==C2 | ?D2 | D2=12', 'F2=1 | F2=2 | ?F2 | F2=2',
    'B2=11 | B2:C2~ | ?B2 | B2= C2=', 'B2:C2~ | B2=12 | ?B2 | B2=12 C2=', 'A2=Rental | A2=Lease | ?A2 | A2=Lease', 'B2=11, C2=13 | B2=12, C2=14 | ?B2 ?C2 | B2=12 C2=14', 'B2=11, C2=13 | B2=12, C3=9 | ?B2 | B2=12 C2=13 C3=9', 'B2=none | B2=12 | ?B2 | B2=12', 'B2=0 | B2:C3~ | ?B2 | B2= C3=',
    'B2=11, B3=21, B4=31 | B3=22 | ?B3 | B2=11 B3=22 B4=31 B5=64', 'B3=22 | B2=11, B3=21, B4=31 | ?B3 | B2=11 B3=21 B4=31 B5=63', 'B2=11, B2=13 | B2=12 | ?B2 | B2=12', 'B2=11 | B2=13, B2=12 | ?B2 | B2=12', 'B2==C2 | B2==C3 | ?B2 | B2=18', 'F2=x | F2=y | ?F2 | F2=y', 'D5=1 | D5=2 | ?D5 | D5=2', 'B8=1 | B8==B6*2 | ?B8 | B8=8 B9=-52', 'C2=1, C3=2, C4=3 | C4=4 | ?C4 | C2=1 C3=2 C4=4 C5=7', 'A1=$ in thousands | A1=€ in millions | ?A1 | A1=€ in millions',
  ] },
  'E09 a row that one side deleted': { turned: 'draft', pairs: [
    '-3 | B3=21 | !B3 | A3=Cloud B4=40', 'B3=21 | -3 | ?3:3 | A3=Cloud B4=40', '-3 | B2=11 | !B4 | B2=11 B4=41', 'B2=11 | -3 | !B5 | B2=11 B4=41', '-7 | C2=13 | | C2=13 A7=Revenue', '-3 | C7=120 | | C7=600 A7=Revenue', '-3, -3 | B2=11 | | B3=11 A3=Costs', '-9 | B2=11 | | B5=61 A9=',
  ] },
  'E18 rows in one total': { turned: 'draft', pairs: [
    '+3:Food,5,6 | +3:Food,5,6 | ?B6 ?C6 | B7=70 C7=87', '+3:Food,5,6 | +4:Tools,1,2 | ?B6 ?C6 | B7=66 C7=83', '+3:Food,5,6 | B2=11 | !B6 | B6=66 C6=81', 'B2=11 | +3:Food,5,6 | !B5 | B6=66 C6=81', 'B4=31 | +3:Food,5,6 | !B5 | B5=31 B6=66', '+3:Food,5,6 | +8:Extra,1,2 | | B6=65 A10=Revenue B10=400',
    '+3 | B3=21 | | B4=21 B6=61', 'B3=21 | +3 | | B4=21 B6=61', '+3 | +8 | | A4=Travel A10=Revenue', '+3 | +3 | | A5=Travel B7=60', '+8:Extra,1,2 | +9:Other,3,4 | | A8=Extra A10=Other B11=340', '+3:Food,5,6 | C7=120 | | C8=120 C9=600 C10=519',
  ] },
  'E09 columns': { turned: 'draft', pairs: [
    '+C | C2=13 | | D2=13 D5=76', 'C2=13 | +C | | D2=13 D5=76', '-C | B2=11 | | B2=11 B5=61', '-C | C2=13 | !C2 | B2=10', 'C2=13 | -C | ?C:C | B2=10 B5=60', '+B | C2=13 | | C2=10 D2=13', '+C | +D | | B2=10 D2=12 F2=2', '+B | B2=11 | | C2=11 C5=61',
  ] },
  'E19 what a number means': { turned: 'draft', pairs: [
    'B2:C2% | B2=11 | ?B2 | B2=11', 'B2=11 | B2:C2% | ?B2:C2 | B2=11', 'B2:C2% | B3=21 | | B5=61', 'B3=21 | B2:C2% | | B5=61', 'A1=$ in thousands | B2=11 | ?B2 | B2=11', 'B2=11 | A1=$ in thousands | ?A1 | B2=11 A1=$ in thousands', 'A1=€ in millions | C7=120 | ?C7 | C7=120', 'A1=€ in millions | B5=70 | ?B5 | B5=70',
    'A1=$ in thousands | A3=Trips | ?A3 | A3=Trips A1=$ in thousands', 'A1=$ in thousands | B2=11, B3=21 | ?B2 ?B3 | B2=11 B3=21', 'A2=Rental | B2=11 | ?B2 | A2=Rental B2=11', 'B2=11 | A2=Rental | ?A2 | A2=Rental B2=11',
  ] },
  'E09 moved, copied, and a part of it deleted': { turned: 'not compared', pairs: [
    '>A7:C7@A12 | C2=13 | | A12=Volume B12=100 B8=400 C2=13', 'C2=13 | >A7:C7@A12 | | B12=100 B8=400 C2=13', 'B7=90 | >A7:C7@A12 | ?A7:C7 | B12=90 B8=360', '=B2:C2@F2 | B3=21 | | F2=10 G2=12 B5=61', 'B2=11 | =B2:C2@F2 | ?B2:C2 | B2=11 F2=10', '-3:4 | -4 | | A3=Costs B3=10', '=B2:C2@B3 | B3=21 | ?B3 | B3=21 C3=12',
  ] },
}
