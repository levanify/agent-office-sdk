use std::rc::Rc;

use crate::dates::{Day, day_of, months_later, serial_for};
use crate::engine::{Engine, Frame};
use crate::formula::{pick, settled};
use crate::maths::{exponent, logarithm, raised, round_half, round_to, rounded15};
use crate::scalar::{Block, Failure, Found, Range, Scalar, Stop, Value};

macro_rules! functions {
    ($($name:literal $variant:ident $least:literal $most:literal),* $(,)?) => {
        #[derive(Clone, Copy, PartialEq, Eq, Debug)]
        pub enum Function { $($variant),* }
        const ALL: &[(&str, Function, usize, usize)] = &[$(($name, Function::$variant, $least, $most)),*];
    };
}
functions! {
    "IF" If 2 3, "IFERROR" IfError 2 2, "IFNA" IfNa 2 2, "CHOOSE" Choose 2 255, "SWITCH" Switch 3 255, "IFS" Ifs 2 254,
    "AND" And 1 255, "OR" Or 1 255, "NOT" Not 1 1,
    "SUM" Sum 1 255, "MAX" Max 1 255, "MIN" Min 1 255, "AVERAGE" Average 1 255, "COUNT" Count 1 255,
    "COUNTA" CountA 1 255, "PRODUCT" Product 1 255, "SUMPRODUCT" SumProduct 1 255,
    "SUMIF" SumIf 2 3, "SUMIFS" SumIfs 3 255, "COUNTIF" CountIf 2 2, "COUNTIFS" CountIfs 2 254,
    "AVERAGEIFS" AverageIfs 3 255, "AVERAGEIF" AverageIf 2 3, "MAXIFS" MaxIfs 3 255, "MINIFS" MinIfs 3 255,
    "SEARCH" Search 2 3, "TEXT" Text 2 2, "PROPER" Proper 1 1,
    "DAY" Day 1 1, "MONTH" Month 1 1, "YEAR" Year 1 1, "DATE" Date 3 3, "EOMONTH" EndOfMonth 2 2, "EDATE" MonthsLater 2 2,
    "WEEKDAY" Weekday 1 2, "INT" Int 1 1, "MOD" Mod 2 2, "ROUND" Round 2 2, "ROUNDUP" RoundUp 2 2,
    "ROUNDDOWN" RoundDown 2 2, "TRUNC" Trunc 1 2, "ABS" Abs 1 1, "SIGN" Sign 1 1, "SQRT" Sqrt 1 1, "POWER" Power 2 2,
    "EXP" Exp 1 1, "LN" Ln 1 1, "ISNUMBER" IsNumber 1 1, "ISBLANK" IsBlank 1 1, "ISERROR" IsError 1 1, "ISERR" IsErr 1 1,
    "ISTEXT" IsText 1 1, "ISNA" IsNa 1 1, "NA" Na 0 0, "N" N 1 1, "TRUE" True 0 0, "FALSE" False 0 0,
    "INDEX" Index 2 4, "MATCH" Match 2 3, "VLOOKUP" VLookup 3 4, "HLOOKUP" HLookup 3 4,
    "ROW" Row 0 1, "COLUMN" Column 0 1, "ROWS" Rows 1 1, "COLUMNS" Columns 1 1,
    "TEXTBEFORE" TextBefore 2 6, "TEXTAFTER" TextAfter 2 6, "TRIM" Trim 1 1, "SUBSTITUTE" Substitute 3 4, "LEFT" Left 1 2,
    "RIGHT" Right 1 2, "MID" Mid 3 3, "LEN" Len 1 1, "DAYS" Days 2 2, "DATEDIF" DateDif 3 3, "WORKDAY" WorkDay 2 3,
    "NETWORKDAYS" NetworkDays 2 3, "XLOOKUP" XLookup 3 6, "XMATCH" XMatch 2 4,
    "MAP" Map 2 255, "REDUCE" Reduce 3 3, "SCAN" Scan 3 3, "BYROW" ByRow 2 2, "BYCOL" ByColumn 2 2,
    "MAKEARRAY" MakeArray 3 3, "SEQUENCE" Sequence 1 4, "GROUPBY" GroupBy 3 8, "FILTER" Filter 2 3, "VSTACK" StackDown 1 255,
    "HSTACK" StackAcross 1 255, "DROP" Drop 2 3, "TAKE" Take 2 3, "TOCOL" ToColumn 1 3, "TOROW" ToRow 1 3,
    "CHOOSECOLS" ChooseColumns 2 255, "CHOOSEROWS" ChooseRows 2 255, "UNIQUE" Unique 1 3, "SORT" Sort 1 4,
    "SORTBY" SortBy 2 255, "TRANSPOSE" Transpose 1 1, "EXPAND" Expand 2 4, "WRAPROWS" WrapRows 2 3,
    "WRAPCOLS" WrapColumns 2 3, "TRIMRANGE" TrimRange 1 3, "TEXTSPLIT" TextSplit 2 6, "TEXTJOIN" TextJoin 3 255,
    "CONCAT" Concat 1 255, "FIND" Find 2 3, "UPPER" Upper 1 1, "LOWER" Lower 1 1, "REPT" Repeat 2 2,
    "EXACT" Exact 2 2, "YEARFRAC" YearFraction 2 3, "DAYS360" Days360 2 3, "ISOMITTED" IsOmitted 1 1,
    "ISLOGICAL" IsLogical 1 1,
    "PMT" Pmt 3 5, "PV" Pv 3 5, "FV" Fv 3 5, "IPMT" Ipmt 4 6, "PPMT" Ppmt 4 6, "NPER" Nper 3 5, "RATE" Rate 3 6,
    "CUMIPMT" CumulativeInterest 6 6, "CUMPRINC" CumulativePrincipal 6 6, "EFFECT" Effect 2 2, "NOMINAL" Nominal 2 2,
    "RRI" Rri 3 3, "PDURATION" PeriodsToGrow 3 3, "NPV" Npv 1 255, "IRR" Irr 1 2, "MIRR" Mirr 3 3, "XNPV" Xnpv 3 3,
    "XIRR" Xirr 2 3, "SLN" StraightLine 3 3, "SYD" SumOfYears 4 4, "DDB" DoubleDecline 4 5, "DB" FixedDecline 4 5,
    "VDB" VariableDecline 5 7, "MEDIAN" Median 1 255, "STDEV.S" Deviation 1 255, "STDEV.P" PopulationDeviation 1 255,
    "VAR.S" Variance 1 255, "VAR.P" PopulationVariance 1 255, "STDEVA" DeviationA 1 255,
    "STDEVPA" PopulationDeviationA 1 255, "VARA" VarianceA 1 255, "VARPA" PopulationVarianceA 1 255,
    "SUMSQ" SumOfSquares 1 255, "MAXA" MaxA 1 255, "MINA" MinA 1 255, "AVERAGEA" AverageA 1 255,
    "GEOMEAN" GeometricMean 1 255, "HARMEAN" HarmonicMean 1 255, "RANK.EQ" Rank 2 3, "RANK.AVG" RankAverage 2 3,
    "PERCENTILE.INC" Percentile 2 2, "PERCENTILE.EXC" PercentileExclusive 2 2, "QUARTILE.INC" Quartile 2 2,
    "QUARTILE.EXC" QuartileExclusive 2 2, "LARGE" Large 2 2, "SMALL" Small 2 2, "PERCENTRANK" PercentRank 2 3,
    "PERCENTRANK.INC" PercentRankInclusive 2 3, "PERCENTRANK.EXC" PercentRankExclusive 2 3, "CORREL" Correlation 2 2,
    "PEARSON" Pearson 2 2, "COVARIANCE.P" Covariance 2 2, "COVARIANCE.S" SampleCovariance 2 2, "RSQ" Determination 2 2,
    "SLOPE" Slope 2 2, "INTERCEPT" Intercept 2 2, "STEYX" StandardError 2 2, "FORECAST.LINEAR" Forecast 3 3,
    "SIN" Sin 1 1, "COS" Cos 1 1, "TAN" Tan 1 1, "ASIN" Asin 1 1, "ACOS" Acos 1 1, "ATAN" Atan 1 1, "ATAN2" Atan2 2 2,
    "SINH" Sinh 1 1, "COSH" Cosh 1 1, "TANH" Tanh 1 1, "RADIANS" Radians 1 1, "DEGREES" Degrees 1 1, "PI" Pi 0 0,
    "LOG" Log 1 2, "LOG10" Log10 1 1, "CEILING" Ceiling 2 2, "FLOOR" Floor 2 2, "CEILING.MATH" CeilingMath 1 3,
    "FLOOR.MATH" FloorMath 1 3, "MROUND" ToMultiple 2 2, "QUOTIENT" Quotient 2 2, "EVEN" Even 1 1, "ODD" Odd 1 1,
    "FACT" Factorial 1 1,
}
const FARTHEST: f64 = 32_767.0;

#[derive(Clone, Copy, PartialEq)]
enum Takes {
    Number,
    Strict,
    Truth,
    Any,
}

const ALIASES: &[(&str, &str)] = &[
    ("STDEV", "STDEV.S"),
    ("STDEVP", "STDEV.P"),
    ("VAR", "VAR.S"),
    ("VARP", "VAR.P"),
    ("RANK", "RANK.EQ"),
    ("PERCENTILE", "PERCENTILE.INC"),
    ("QUARTILE", "QUARTILE.INC"),
    ("COVAR", "COVARIANCE.P"),
    ("FORECAST", "FORECAST.LINEAR"),
];

impl Function {
    pub fn numbered(name: &str) -> i32 {
        let name = ALIASES.iter().find(|(known, _)| *known == name).map_or(name, |(_, same)| same);
        ALL.iter().position(|(known, ..)| *known == name).map_or(-1, |at| at as i32)
    }
    pub fn from_number(number: i32) -> Option<Self> {
        ALL.get(usize::try_from(number).ok()?).map(|(_, function, ..)| *function)
    }
    pub fn fits(self, count: usize) -> bool {
        let (_, _, least, most) = ALL[self as usize];
        let pairs = match self {
            Function::SumIfs | Function::AverageIfs | Function::MaxIfs | Function::MinIfs => count % 2 == 1,
            Function::CountIfs | Function::Ifs => count.is_multiple_of(2),
            _ => true,
        };
        count >= least && count <= most && pairs
    }
    fn is_worded(self) -> bool {
        use Function::*;
        matches!(self, TextBefore | TextAfter | Trim | Substitute | Left | Right | Mid | Len)
    }
    fn simple(self) -> Option<Takes> {
        use Function::*;
        match self {
            Year | Date | Weekday | Int | Mod | Round | RoundUp | RoundDown | Trunc | Abs | Sign | Sqrt | Power
            | Exp | Ln => Some(Takes::Number),
            EndOfMonth | MonthsLater => Some(Takes::Strict),
            Not => Some(Takes::Truth),
            _ if self.is_worded() => Some(Takes::Any),
            Days | DateDif => Some(Takes::Any),
            Day | Month | IsNumber | IsBlank | IsError | IsErr | IsText | IsNa | Na | True | False => Some(Takes::Any),
            _ => None,
        }
    }
}
fn truth(value: bool) -> Scalar {
    Scalar::Truth(value)
}
fn is_failure(value: Scalar) -> bool {
    matches!(value, Scalar::Failure(_))
}
fn sign_of(n: f64) -> f64 {
    if n > 0.0 {
        1.0
    } else if n < 0.0 {
        -1.0
    } else {
        n
    }
}

impl Engine {
    pub fn at_once(&mut self, frame: &Frame, function: Function, inputs: &[u32], arrays: bool) -> Found<Value> {
        match function.simple().filter(|_| inputs.len() < 5) {
            Some(takes) => self.simple(frame, function, takes, inputs, arrays),
            None => Err(Stop::Many),
        }
    }
    pub fn work_function(&mut self, frame: &Frame, function: Function, inputs: &[u32], arrays: bool) -> Found<Value> {
        if let Some(spec) = function.spec() {
            return self.general(frame, function, spec, inputs);
        }
        match function {
            Function::If => self.chosen(frame, inputs, arrays),
            Function::IfError | Function::IfNa => self.instead(frame, function, inputs),
            Function::Choose => {
                let which = self.eval(frame, inputs[0])?;
                let which = self.one(frame, &which)?;
                let which = self.number(which)?;
                if which < 1.0 || which >= inputs.len() as f64 {
                    return Err(Stop::Fail(Failure::Value));
                }
                self.eval(frame, inputs[which.trunc() as usize])
            }
            Function::Switch => self.switch(frame, inputs),
            Function::Ifs => {
                for pair in inputs.chunks(2) {
                    let test = self.eval(frame, pair[0])?;
                    let test = self.one(frame, &test)?;
                    if self.truth(test)? {
                        return self.eval(frame, pair[1]);
                    }
                }
                Err(Stop::Fail(Failure::Missing))
            }
            Function::WorkDay | Function::NetworkDays => self.workdays(frame, function, inputs),
            Function::XLookup | Function::XMatch => self.searched(frame, function, inputs),
            Function::Index | Function::Match | Function::VLookup | Function::HLookup => {
                self.found(frame, function, inputs)
            }
            Function::SumIf
            | Function::SumIfs
            | Function::CountIf
            | Function::CountIfs
            | Function::AverageIf
            | Function::AverageIfs
            | Function::MaxIfs
            | Function::MinIfs => self.where_fits(frame, function, inputs),
            Function::Row | Function::Column | Function::Rows | Function::Columns => {
                self.place(frame, function, inputs)
            }
            Function::N => {
                let value = self.eval(frame, inputs[0])?;
                let in_number = |value: Scalar| match value {
                    Scalar::Number(_) | Scalar::Failure(_) => value,
                    Scalar::Truth(true) => Scalar::Number(1.0),
                    _ => Scalar::Number(0.0),
                };
                Ok(match &value {
                    Value::Range(range) => Value::One(in_number(self.read(range, 0, 0)?)),
                    Value::Block(_) if !arrays => return Err(Stop::Later),
                    Value::Block(block) => {
                        self.spend(block.values.len() as u32)?;
                        let values = block.values.iter().copied().map(in_number).collect();
                        Value::block(block.rows, block.columns, values)
                    }
                    other => Value::One(in_number(self.one(frame, other)?)),
                })
            }
            _ => {
                let mut values = Vec::with_capacity(inputs.len());
                for &input in inputs {
                    values.push(self.eval(frame, input)?);
                }
                self.total(frame, function, &values).map(Value::One)
            }
        }
    }
    fn simple(
        &mut self,
        frame: &Frame,
        function: Function,
        takes: Takes,
        inputs: &[u32],
        arrays: bool,
    ) -> Found<Value> {
        let mut given = [Scalar::Null; 4];
        let mut blocks: Option<Vec<Rc<Block>>> = None;
        for (at, &input) in inputs.iter().enumerate() {
            let value = self.eval(frame, input)?;
            if takes == Takes::Strict && value.many() && matches!(value, Value::Range(_)) {
                if blocks.is_none() {
                    self.all_ready(function, takes, &given[..at])?;
                }
                return Err(Stop::Fail(Failure::Value));
            }
            if matches!(function, Function::TextBefore | Function::TextAfter)
                && (at > 2 || at == 1 && value.many() || matches!(value, Value::LeftOut))
            {
                return Err(Stop::Many);
            }
            if function.is_worded() && matches!(value, Value::LeftOut) {
                return Err(Stop::Later);
            }
            if arrays && value.many() {
                if blocks.is_none() {
                    self.all_ready(function, takes, &given[..at])?;
                }
                blocks.get_or_insert_default().push(self.block(frame, &value)?);
                continue;
            }
            let one = self.one(frame, &value)?;
            if let Some(blocks) = &mut blocks {
                blocks.push(Rc::new(Block { rows: 1, columns: 1, values: vec![one] }));
                continue;
            }
            given[at] = one;
        }
        let Some(blocks) = blocks else {
            return self.worked(function, takes, &given[..inputs.len()]).map(Value::One);
        };
        let first = inputs.len() - blocks.len();
        let name = if first == 0 { 100 + function as u32 } else { 0 };
        self.spread(name, &blocks, |engine, values| {
            let mut all = given;
            all[first..first + values.len()].copy_from_slice(values);
            engine.worked(function, takes, &all[..inputs.len()])
        })
    }
    fn all_ready(&mut self, function: Function, takes: Takes, given: &[Scalar]) -> Found<()> {
        for (at, &value) in given.iter().enumerate() {
            if at == 1 && matches!(function, Function::TextBefore | Function::TextAfter) {
                continue;
            }
            let is_text = function.is_worded() && (at == 0 || function == Function::Substitute && at < 3);
            if is_text {
                self.text(value)?;
            } else if takes == Takes::Strict && matches!(value, Scalar::Truth(_)) {
                return Err(Stop::Fail(Failure::Value));
            } else {
                self.number(value)?;
            }
        }
        Ok(())
    }
    fn worked(&mut self, function: Function, takes: Takes, given: &[Scalar]) -> Found<Scalar> {
        let mut n = [0.0; 4];
        if matches!(takes, Takes::Number | Takes::Strict) {
            for (into, &value) in n.iter_mut().zip(given) {
                if takes == Takes::Strict && matches!(value, Scalar::Truth(_)) {
                    return Err(Stop::Fail(Failure::Value));
                }
                *into = self.number(value)?;
            }
        }
        if function.is_worded() {
            return self.worded(function, given);
        }
        if matches!(function, Function::Days | Function::DateDif) {
            let (a, b) = (self.number(given[0])?, self.number(given[1])?);
            if function == Function::Days {
                return Ok(Scalar::Number(self.day(a)?.serial - self.day(b)?.serial));
            }
            if let Scalar::Failure(failure) = given[2] {
                return Err(Stop::Fail(failure));
            }
            let (from, to) = (self.day(a)?, self.day(b)?);
            return self.apart(&from, &to, given[2]);
        }
        let first = given.first().copied().unwrap_or(Scalar::Null);
        let fail = |failure: Failure| Err(Stop::Fail(failure));
        Ok(match function {
            Function::Not => truth(!self.truth(first)?),
            Function::IsNumber => truth(matches!(first, Scalar::Number(_))),
            Function::IsText => truth(matches!(first, Scalar::Text(_))),
            Function::IsBlank => truth(first == Scalar::Null),
            Function::IsError => truth(is_failure(first)),
            Function::IsNa => truth(first == Scalar::Failure(Failure::Missing)),
            Function::IsErr => truth(is_failure(first) && first != Scalar::Failure(Failure::Missing)),
            Function::Na => Scalar::Failure(Failure::Missing),
            Function::True => truth(true),
            Function::False => truth(false),
            Function::Day | Function::Month => {
                if let Scalar::Text(_) = first {
                    return Err(Stop::Later);
                }
                let serial = self.number(first)?;
                let day = self.day(serial)?;
                Scalar::Number(if function == Function::Day { day.day } else { day.month } as f64)
            }
            _ => Scalar::Number(match function {
                Function::Year => self.day(n[0])?.year as f64,
                Function::Date => {
                    let year = n[0].trunc();
                    let full = if year < 1900.0 { year + 1900.0 } else { year };
                    if year < 0.0 || full > 9999.0 || n[1].abs() > FARTHEST || n[2] < -FARTHEST - 1.0 {
                        return fail(Failure::Number);
                    }
                    serial_for(full as i64, n[1].trunc() as i64, n[2].min(FARTHEST))
                        .ok_or(Stop::Fail(Failure::Number))?
                }
                Function::EndOfMonth | Function::MonthsLater => {
                    let day = self.day(n[0])?;
                    let on = if function == Function::EndOfMonth { None } else { Some(day.day) };
                    months_later(&day, n[1].trunc(), on).map_err(Stop::Fail)?
                }
                Function::Weekday => {
                    let day = self.day(n[0])?;
                    let kind = if given.len() < 2 { 1 } else { n[1].trunc() as i64 };
                    let since = |first: i64| (day.serial as i64 - 1 - first).rem_euclid(7) as f64;
                    match kind {
                        1 | 17 => since(0) + 1.0,
                        2 | 11 => since(1) + 1.0,
                        3 => since(1),
                        12..=16 => since(kind - 10) + 1.0,
                        _ => return fail(Failure::Number),
                    }
                }
                Function::Int => rounded15(n[0], f64::floor),
                Function::Mod => return self.rest(n[0], n[1]),
                Function::Round => round_to(n[0], n[1], round_half),
                Function::RoundUp => round_to(n[0], n[1], f64::ceil),
                Function::RoundDown | Function::Trunc => round_to(n[0], n[1], f64::floor),
                Function::Abs => n[0].abs(),
                Function::Sign => sign_of(n[0]),
                Function::Sqrt if n[0] < 0.0 => return fail(Failure::Number),
                Function::Sqrt => n[0].sqrt(),
                Function::Ln if n[0] <= 0.0 => return fail(Failure::Number),
                Function::Ln => logarithm(n[0]),
                Function::Exp => exponent(n[0]),
                Function::Power => raised(n[0], n[1]).map_err(Stop::Fail)?,
                _ => return Err(Stop::Later),
            }),
        })
    }
    fn rest(&self, x: f64, by: f64) -> Found<Scalar> {
        if by == 0.0 {
            return Err(Stop::Fail(Failure::Zero));
        }
        let times = (x / by).abs();
        if times >= 1_125_899_906_842_624.0 {
            return Err(Stop::Fail(Failure::Number));
        }
        if times >= 1_125_900_000_000.0 {
            return Err(Stop::Later);
        }
        let rest = x % by;
        Ok(Scalar::Number(if rest == 0.0 {
            0.0
        } else if (rest < 0.0) == (by < 0.0) {
            rest
        } else {
            rest + by
        }))
    }
    pub fn day(&self, serial: f64) -> Found<Day> {
        if self.date1904 {
            return Err(Stop::Later);
        }
        if serial < 0.0 {
            return Err(Stop::Fail(Failure::Number));
        }
        day_of(serial).map_err(Stop::Fail)
    }
    fn chosen(&mut self, frame: &Frame, inputs: &[u32], arrays: bool) -> Found<Value> {
        let test = self.eval(frame, inputs[0])?;
        if !arrays || !test.many() {
            let test = self.one(frame, &test)?;
            return match (self.truth(test)?, inputs.get(2)) {
                (true, _) => self.eval(frame, inputs[1]),
                (false, Some(&no)) => self.eval(frame, no),
                (false, None) => Ok(Value::One(truth(false))),
            };
        }
        let tests = self.block(frame, &test)?;
        let mut truths = Vec::with_capacity(tests.values.len());
        for &value in &tests.values {
            truths.push(match self.truth(value) {
                Ok(b) => truth(b),
                Err(Stop::Fail(failure)) => Scalar::Failure(failure),
                Err(stop) => return Err(stop),
            });
        }
        let blank = Rc::new(Block { rows: 1, columns: 1, values: vec![Scalar::Null] });
        let mut given = |wanted: bool, input: Option<&u32>| -> Found<Rc<Block>> {
            if !truths.contains(&truth(wanted)) {
                return Ok(blank.clone());
            }
            let Some(&input) = input else {
                return Ok(Rc::new(Block { rows: 1, columns: 1, values: vec![truth(false)] }));
            };
            let value = settled(self.eval(frame, input))?;
            self.block(frame, &value)
        };
        let (yes, no) = (given(true, inputs.get(1))?, given(false, inputs.get(2))?);
        let tests = Rc::new(Block { rows: tests.rows, columns: tests.columns, values: truths });
        let rows = tests.rows.max(yes.rows).max(no.rows);
        let columns = tests.columns.max(yes.columns).max(no.columns);
        let mut values = Vec::with_capacity((rows * columns) as usize);
        for row in 0..rows {
            for column in 0..columns {
                values.push(match pick(&tests, row, column) {
                    Scalar::Truth(true) => pick(&yes, row, column),
                    Scalar::Truth(false) => pick(&no, row, column),
                    other => other,
                });
            }
        }
        Ok(Value::Block(Rc::new(Block { rows, columns, values })))
    }
    fn instead(&mut self, frame: &Frame, function: Function, inputs: &[u32]) -> Found<Value> {
        let value = self.eval(frame, inputs[0])?;
        let one = self.one(frame, &value)?;
        let fails = match function {
            Function::IfError => is_failure(one),
            _ => one == Scalar::Failure(Failure::Missing),
        };
        if fails { self.eval(frame, inputs[1]) } else { Ok(Value::One(one)) }
    }
    fn switch(&mut self, frame: &Frame, inputs: &[u32]) -> Found<Value> {
        let wanted = self.eval(frame, inputs[0])?;
        let wanted = self.one(frame, &wanted)?;
        if is_failure(wanted) {
            return Ok(Value::One(wanted));
        }
        let choices = &inputs[1..];
        for pair in choices.chunks(2) {
            let [given, result] = pair else {
                return self.eval(frame, pair[0]);
            };
            let given = self.eval(frame, *given)?;
            if given.many() && !given.holds_one() {
                return Err(Stop::Later);
            }
            let given = self.one(frame, &given)?;
            if is_failure(given) {
                return Ok(Value::One(given));
            }
            if self.compare(wanted, given) == 0 {
                return self.eval(frame, *result);
            }
        }
        Err(Stop::Fail(Failure::Missing))
    }
    fn place(&mut self, frame: &Frame, function: Function, inputs: &[u32]) -> Found<Value> {
        let whole = |range: &Range| match function {
            Function::Rows => Some(range.rows()),
            Function::Columns => Some(range.columns()),
            Function::Row if range.rows() == 1 => Some(range.from_row),
            Function::Column if range.columns() == 1 => Some(range.from_column),
            _ => None,
        };
        let Some(&input) = inputs.first() else {
            return Ok(Value::number(if function == Function::Row { frame.row } else { frame.column } as f64));
        };
        match self.eval(frame, input)? {
            Value::Range(range) => whole(&range).map(|n| Value::number(n as f64)).ok_or(Stop::Later),
            Value::One(Scalar::Failure(failure)) => Err(Stop::Fail(failure)),
            Value::Block(block) if function == Function::Rows => Ok(Value::number(block.rows as f64)),
            Value::Block(block) if function == Function::Columns => Ok(Value::number(block.columns as f64)),
            Value::One(_) | Value::LeftOut if matches!(function, Function::Rows | Function::Columns) => {
                Ok(Value::number(1.0))
            }
            _ => Err(Stop::Later),
        }
    }
}
