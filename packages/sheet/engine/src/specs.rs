use crate::engine::Engine;
use crate::functions::Function;
use crate::inputs::{Kind, Slot, Spec, skip, take};

use Kind::{Array, Arrays, Lambda, Later, Number, Range, Strict, Text, Truth, Value, Values};

macro_rules! spec {
    ($gives_list:literal $work:ident $($slot:expr),*) => {{
        static SPEC: Spec = Spec { takes: &[$($slot),*], gives_list: $gives_list, work: Engine::$work };
        Some(&SPEC)
    }};
}
const AMOUNT: Slot = skip(Number);

impl Function {
    pub fn spec(self) -> Option<&'static Spec> {
        match self {
            Function::Map => spec!(true mapped take(Values)),
            Function::Reduce | Function::Scan => {
                spec!(true mapped take(Values), take(Values), take(Lambda))
            }
            Function::ByRow | Function::ByColumn => spec!(true mapped take(Values), take(Lambda)),
            Function::MakeArray => spec!(true mapped take(Number), take(Number), take(Lambda)),
            Function::GroupBy => spec!(
                true grouped_by take(Array), take(Array), take(Lambda), AMOUNT, AMOUNT, skip(Arrays), skip(Arrays), AMOUNT
            ),
            Function::Sequence => spec!(true reshaped AMOUNT, AMOUNT, AMOUNT, AMOUNT),
            Function::Filter => spec!(true reshaped take(Array), take(Array), take(Later)),
            Function::StackDown | Function::StackAcross | Function::Transpose => {
                spec!(true reshaped take(Array))
            }
            Function::Drop | Function::Take => spec!(true reshaped take(Arrays), AMOUNT, AMOUNT),
            Function::ToColumn | Function::ToRow => {
                spec!(true reshaped take(Array), AMOUNT, take(Truth))
            }
            Function::ChooseColumns | Function::ChooseRows | Function::SortBy => {
                spec!(true reshaped take(Array), take(Array))
            }
            Function::Unique => spec!(true reshaped take(Array), take(Truth), take(Truth)),
            Function::Sort => {
                spec!(true reshaped take(Array), skip(Array), skip(Array), take(Truth))
            }
            Function::Expand => spec!(true reshaped take(Array), AMOUNT, AMOUNT, skip(Value)),
            Function::WrapRows | Function::WrapColumns => {
                spec!(true reshaped take(Array), take(Number), skip(Value))
            }
            Function::TrimRange => spec!(false reshaped take(Arrays), AMOUNT, AMOUNT),
            Function::TextBefore | Function::TextAfter => {
                spec!(false phrased take(Text), take(Arrays), AMOUNT, take(Truth), take(Truth), take(Later))
            }
            Function::TextSplit => {
                spec!(true phrased take(Text), skip(Arrays), skip(Arrays), take(Truth), take(Truth), skip(Value))
            }
            Function::TextJoin => spec!(false phrased take(Arrays), skip(Truth), take(Arrays)),
            Function::Concat => spec!(false phrased take(Arrays)),
            Function::Find | Function::Search => spec!(false phrased take(Text), take(Text), take(Number)),
            Function::Upper | Function::Lower | Function::Proper => spec!(false phrased take(Text)),
            Function::Text => spec!(false phrased take(Value), take(Text)),
            Function::Repeat => spec!(false phrased take(Text), take(Number)),
            Function::Exact => spec!(false phrased take(Text), take(Text)),
            Function::YearFraction => spec!(false phrased take(Strict), take(Strict), take(Strict)),
            Function::Days360 => spec!(false phrased take(Number), take(Number), take(Truth)),
            Function::Pmt | Function::Pv | Function::Fv | Function::Nper => spec!(false paid_evenly take(Number)),
            Function::Ipmt | Function::Ppmt | Function::Rri => spec!(false paid_evenly take(Number)),
            Function::CumulativeInterest
            | Function::CumulativePrincipal
            | Function::Effect
            | Function::Nominal
            | Function::PeriodsToGrow => spec!(false paid_evenly take(Strict)),
            Function::Npv => spec!(false returned take(Number), take(Values)),
            Function::Irr => spec!(false returned take(Values), take(Number)),
            Function::Mirr => spec!(false returned take(Values), take(Number), take(Number)),
            Function::Rate => spec!(false returned take(Number)),
            Function::Xnpv => spec!(false returned take(Strict), take(Array), take(Array)),
            Function::Xirr => spec!(false returned take(Array), take(Array), skip(Strict)),
            Function::StraightLine | Function::SumOfYears | Function::DoubleDecline | Function::FixedDecline => {
                spec!(false written_off take(Number))
            }
            Function::VariableDecline => spec!(
                false written_off take(Number), take(Number), take(Number), take(Number), take(Number), take(Number),
                take(Truth)
            ),
            Function::Median
            | Function::Deviation
            | Function::PopulationDeviation
            | Function::Variance
            | Function::PopulationVariance
            | Function::DeviationA
            | Function::PopulationDeviationA
            | Function::VarianceA
            | Function::PopulationVarianceA
            | Function::SumOfSquares
            | Function::MaxA
            | Function::MinA
            | Function::AverageA
            | Function::GeometricMean
            | Function::HarmonicMean => spec!(false sampled take(Values)),
            Function::Rank | Function::RankAverage => {
                spec!(false ranked take(Number), take(Values), take(Number))
            }
            Function::Percentile
            | Function::PercentileExclusive
            | Function::Quartile
            | Function::QuartileExclusive
            | Function::Large
            | Function::Small
            | Function::PercentRank
            | Function::PercentRankInclusive
            | Function::PercentRankExclusive => spec!(false ranked take(Values), take(Number)),
            Function::Forecast => spec!(false related take(Number), take(Array), take(Array)),
            Function::Correlation
            | Function::Pearson
            | Function::Covariance
            | Function::SampleCovariance
            | Function::Determination
            | Function::Slope
            | Function::Intercept
            | Function::StandardError => spec!(false related take(Array), take(Array)),
            Function::Sin
            | Function::Cos
            | Function::Tan
            | Function::Asin
            | Function::Acos
            | Function::Atan
            | Function::Atan2
            | Function::Sinh
            | Function::Cosh
            | Function::Tanh
            | Function::Radians
            | Function::Degrees
            | Function::Pi
            | Function::Log10
            | Function::Ceiling
            | Function::Floor
            | Function::ToMultiple
            | Function::Even
            | Function::Odd
            | Function::Factorial => spec!(false figured take(Number)),
            Function::Quotient => spec!(false figured take(Strict)),
            Function::Log => spec!(false figured take(Number), AMOUNT),
            Function::CeilingMath | Function::FloorMath => {
                spec!(false figured take(Number), AMOUNT, take(Number))
            }
            Function::IsOmitted => spec!(false phrased take(Values)),
            Function::IsLogical => spec!(false phrased take(Value)),
            _ => None,
        }
    }
    pub fn takes(self, at: usize) -> Kind {
        if let Some(spec) = self.spec() {
            return spec.slot(at).kind;
        }
        match self {
            Function::If if at == 0 => Truth,
            Function::If => Later,
            Function::IfError | Function::IfNa | Function::Switch if at == 0 => Value,
            Function::Choose if at == 0 => Number,
            Function::IfError | Function::IfNa | Function::Switch | Function::Choose => Later,
            Function::Ifs => {
                if at.is_multiple_of(2) {
                    Value
                } else {
                    Later
                }
            }
            Function::SumProduct => Array,
            Function::SumIf | Function::AverageIf if at != 1 => Range,
            Function::SumIfs | Function::AverageIfs | Function::MaxIfs | Function::MinIfs if at == 0 || at % 2 == 1 => {
                Range
            }
            Function::CountIf | Function::CountIfs if at.is_multiple_of(2) => Range,
            Function::Row | Function::Column => Range,
            Function::Rows | Function::Columns => Arrays,
            Function::Index if at == 0 => Arrays,
            Function::Match | Function::VLookup | Function::HLookup if at == 1 => Values,
            Function::XLookup | Function::XMatch if at == 1 => Arrays,
            Function::XLookup if at == 2 => Arrays,
            Function::XLookup if at == 3 => Later,
            Function::VLookup | Function::HLookup if at == 3 => Truth,
            Function::Index | Function::Match | Function::VLookup | Function::HLookup if at > 0 => Number,
            Function::XLookup | Function::XMatch if at > 0 => Number,
            Function::WorkDay | Function::NetworkDays => {
                if at < 2 {
                    Strict
                } else {
                    Values
                }
            }
            Function::And
            | Function::Or
            | Function::Sum
            | Function::Max
            | Function::Min
            | Function::Average
            | Function::Count
            | Function::CountA
            | Function::Product
            | Function::N => Values,
            _ => Value,
        }
    }
    pub fn takes_array(self, at: usize) -> bool {
        matches!(self.takes(at), Array | Arrays)
    }
    pub fn makes_lists(self) -> bool {
        self == Function::TrimRange || self.gives_list() && self.spec().is_some()
    }
    pub fn cuts_lists(self) -> bool {
        matches!(self, Function::Take | Function::Drop)
    }
    pub fn gives_list(self) -> bool {
        matches!(self, Function::XLookup | Function::Row | Function::Column)
            || self.spec().is_some_and(|spec| spec.gives_list)
    }
    pub fn repeats(self) -> bool {
        use Function::{ByColumn, ByRow, MakeArray, Map, Reduce, Scan};
        matches!(self, Map | Reduce | Scan | ByRow | ByColumn | MakeArray)
    }
    pub fn goes_apart(self) -> bool {
        self.spec().is_some_and(|spec| spec.takes.iter().any(|slot| slot.kind.is_one()))
            || matches!(
                self,
                Function::IfError
                    | Function::IfNa
                    | Function::Choose
                    | Function::Switch
                    | Function::Ifs
                    | Function::Index
                    | Function::Match
                    | Function::VLookup
                    | Function::HLookup
                    | Function::XLookup
                    | Function::XMatch
                    | Function::SumIf
                    | Function::SumIfs
                    | Function::AverageIfs
                    | Function::AverageIf
                    | Function::MaxIfs
                    | Function::MinIfs
                    | Function::CountIf
                    | Function::CountIfs
                    | Function::WorkDay
                    | Function::NetworkDays
            )
    }
}
