// SPDX-License-Identifier: AGPL-3.0-only

use ibis_calc::functions::table::{FunctionInfo, function_info};

#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) enum ResultKind {
    Double,
    String,
    Boolean,
    Array,
    Variant,
}

// Types declared by the Excel type library. They can differ from
// IDispatch results, so do not coerce calculator values using this table.
impl ResultKind {
    pub(crate) const fn value_type(self) -> i16 {
        match self {
            Self::Double => 5,
            Self::String => 8,
            Self::Boolean => 11,
            Self::Array | Self::Variant => 12,
        }
    }

    pub(crate) const fn label(self) -> &'static str {
        match self {
            Self::Double => "Double",
            Self::String => "String",
            Self::Boolean => "Boolean",
            Self::Array | Self::Variant => "Variant",
        }
    }
}

pub(super) fn automation_max_arity(info: &FunctionInfo) -> usize {
    // Excel exposes seven Automation parameters for the worksheet's eight-argument formula.
    if info.name == "ACCRINT" {
        7
    } else {
        usize::from(info.max_args).min(super::RANGE_COMBINATION_PARAMETERS.len())
    }
}

pub(crate) fn method_signature(formula: &str, result: ResultKind) -> Option<String> {
    let info = function_info(formula)?;
    let maximum = automation_max_arity(info);
    let shown = maximum.min(7);
    let mut arguments = (1..=shown)
        .map(|index| {
            if index <= usize::from(info.min_args) {
                format!("Arg{index}")
            } else {
                format!("[Arg{index}]")
            }
        })
        .collect::<Vec<_>>();
    if maximum > shown {
        arguments.push("…".into());
    }
    Some(format!("({}) As {}", arguments.join(", "), result.label()))
}

/// Additional methods exposed by Excel.WorksheetFunction and implemented by the calculator.
/// The VBA name and worksheet formula name differ for methods such as Norm_S_Dist.
pub(crate) const METHODS: &[(&str, &str, ResultKind)] = &[
    ("Acos", "ACOS", ResultKind::Double),
    ("Acosh", "ACOSH", ResultKind::Double),
    ("Acot", "ACOT", ResultKind::Double),
    ("Acoth", "ACOTH", ResultKind::Double),
    ("AmorDegrc", "AMORDEGRC", ResultKind::Double),
    ("AmorLinc", "AMORLINC", ResultKind::Double),
    ("And", "AND", ResultKind::Boolean),
    ("Arabic", "ARABIC", ResultKind::Double),
    ("Asc", "ASC", ResultKind::String),
    ("Asin", "ASIN", ResultKind::Double),
    ("Asinh", "ASINH", ResultKind::Double),
    ("Atan2", "ATAN2", ResultKind::Double),
    ("Atanh", "ATANH", ResultKind::Double),
    ("AveDev", "AVEDEV", ResultKind::Double),
    ("BahtText", "BAHTTEXT", ResultKind::String),
    ("BesselI", "BESSELI", ResultKind::Double),
    ("BesselJ", "BESSELJ", ResultKind::Double),
    ("BesselK", "BESSELK", ResultKind::Double),
    ("BesselY", "BESSELY", ResultKind::Double),
    ("Beta_Dist", "BETA.DIST", ResultKind::Double),
    ("Beta_Inv", "BETA.INV", ResultKind::Double),
    ("BetaDist", "BETADIST", ResultKind::Double),
    ("BetaInv", "BETAINV", ResultKind::Double),
    ("Bin2Dec", "BIN2DEC", ResultKind::String),
    ("Bin2Hex", "BIN2HEX", ResultKind::String),
    ("Bin2Oct", "BIN2OCT", ResultKind::String),
    ("Binom_Dist", "BINOM.DIST", ResultKind::Double),
    ("Binom_Dist_Range", "BINOM.DIST.RANGE", ResultKind::Double),
    ("Binom_Inv", "BINOM.INV", ResultKind::Double),
    ("BinomDist", "BINOMDIST", ResultKind::Double),
    ("BitAnd", "BITAND", ResultKind::Double),
    ("BitLShift", "BITLSHIFT", ResultKind::Double),
    ("BitOr", "BITOR", ResultKind::Double),
    ("BitRShift", "BITRSHIFT", ResultKind::Double),
    ("BitXor", "BITXOR", ResultKind::Double),
    ("Ceiling", "CEILING", ResultKind::Double),
    ("Ceiling_Math", "CEILING.MATH", ResultKind::Double),
    ("Ceiling_Precise", "CEILING.PRECISE", ResultKind::Double),
    ("ChiDist", "CHIDIST", ResultKind::Double),
    ("ChiInv", "CHIINV", ResultKind::Double),
    ("ChiSq_Dist", "CHISQ.DIST", ResultKind::Double),
    ("ChiSq_Dist_RT", "CHISQ.DIST.RT", ResultKind::Double),
    ("ChiSq_Inv", "CHISQ.INV", ResultKind::Double),
    ("ChiSq_Inv_RT", "CHISQ.INV.RT", ResultKind::Double),
    ("ChiSq_Test", "CHISQ.TEST", ResultKind::Double),
    ("ChiTest", "CHITEST", ResultKind::Double),
    ("Choose", "CHOOSE", ResultKind::Variant),
    ("Combin", "COMBIN", ResultKind::Double),
    ("Combina", "COMBINA", ResultKind::Double),
    ("Concat", "CONCAT", ResultKind::String),
    ("Complex", "COMPLEX", ResultKind::String),
    ("Confidence", "CONFIDENCE", ResultKind::Double),
    ("Confidence_Norm", "CONFIDENCE.NORM", ResultKind::Double),
    ("Confidence_T", "CONFIDENCE.T", ResultKind::Double),
    ("Correl", "CORREL", ResultKind::Double),
    ("Cosh", "COSH", ResultKind::Double),
    ("Cot", "COT", ResultKind::Double),
    ("Coth", "COTH", ResultKind::Double),
    ("Covar", "COVAR", ResultKind::Double),
    ("Covariance_P", "COVARIANCE.P", ResultKind::Double),
    ("Covariance_S", "COVARIANCE.S", ResultKind::Double),
    ("CritBinom", "CRITBINOM", ResultKind::Double),
    ("Csc", "CSC", ResultKind::Double),
    ("Csch", "CSCH", ResultKind::Double),
    ("CumIPmt", "CUMIPMT", ResultKind::Double),
    ("CumPrinc", "CUMPRINC", ResultKind::Double),
    ("DAverage", "DAVERAGE", ResultKind::Double),
    ("Days360", "DAYS360", ResultKind::Double),
    ("Db", "DB", ResultKind::Double),
    ("Dbcs", "DBCS", ResultKind::String),
    ("DCount", "DCOUNT", ResultKind::Double),
    ("DCountA", "DCOUNTA", ResultKind::Double),
    ("Ddb", "DDB", ResultKind::Double),
    ("DGet", "DGET", ResultKind::Variant),
    ("Dec2Bin", "DEC2BIN", ResultKind::String),
    ("Dec2Hex", "DEC2HEX", ResultKind::String),
    ("Dec2Oct", "DEC2OCT", ResultKind::String),
    ("Degrees", "DEGREES", ResultKind::Double),
    ("Delta", "DELTA", ResultKind::Double),
    ("DevSq", "DEVSQ", ResultKind::Double),
    ("DMax", "DMAX", ResultKind::Double),
    ("DMin", "DMIN", ResultKind::Double),
    ("Dollar", "DOLLAR", ResultKind::String),
    ("DollarDe", "DOLLARDE", ResultKind::Double),
    ("DollarFr", "DOLLARFR", ResultKind::Double),
    ("DProduct", "DPRODUCT", ResultKind::Double),
    ("DStDev", "DSTDEV", ResultKind::Double),
    ("DStDevP", "DSTDEVP", ResultKind::Double),
    ("DSum", "DSUM", ResultKind::Double),
    ("DVar", "DVAR", ResultKind::Double),
    ("DVarP", "DVARP", ResultKind::Double),
    ("Effect", "EFFECT", ResultKind::Double),
    ("EncodeUrl", "ENCODEURL", ResultKind::Variant),
    ("Erf", "ERF", ResultKind::Double),
    ("Erf_Precise", "ERF.PRECISE", ResultKind::Double),
    ("ErfC", "ERFC", ResultKind::Double),
    ("ErfC_Precise", "ERFC.PRECISE", ResultKind::Double),
    ("Even", "EVEN", ResultKind::Double),
    ("Expon_Dist", "EXPON.DIST", ResultKind::Double),
    ("ExponDist", "EXPONDIST", ResultKind::Double),
    ("F_Dist", "F.DIST", ResultKind::Double),
    ("F_Dist_RT", "F.DIST.RT", ResultKind::Double),
    ("F_Inv", "F.INV", ResultKind::Double),
    ("F_Inv_RT", "F.INV.RT", ResultKind::Double),
    ("F_Test", "F.TEST", ResultKind::Double),
    ("Fact", "FACT", ResultKind::Double),
    ("FactDouble", "FACTDOUBLE", ResultKind::Double),
    ("FDist", "FDIST", ResultKind::Double),
    ("FInv", "FINV", ResultKind::Double),
    ("FilterXML", "FILTERXML", ResultKind::Variant),
    ("FindB", "FINDB", ResultKind::Double),
    ("Fisher", "FISHER", ResultKind::Double),
    ("FisherInv", "FISHERINV", ResultKind::Double),
    ("Fixed", "FIXED", ResultKind::String),
    ("Floor", "FLOOR", ResultKind::Double),
    ("Floor_Math", "FLOOR.MATH", ResultKind::Double),
    ("Floor_Precise", "FLOOR.PRECISE", ResultKind::Double),
    ("Forecast", "FORECAST", ResultKind::Double),
    ("Forecast_ETS", "FORECAST.ETS", ResultKind::Double),
    ("Forecast_ETS_ConfInt", "FORECAST.ETS.CONFINT", ResultKind::Double),
    ("Forecast_ETS_Seasonality", "FORECAST.ETS.SEASONALITY", ResultKind::Double),
    ("Forecast_ETS_STAT", "FORECAST.ETS.STAT", ResultKind::Double),
    ("Forecast_Linear", "FORECAST.LINEAR", ResultKind::Double),
    ("Frequency", "FREQUENCY", ResultKind::Array),
    ("FTest", "FTEST", ResultKind::Double),
    ("Fv", "FV", ResultKind::Double),
    ("FVSchedule", "FVSCHEDULE", ResultKind::Double),
    ("Gamma", "GAMMA", ResultKind::Double),
    ("Gamma_Dist", "GAMMA.DIST", ResultKind::Double),
    ("Gamma_Inv", "GAMMA.INV", ResultKind::Double),
    ("GammaDist", "GAMMADIST", ResultKind::Double),
    ("GammaInv", "GAMMAINV", ResultKind::Double),
    ("GammaLn", "GAMMALN", ResultKind::Double),
    ("GammaLn_Precise", "GAMMALN.PRECISE", ResultKind::Double),
    ("Gauss", "GAUSS", ResultKind::Double),
    ("Gcd", "GCD", ResultKind::Double),
    ("GeoMean", "GEOMEAN", ResultKind::Double),
    ("GeStep", "GESTEP", ResultKind::Double),
    ("Growth", "GROWTH", ResultKind::Array),
    ("HarMean", "HARMEAN", ResultKind::Double),
    ("Hex2Bin", "HEX2BIN", ResultKind::String),
    ("Hex2Dec", "HEX2DEC", ResultKind::String),
    ("Hex2Oct", "HEX2OCT", ResultKind::String),
    ("HypGeom_Dist", "HYPGEOM.DIST", ResultKind::Double),
    ("HypGeomDist", "HYPGEOMDIST", ResultKind::Double),
    ("IfError", "IFERROR", ResultKind::Variant),
    ("IfNa", "IFNA", ResultKind::Variant),
    ("ImAbs", "IMABS", ResultKind::String),
    ("Imaginary", "IMAGINARY", ResultKind::Double),
    ("ImArgument", "IMARGUMENT", ResultKind::String),
    ("ImConjugate", "IMCONJUGATE", ResultKind::String),
    ("ImCos", "IMCOS", ResultKind::String),
    ("ImCosh", "IMCOSH", ResultKind::String),
    ("ImCot", "IMCOT", ResultKind::String),
    ("ImCsc", "IMCSC", ResultKind::String),
    ("ImCsch", "IMCSCH", ResultKind::String),
    ("ImDiv", "IMDIV", ResultKind::String),
    ("ImExp", "IMEXP", ResultKind::String),
    ("ImLn", "IMLN", ResultKind::String),
    ("ImLog10", "IMLOG10", ResultKind::String),
    ("ImLog2", "IMLOG2", ResultKind::String),
    ("ImPower", "IMPOWER", ResultKind::String),
    ("ImProduct", "IMPRODUCT", ResultKind::String),
    ("ImReal", "IMREAL", ResultKind::Double),
    ("ImSec", "IMSEC", ResultKind::String),
    ("ImSech", "IMSECH", ResultKind::String),
    ("ImSin", "IMSIN", ResultKind::String),
    ("ImSinh", "IMSINH", ResultKind::String),
    ("ImSqrt", "IMSQRT", ResultKind::String),
    ("ImSub", "IMSUB", ResultKind::String),
    ("ImSum", "IMSUM", ResultKind::String),
    ("ImTan", "IMTAN", ResultKind::String),
    ("Intercept", "INTERCEPT", ResultKind::Double),
    ("IPmt", "IPMT", ResultKind::Double),
    ("Irr", "IRR", ResultKind::Double),
    ("ISPMT", "ISPMT", ResultKind::Double),
    ("IsEven", "ISEVEN", ResultKind::Boolean),
    ("IsOdd", "ISODD", ResultKind::Boolean),
    ("ISO_Ceiling", "ISO.CEILING", ResultKind::Double),
    ("IsoWeekNum", "ISOWEEKNUM", ResultKind::Double),
    ("Kurt", "KURT", ResultKind::Double),
    ("Lcm", "LCM", ResultKind::Double),
    ("LinEst", "LINEST", ResultKind::Array),
    ("LogEst", "LOGEST", ResultKind::Array),
    ("LogInv", "LOGINV", ResultKind::Double),
    ("Ln", "LN", ResultKind::Double),
    ("Log", "LOG", ResultKind::Double),
    ("Log10", "LOG10", ResultKind::Double),
    ("LogNorm_Dist", "LOGNORM.DIST", ResultKind::Double),
    ("LogNorm_Inv", "LOGNORM.INV", ResultKind::Double),
    ("LogNormDist", "LOGNORMDIST", ResultKind::Double),
    ("Mirr", "MIRR", ResultKind::Double),
    ("Mode", "MODE", ResultKind::Double),
    ("Mode_Mult", "MODE.MULT", ResultKind::Array),
    ("Mode_Sngl", "MODE.SNGL", ResultKind::Double),
    ("MultiNomial", "MULTINOMIAL", ResultKind::Double),
    ("NegBinom_Dist", "NEGBINOM.DIST", ResultKind::Double),
    ("NegBinomDist", "NEGBINOMDIST", ResultKind::Double),
    ("Nominal", "NOMINAL", ResultKind::Double),
    ("Norm_Dist", "NORM.DIST", ResultKind::Double),
    ("Norm_Inv", "NORM.INV", ResultKind::Double),
    ("Norm_S_Dist", "NORM.S.DIST", ResultKind::Double),
    ("Norm_S_Inv", "NORM.S.INV", ResultKind::Double),
    ("NormDist", "NORMDIST", ResultKind::Double),
    ("NormInv", "NORMINV", ResultKind::Double),
    ("NormSDist", "NORMSDIST", ResultKind::Double),
    ("NormSInv", "NORMSINV", ResultKind::Double),
    ("NPer", "NPER", ResultKind::Double),
    ("Npv", "NPV", ResultKind::Double),
    ("Oct2Bin", "OCT2BIN", ResultKind::String),
    ("Oct2Dec", "OCT2DEC", ResultKind::String),
    ("Oct2Hex", "OCT2HEX", ResultKind::String),
    ("Odd", "ODD", ResultKind::Double),
    ("Or", "OR", ResultKind::Boolean),
    ("PDuration", "PDURATION", ResultKind::Double),
    ("Pearson", "PEARSON", ResultKind::Double),
    ("Percentile", "PERCENTILE", ResultKind::Double),
    ("Percentile_Exc", "PERCENTILE.EXC", ResultKind::Double),
    ("Percentile_Inc", "PERCENTILE.INC", ResultKind::Double),
    ("PercentRank", "PERCENTRANK", ResultKind::Double),
    ("PercentRank_Exc", "PERCENTRANK.EXC", ResultKind::Double),
    ("PercentRank_Inc", "PERCENTRANK.INC", ResultKind::Double),
    ("Permut", "PERMUT", ResultKind::Double),
    ("Permutationa", "PERMUTATIONA", ResultKind::Double),
    ("Phonetic", "PHONETIC", ResultKind::String),
    ("Phi", "PHI", ResultKind::Double),
    ("Pi", "PI", ResultKind::Double),
    ("Pmt", "PMT", ResultKind::Double),
    ("Poisson", "POISSON", ResultKind::Double),
    ("Poisson_Dist", "POISSON.DIST", ResultKind::Double),
    ("Power", "POWER", ResultKind::Double),
    ("PPmt", "PPMT", ResultKind::Double),
    ("Prob", "PROB", ResultKind::Double),
    ("Pv", "PV", ResultKind::Double),
    ("Quartile", "QUARTILE", ResultKind::Double),
    ("Quartile_Exc", "QUARTILE.EXC", ResultKind::Double),
    ("Quartile_Inc", "QUARTILE.INC", ResultKind::Double),
    ("Radians", "RADIANS", ResultKind::Double),
    ("RandBetween", "RANDBETWEEN", ResultKind::Double),
    ("Rank", "RANK", ResultKind::Double),
    ("Rank_Avg", "RANK.AVG", ResultKind::Double),
    ("Rank_Eq", "RANK.EQ", ResultKind::Double),
    ("Rate", "RATE", ResultKind::Double),
    ("ReplaceB", "REPLACEB", ResultKind::String),
    ("Rri", "RRI", ResultKind::Double),
    ("RSq", "RSQ", ResultKind::Double),
    ("SearchB", "SEARCHB", ResultKind::Double),
    ("Sec", "SEC", ResultKind::Double),
    ("Sech", "SECH", ResultKind::Double),
    ("SeriesSum", "SERIESSUM", ResultKind::Double),
    ("Sinh", "SINH", ResultKind::Double),
    ("Skew", "SKEW", ResultKind::Double),
    ("Skew_p", "SKEW.P", ResultKind::Double),
    ("Sln", "SLN", ResultKind::Double),
    ("Slope", "SLOPE", ResultKind::Double),
    ("SqrtPi", "SQRTPI", ResultKind::Double),
    ("Standardize", "STANDARDIZE", ResultKind::Double),
    ("StEyx", "STEYX", ResultKind::Double),
    ("SumSq", "SUMSQ", ResultKind::Double),
    ("SumX2MY2", "SUMX2MY2", ResultKind::Double),
    ("SumX2PY2", "SUMX2PY2", ResultKind::Double),
    ("SumXMY2", "SUMXMY2", ResultKind::Double),
    ("Syd", "SYD", ResultKind::Double),
    ("T_Dist", "T.DIST", ResultKind::Double),
    ("T_Dist_2T", "T.DIST.2T", ResultKind::Double),
    ("T_Dist_RT", "T.DIST.RT", ResultKind::Double),
    ("T_Inv", "T.INV", ResultKind::Double),
    ("T_Inv_2T", "T.INV.2T", ResultKind::Double),
    ("TextJoin", "TEXTJOIN", ResultKind::String),
    ("T_Test", "T.TEST", ResultKind::Double),
    ("Tanh", "TANH", ResultKind::Double),
    ("TDist", "TDIST", ResultKind::Double),
    ("TInv", "TINV", ResultKind::Double),
    ("Trend", "TREND", ResultKind::Array),
    ("TrimMean", "TRIMMEAN", ResultKind::Double),
    ("TTest", "TTEST", ResultKind::Double),
    ("USDollar", "USDOLLAR", ResultKind::String),
    ("Vdb", "VDB", ResultKind::Double),
    ("Weekday", "WEEKDAY", ResultKind::Double),
    ("WeekNum", "WEEKNUM", ResultKind::Double),
    ("Weibull", "WEIBULL", ResultKind::Double),
    ("Weibull_Dist", "WEIBULL.DIST", ResultKind::Double),
    ("YearFrac", "YEARFRAC", ResultKind::Double),
    ("Xirr", "XIRR", ResultKind::Double),
    ("Xnpv", "XNPV", ResultKind::Double),
    ("Xor", "XOR", ResultKind::Boolean),
    ("Z_Test", "Z.TEST", ResultKind::Double),
    ("ZTest", "ZTEST", ResultKind::Double),
    ("AccrInt", "ACCRINT", ResultKind::Double),
    ("AccrIntM", "ACCRINTM", ResultKind::Double),
    ("CoupDayBs", "COUPDAYBS", ResultKind::Double),
    ("CoupDays", "COUPDAYS", ResultKind::Double),
    ("CoupDaysNc", "COUPDAYSNC", ResultKind::Double),
    ("CoupNcd", "COUPNCD", ResultKind::Double),
    ("CoupNum", "COUPNUM", ResultKind::Double),
    ("CoupPcd", "COUPPCD", ResultKind::Double),
    ("Disc", "DISC", ResultKind::Double),
    ("Duration", "DURATION", ResultKind::Double),
    ("IntRate", "INTRATE", ResultKind::Double),
    ("MDuration", "MDURATION", ResultKind::Double),
    ("OddFPrice", "ODDFPRICE", ResultKind::Double),
    ("OddFYield", "ODDFYIELD", ResultKind::Double),
    ("OddLPrice", "ODDLPRICE", ResultKind::Double),
    ("OddLYield", "ODDLYIELD", ResultKind::Double),
    ("Price", "PRICE", ResultKind::Double),
    ("PriceDisc", "PRICEDISC", ResultKind::Double),
    ("PriceMat", "PRICEMAT", ResultKind::Double),
    ("Received", "RECEIVED", ResultKind::Double),
    ("TBillEq", "TBILLEQ", ResultKind::Double),
    ("TBillPrice", "TBILLPRICE", ResultKind::Double),
    ("TBillYield", "TBILLYIELD", ResultKind::Double),
    ("Yield", "YIELD", ResultKind::Double),
    ("YieldDisc", "YIELDDISC", ResultKind::Double),
    ("YieldMat", "YIELDMAT", ResultKind::Double),
];

pub(super) fn method(member: &str) -> Option<(&'static str, ResultKind)> {
    METHODS.iter().find_map(|&(name, formula, result)| {
        name.eq_ignore_ascii_case(member)
            .then_some((formula, result))
    })
}

pub(super) fn function(formula: &str) -> Option<(&'static FunctionInfo, ResultKind)> {
    let (_, _, result) = METHODS.iter().find(|&&(_, name, _)| name == formula)?;
    Some((function_info(formula)?, *result))
}

pub(super) fn requires_database_range(formula: &str) -> bool {
    matches!(
        formula,
        "DAVERAGE"
            | "DCOUNT"
            | "DCOUNTA"
            | "DGET"
            | "DMAX"
            | "DMIN"
            | "DPRODUCT"
            | "DSTDEV"
            | "DSTDEVP"
            | "DSUM"
            | "DVAR"
            | "DVARP"
    )
}
