// SPDX-License-Identifier: AGPL-3.0-only
// Additional terms under AGPL-3.0 section 7(b): see NOTICE.

use crate::value::Fault;

#[derive(Clone, Copy)]
pub(crate) enum Annuity {
    FutureValue,
    PresentValue,
    Payment,
    Periods,
}

impl Annuity {
    pub(crate) fn parameters(self) -> [&'static str; 5] {
        match self {
            Self::FutureValue => ["rate", "nper", "pmt", "pv", "due"],
            Self::PresentValue => ["rate", "nper", "pmt", "fv", "due"],
            Self::Payment => ["rate", "nper", "pv", "fv", "due"],
            Self::Periods => ["rate", "pmt", "pv", "fv", "due"],
        }
    }

    pub(crate) fn evaluate(
        self,
        rate: f64,
        second: f64,
        third: f64,
        fourth: f64,
        due: i16,
    ) -> Result<f64, Fault> {
        if rate <= -1.0 || !matches!(due, 0 | 1) {
            return Err((5, "Invalid annuity rate or payment timing"));
        }
        let factor = 1.0 + rate * f64::from(due);
        let result = match self {
            Self::FutureValue => {
                let (periods, payment, present) = (second, third, fourth);
                let exponent = periods * rate.ln_1p();
                -(present * exponent.exp()
                    + payment * factor * annuity_factor(rate, periods, exponent))
            }
            Self::PresentValue => {
                let (periods, payment, future) = (second, third, fourth);
                let exponent = -periods * rate.ln_1p();
                -(future * exponent.exp()
                    + payment * factor * annuity_factor(-rate, periods, exponent))
            }
            Self::Payment => {
                let (periods, present, future) = (second, third, fourth);
                if periods == 0.0 {
                    return Err((5, "The number of payment periods must be nonzero"));
                }
                let exponent = periods * rate.ln_1p();
                // Discount when growth is large to avoid an infinite intermediate.
                if exponent > 0.0 {
                    -(present + future * (-exponent).exp())
                        / (factor * annuity_factor(-rate, periods, -exponent))
                } else {
                    -(present * exponent.exp() + future)
                        / (factor * annuity_factor(rate, periods, exponent))
                }
            }
            Self::Periods => {
                let (payment, present, future) = (second, third, fourth);
                let denominator = payment * factor + rate * present;
                let change = -(present + future) / denominator;
                if denominator == 0.0 || rate * change <= -1.0 {
                    return Err((5, "Annuity has no finite number of payments"));
                }
                if rate == 0.0 {
                    change
                } else {
                    (rate * change).ln_1p() / rate.ln_1p()
                }
            }
        };
        if result.is_finite() {
            Ok(result)
        } else {
            Err((6, "Annuity result overflow"))
        }
    }
}

fn annuity_factor(rate: f64, periods: f64, exponent: f64) -> f64 {
    if rate == 0.0 {
        periods
    } else {
        exponent.exp_m1() / rate
    }
}
