use super::{as_number, numeric_result, Calculation, CalculationError, Expr, Value};
use anyhow::Result;

impl Calculation {
    pub(super) fn payment(&mut self, sheet: usize, args: &[Expr], depth: usize) -> Result<Value> {
        if !(3..=5).contains(&args.len()) {
            return Ok(Value::Error(CalculationError::Value));
        }
        let mut parameters = [0.0; 5];
        for (parameter, argument) in parameters.iter_mut().zip(args) {
            *parameter = match as_number(self.eval(sheet, argument, depth)?) {
                Ok(value) => value,
                Err(error) => return Ok(Value::Error(error)),
            };
        }
        let [rate, periods, present, future, timing] = parameters;
        if periods == 0.0 || rate <= -1.0 {
            return Ok(Value::Error(CalculationError::Num));
        }
        if rate == 0.0 {
            return Ok(numeric_result(-(present + future) / periods));
        }
        let exponent = periods * rate.ln_1p();
        let growth = exponent.exp();
        // exp_m1 avoids cancellation in the payment factor for small rates.
        let annuity = exponent.exp_m1() / rate;
        let timing = if timing == 0.0 { 1.0 } else { 1.0 + rate };
        Ok(numeric_result(-(present * growth + future) / (annuity * timing)))
    }
}
