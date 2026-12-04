use super::{as_number, Calculation, Expr, Value, MAIN_NS};
use crate::independent_calc::CalculationError;
use anyhow::Result;
use roxmltree::Document;

#[derive(Clone, Copy, Default)]
pub(super) enum DateSystem {
    #[default]
    V1900,
    V1904,
}

impl DateSystem {
    pub(super) fn read(workbook: &Document<'_>) -> Self {
        let date_1904 = workbook
            .root_element()
            .children()
            .find(|node| node.has_tag_name((MAIN_NS, "workbookPr")))
            .and_then(|node| node.attribute("date1904"))
            .is_some_and(|value| value == "1" || value.eq_ignore_ascii_case("true"));
        if date_1904 {
            Self::V1904
        } else {
            Self::V1900
        }
    }

    fn serial(self, day: i64) -> i64 {
        match self {
            Self::V1900 => day - ordinal(1899, 12, 31) + i64::from(day >= ordinal(1900, 3, 1)),
            Self::V1904 => day - ordinal(1904, 1, 1),
        }
    }

    fn day(self, serial: f64) -> Option<i64> {
        if serial < 0.0 || serial.floor() > self.serial(ordinal(9999, 12, 31)) as f64 {
            return None;
        }
        let serial = serial.floor() as i64;
        Some(match self {
            Self::V1900 => ordinal(1899, 12, 31) + serial - i64::from(serial >= 60),
            Self::V1904 => ordinal(1904, 1, 1) + serial,
        })
    }

    fn from_date(self, year: f64, month: f64, day: f64) -> Option<i64> {
        let year = year.trunc() as i64;
        if !(0..=9999).contains(&year) {
            return None;
        }
        let year = if year < 1900 { year + 1900 } else { year };
        let month = (month.trunc() as i64).checked_sub(1)?;
        let year = year.checked_add(month.div_euclid(12))?;
        if !(1..=9999).contains(&year) {
            return None;
        }
        let day =
            ordinal(year, month.rem_euclid(12) + 1, 1).checked_add((day as i64).checked_sub(1)?)?;
        let first = match self {
            Self::V1900 => ordinal(1900, 1, 1),
            Self::V1904 => ordinal(1904, 1, 1),
        };
        (first..=ordinal(9999, 12, 31))
            .contains(&day)
            .then(|| self.serial(day))
    }
}

const SECONDS_IN_DAY: f64 = 86_400.0;
const MONTH_STARTS: [i64; 12] = [0, 31, 59, 90, 120, 151, 181, 212, 243, 273, 304, 334];

fn ordinal(year: i64, month: i64, day: i64) -> i64 {
    let past = year - 1;
    let leap = year % 4 == 0 && (year % 100 != 0 || year % 400 == 0);
    365 * past + past / 4 - past / 100
        + past / 400
        + MONTH_STARTS[(month - 1) as usize]
        + i64::from(leap && month > 2)
        + day
}

fn civil(day: i64) -> (i64, i64, i64) {
    let (mut low, mut high) = (1899, 10_000);
    while high - low > 1 {
        let mid = (low + high) / 2;
        if ordinal(mid, 1, 1) <= day {
            low = mid;
        } else {
            high = mid;
        }
    }
    let month = (1..=12)
        .rev()
        .find(|&month| ordinal(low, month, 1) <= day)
        .expect("day belongs to year");
    (low, month, day - ordinal(low, month, 1) + 1)
}

impl Calculation {
    pub(super) fn date_function(
        &mut self,
        sheet: usize,
        name: &str,
        args: &[&Expr; 3],
        depth: usize,
    ) -> Result<Value> {
        let mut numbers = [0.0; 3];
        for (out, arg) in numbers.iter_mut().zip(args) {
            match as_number(self.eval(sheet, arg, depth)?) {
                Ok(number) => *out = number,
                Err(error) => return Ok(Value::Error(error)),
            }
        }
        let [a, b, c] = numbers;
        let value = if name == "DATE" {
            self.date_system.from_date(a, b, c).map(|day| day as f64)
        } else {
            let seconds = a.trunc() * 3600.0 + b.trunc() * 60.0 + c.trunc();
            (seconds.is_finite() && seconds >= 0.0)
                .then(|| (seconds % SECONDS_IN_DAY) / SECONDS_IN_DAY)
        };
        Ok(value
            .map(Value::Number)
            .unwrap_or(Value::Error(CalculationError::Num)))
    }

    pub(super) fn date_part(&self, name: &str, value: Value) -> Value {
        let serial = match as_number(value) {
            Ok(serial) => serial,
            Err(error) => return Value::Error(error),
        };
        let Some(day) = self.date_system.day(serial) else {
            return Value::Error(CalculationError::Num);
        };
        let (year, month, day) = civil(day);
        Value::Number(match name {
            "YEAR" => year,
            "MONTH" => month,
            _ => day,
        } as f64)
    }

    pub(super) fn current_date(&mut self, time: bool) -> Result<Value> {
        let frame = self.reads.last_mut().expect("clock use in a formula");
        let serial = match frame.clock {
            Some(serial) => serial,
            None => {
                let serial = clock_serial(self.date_system)?;
                frame.clock = Some(serial);
                serial
            }
        };
        Ok(Value::Number(if time { serial } else { serial.floor() }))
    }
}

#[cfg(windows)]
fn clock_serial(system: DateSystem) -> Result<f64> {
    use anyhow::Context;
    use std::{ffi::c_void, io, mem::MaybeUninit, ptr};

    #[repr(C)]
    struct FileTime {
        low: u32,
        high: u32,
    }

    #[repr(C)]
    struct SystemTime {
        year: u16,
        month: u16,
        weekday: u16,
        day: u16,
        hour: u16,
        minute: u16,
        second: u16,
        millisecond: u16,
    }

    #[link(name = "kernel32")]
    extern "system" {
        fn GetSystemTimePreciseAsFileTime(file: *mut FileTime);
        fn FileTimeToSystemTime(file: *const FileTime, system: *mut SystemTime) -> i32;
        fn SystemTimeToTzSpecificLocalTimeEx(
            zone: *const c_void,
            utc: *const SystemTime,
            local: *mut SystemTime,
        ) -> i32;
    }

    let mut file = MaybeUninit::uninit();
    let mut utc = MaybeUninit::uninit();
    let mut local = MaybeUninit::uninit();
    // SAFETY: These structures match the Win32 ABI. Output is read only after a successful call.
    let (file, local) = unsafe {
        GetSystemTimePreciseAsFileTime(file.as_mut_ptr());
        let file = file.assume_init();
        if FileTimeToSystemTime(&file, utc.as_mut_ptr()) == 0
            || SystemTimeToTzSpecificLocalTimeEx(ptr::null(), utc.as_ptr(), local.as_mut_ptr()) == 0
        {
            return Err(io::Error::last_os_error()).context("read Windows local workbook clock");
        }
        (file, local.assume_init())
    };
    let day = ordinal(local.year.into(), local.month.into(), local.day.into());
    let seconds =
        i64::from(local.hour) * 3600 + i64::from(local.minute) * 60 + i64::from(local.second);
    let ticks = (u64::from(file.high) << 32) | u64::from(file.low);
    let fraction = (ticks % 10_000_000) as f64 / 10_000_000.0;
    Ok(system.serial(day) as f64 + (seconds as f64 + fraction) / SECONDS_IN_DAY)
}

#[cfg(not(windows))]
fn clock_serial(_system: DateSystem) -> Result<f64> {
    anyhow::bail!("local workbook clock is currently supported on Windows")
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn excel_epochs_and_legacy_leap_day_remain_distinct() {
        assert_eq!(DateSystem::V1900.from_date(1900.0, 2.0, 29.0), Some(61));
        assert_eq!(DateSystem::V1900.day(60.0).map(civil), Some((1900, 2, 28)));
        assert_eq!(DateSystem::V1904.day(60.0).map(civil), Some((1904, 3, 1)));
        assert_eq!(DateSystem::V1904.from_date(1900.0, 1.0, 1.0), None);
        let sample = ordinal(2026, 11, 30);
        assert_eq!(
            DateSystem::V1900.serial(sample) - DateSystem::V1904.serial(sample),
            1462
        );
    }
}
