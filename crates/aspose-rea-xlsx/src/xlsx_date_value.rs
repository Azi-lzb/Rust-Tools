//! Classifies XLSX numeric values using the stored cell number format.
use std::fmt;

const MILLIS_PER_DAY: u32 = 86_400_000;
const TICKS_PER_SECOND: i64 = 10_000_000;
const TICKS_PER_DAY: i64 = 86_400 * TICKS_PER_SECOND;
const MAX_SERIAL_END: f64 = 2_958_466.0;
const DAYS_BETWEEN_EXCEL_EPOCHS: f64 = 1462.0;
const OLE_EPOCH_DAY: u32 = days_before_year(1900) - 2;

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct XlsxDateTime {
    pub year: u16,
    pub month: u8,
    pub day: u8,
    pub hour: u8,
    pub minute: u8,
    pub second: u8,
    pub millisecond: u16,
}

impl fmt::Display for XlsxDateTime {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        let Self {
            year,
            month,
            day,
            hour,
            minute,
            second,
            millisecond,
        } = self;
        write!(
            f,
            "{year:04}-{month:02}-{day:02}T{hour:02}:{minute:02}:{second:02}.{millisecond:03}0000"
        )
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct DateOutOfRange;

impl fmt::Display for DateOutOfRange {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.write_str("Excel date exceeds the supported Gregorian date range")
    }
}

impl std::error::Error for DateOutOfRange {}

pub(crate) fn numeric_date(
    serial: f64,
    date1904: bool,
) -> Result<Option<XlsxDateTime>, DateOutOfRange> {
    if !(0.0..MAX_SERIAL_END).contains(&serial) {
        return Ok(None);
    }
    let adjustment = if date1904 {
        DAYS_BETWEEN_EXCEL_EPOCHS
    } else if serial < 60.0 {
        // Serial 59 and the fictitious 1900-02-29 both have the reference date 1900-02-28.
        1.0
    } else {
        0.0
    };
    let millis = ((serial + adjustment) * f64::from(MILLIS_PER_DAY) + 0.5).floor() as u64;
    let calendar_day = OLE_EPOCH_DAY + (millis / u64::from(MILLIS_PER_DAY)) as u32;
    if calendar_day >= days_before_year(10_000) {
        return Err(DateOutOfRange);
    }
    let (year, month, day) = calendar_date(calendar_day);
    let time = (millis % u64::from(MILLIS_PER_DAY)) as u32;
    Ok(Some(XlsxDateTime {
        year,
        month,
        day,
        hour: (time / 3_600_000) as u8,
        minute: (time / 60_000 % 60) as u8,
        second: (time / 1000 % 60) as u8,
        millisecond: (time % 1000) as u16,
    }))
}

pub(crate) fn date_format(format_id: u32, code: Option<&str>) -> bool {
    let Some(code) = code else {
        return matches!(format_id, 14..=22 | 27..=36 | 45..=47 | 50..=58);
    };
    let mut chars = code.chars();
    while let Some(token) = chars.next() {
        match token.to_ascii_lowercase() {
            ';' => return false,
            '\\' | '_' | '*' => {
                chars.next();
            }
            '"' => {
                chars.by_ref().find(|&ch| ch == '"');
            }
            '[' => {
                let content = chars.as_str();
                let Some(close) = content.find(']') else {
                    return false;
                };
                let bracket = &content[..close];
                if ["h", "hh", "m", "mm", "s", "ss"]
                    .iter()
                    .any(|item| bracket.eq_ignore_ascii_case(item))
                {
                    return true;
                }
                chars = content[close + 1..].chars();
            }
            'y' | 'm' | 'd' | 'h' | 's' => return true,
            _ => (),
        }
    }
    false
}

pub(crate) fn iso_date_serial(text: &str, date1904: bool) -> anyhow::Result<Option<f64>> {
    let literal = text.trim().as_bytes();
    if literal.get(2) == Some(&b':') && iso_time(literal).is_some() {
        anyhow::bail!("time-only ISO cell depends on a calendar date");
    }
    let Some((calendar_day, ticks, zone_minutes)) = iso_date(literal) else {
        return Ok(None);
    };
    let epoch = i64::from(if date1904 {
        days_before_year(1904)
    } else {
        OLE_EPOCH_DAY + 1
    });
    let utc_time = ticks - i64::from(zone_minutes) * 60 * TICKS_PER_SECOND;
    let calendar_day = i64::from(calendar_day) + utc_time.div_euclid(TICKS_PER_DAY);
    if calendar_day < epoch {
        return Ok(Some(-1.0));
    }
    anyhow::ensure!(
        calendar_day < i64::from(days_before_year(10_000)),
        DateOutOfRange
    );
    let leap_adjustment =
        i64::from(!date1904 && calendar_day >= i64::from(days_before_year(1900) + 59));
    let days = calendar_day - epoch + leap_adjustment;
    let utc_ticks = days * TICKS_PER_DAY + utc_time.rem_euclid(TICKS_PER_DAY);
    let serial = utc_ticks as f64 * (1.0 / TICKS_PER_DAY as f64);
    Ok(Some(serial))
}

fn iso_date(bytes: &[u8]) -> Option<(u32, i64, i32)> {
    let date = bytes.get(..10)?;
    if date[4] != b'-' || date[7] != b'-' {
        return None;
    }
    let year = digits(&date[..4])?;
    let month = digits(&date[5..7])?;
    let day = digits(&date[8..])?;
    if year == 0 || !(1..=12).contains(&month) || day == 0 {
        return None;
    }
    let lengths = month_lengths(year);
    let month_index = (month - 1) as usize;
    if day > lengths[month_index] {
        return None;
    }
    let calendar_day =
        days_before_year(year) + lengths[..month_index].iter().sum::<u32>() + day - 1;
    let (ticks, zone) = match &bytes[10..] {
        [] => (0, 0),
        [b'T', rest @ ..] => iso_time(rest)?,
        _ => return None,
    };
    Some((calendar_day, ticks, zone))
}

fn iso_time(bytes: &[u8]) -> Option<(i64, i32)> {
    let time = bytes.get(..8)?;
    if time[2] != b':' || time[5] != b':' {
        return None;
    }
    let hour = digits(&time[..2])?;
    let minute = digits(&time[3..5])?;
    let second = digits(&time[6..])?;
    if hour >= 24 || minute >= 60 || second >= 60 {
        return None;
    }
    let (fraction_ticks, zone) = if let [b'.', fraction @ ..] = &bytes[8..] {
        let count = fraction
            .iter()
            .take_while(|digit| digit.is_ascii_digit())
            .count();
        if !(1..=7).contains(&count) {
            return None;
        }
        let ticks = digits(&fraction[..count])? * 10u32.pow(7 - count as u32);
        (ticks, &fraction[count..])
    } else {
        (0, &bytes[8..])
    };
    let zone_minutes = match zone {
        [] | [b'Z'] => 0,
        [sign @ (b'+' | b'-'), hour1, hour2, b':', minute1, minute2] => {
            let hour = digits(&[*hour1, *hour2])?;
            let minute = digits(&[*minute1, *minute2])?;
            if hour > 14 || minute >= 60 || (hour == 14 && minute > 0) {
                return None;
            }
            let offset = (hour * 60 + minute) as i32;
            if *sign == b'+' {
                offset
            } else {
                -offset
            }
        }
        _ => return None,
    };
    let ticks = i64::from(hour * 3600 + minute * 60 + second) * TICKS_PER_SECOND
        + i64::from(fraction_ticks);
    Some((ticks, zone_minutes))
}

fn digits(bytes: &[u8]) -> Option<u32> {
    bytes.iter().try_fold(0, |total, &digit| {
        digit
            .is_ascii_digit()
            .then(|| total * 10 + u32::from(digit - b'0'))
    })
}

const fn days_before_year(year: u32) -> u32 {
    let previous = year - 1;
    365 * previous + previous / 4 - previous / 100 + previous / 400
}

fn month_lengths(year: u32) -> [u32; 12] {
    let february = days_before_year(year + 1) - days_before_year(year) - 337;
    [31, february, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31]
}

fn calendar_date(day: u32) -> (u16, u8, u8) {
    let mut lower = 1899;
    let mut upper = 10_000;
    while upper - lower > 1 {
        let midpoint = (lower + upper) / 2;
        if days_before_year(midpoint) > day {
            upper = midpoint;
        } else {
            lower = midpoint;
        }
    }
    let year = lower;
    let mut elapsed = day - days_before_year(year);
    for (month, length) in month_lengths(year).into_iter().enumerate() {
        if elapsed < length {
            return (year as u16, (month + 1) as u8, (elapsed + 1) as u8);
        }
        elapsed -= length;
    }
    unreachable!("the calendar day falls within its Gregorian year")
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn iso_offsets_cross_the_epoch_and_the_biff_leap_gap() -> anyhow::Result<()> {
        assert_eq!(
            iso_date_serial("1903-12-31T23:30:00-02:00", true)?,
            Some(0.0625)
        );
        assert_eq!(
            iso_date_serial("1904-01-01T00:30:00+02:00", true)?,
            Some(-1.0)
        );
        let serial = iso_date_serial("1900-02-28T23:50:00-05:30", false)?.unwrap();
        assert_eq!(serial.to_bits(), 61.222222222222221f64.to_bits());
        let date = numeric_date(serial, false)?.unwrap();
        assert_eq!(
            (date.year, date.month, date.day, date.hour, date.minute),
            (1900, 3, 1, 5, 20)
        );
        Ok(())
    }
}
