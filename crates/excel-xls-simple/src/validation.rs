use crate::{
    biff::{unicode, word},
    package::{escape_text, SHEET_NS},
};
use anyhow::{bail, ensure, Context, Result};
use roxmltree::Document;
use rust_xlsxwriter::utility::{quote_sheet_name, row_col_to_cell};
use std::fmt::Write;

const TYPES: &[&str] = &[
    "none",
    "whole",
    "decimal",
    "list",
    "date",
    "time",
    "textLength",
    "custom",
];
const OPERATORS: &[&str] = &[
    "between",
    "notBetween",
    "equal",
    "notEqual",
    "greaterThan",
    "lessThan",
    "greaterThanOrEqual",
    "lessThanOrEqual",
];
const IME: &[&str] = &[
    "noControl",
    "on",
    "off",
    "",
    "hiragana",
    "fullKatakana",
    "halfKatakana",
    "fullAlpha",
    "halfAlpha",
    "fullHangul",
    "halfHangul",
];

struct Header {
    count: u32,
    disable_prompt: bool,
    x: u32,
    y: u32,
}

struct Rule {
    flags: u32,
    messages: [String; 4],
    formulas: [Option<String>; 2],
    ranges: String,
}

#[derive(Default)]
pub struct Validations {
    header: Option<Header>,
    rules: Vec<String>,
}

impl Validations {
    pub fn is_empty(&self) -> bool {
        self.rules.is_empty()
    }

    pub fn read(
        &mut self,
        kind: u16,
        raw: &[u8],
        names: impl Fn(&[u8]) -> Result<String>,
        sheet: impl Fn(u16) -> Result<String>,
    ) -> Result<bool> {
        match kind {
            0x01b2 => {
                ensure!(raw.len() == 18, "invalid DVal record length");
                let flags = word(raw);
                let x = dword(&raw[2..6])?;
                let y = dword(&raw[6..10])?;
                let count = dword(&raw[14..])?;
                ensure!(
                    flags & !5 == 0 && x <= 65535 && y <= 65535 && count <= 65534,
                    "invalid DVal flags, position or rule count"
                );
                ensure!(
                    raw[10..14] == [255; 4],
                    "UNSUPPORTED: DVal selected drop-down object"
                );
                ensure!(self.header.is_none(), "duplicate DVal record");
                self.header = Some(Header {
                    count,
                    disable_prompt: flags & 1 != 0,
                    x,
                    y,
                });
                Ok(false)
            }
            0x01be => {
                ensure!(self.rules.len() < 65534, "too many Dv records");
                let (rule, ignored) = Rule::read(raw, names, sheet)?;
                let mut markup = String::new();
                rule.write_xml(&mut markup).context("写入数据验证规则")?;
                self.rules.push(markup);
                Ok(ignored)
            }
            _ => Ok(false),
        }
    }

    pub(super) fn report_rule_count(&self, mut report: impl FnMut(String)) {
        let actual = self.rules.len() as u32;
        match &self.header {
            Some(header) if header.count != actual => report(format!(
                "数据验证声明 {} 条规则，实际保留 {actual} 条",
                header.count
            )),
            None if actual > 0 => report(format!(
                "数据验证总表缺失或无效，采用默认提示设置并保留 {actual} 条规则"
            )),
            _ => (),
        }
    }

    pub fn insert_xml(&self, xml: &mut String) -> Result<()> {
        if self.rules.is_empty() {
            return Ok(());
        }
        let mut output = format!("<dataValidations count=\"{}\"", self.rules.len());
        if let Some(header) = &self.header {
            if header.disable_prompt {
                output.push_str(" disablePrompts=\"1\"");
            }
            if header.x != 0 || header.y != 0 {
                write!(output, " xWindow=\"{}\" yWindow=\"{}\"", header.x, header.y)?;
            }
        }
        output.push('>');
        for rule in &self.rules {
            output.push_str(rule);
        }
        output.push_str("</dataValidations>");
        let parsed = Document::parse(xml)?;
        let root = parsed.root_element();
        ensure!(
            !root
                .children()
                .any(|node| node.has_tag_name((SHEET_NS, "dataValidations"))),
            "duplicate worksheet data validation part"
        );
        // Writer-generated sheets always have pageMargins. Hyperlinks are
        // placed before it and after validations.
        let following = root
            .children()
            .find(|node| {
                node.has_tag_name((SHEET_NS, "hyperlinks"))
                    || node.has_tag_name((SHEET_NS, "printOptions"))
                    || node.has_tag_name((SHEET_NS, "pageMargins"))
            })
            .context("missing worksheet data validation insertion point")?;
        let offset = following.range().start;
        xml.insert_str(offset, &output);
        Document::parse(xml).context("validate data validation XML")?;
        Ok(())
    }
}

impl Rule {
    fn read(
        raw: &[u8],
        names: impl Fn(&[u8]) -> Result<String>,
        sheet: impl Fn(u16) -> Result<String>,
    ) -> Result<(Self, bool)> {
        let mut input = Cursor(raw);
        let flags = dword(input.take(4)?)?;
        let ty = (flags & 15) as usize;
        let op = ((flags >> 20) & 15) as usize;
        let error = (flags >> 4) & 7;
        let ime = ((flags >> 10) & 255) as usize;
        let compared = !matches!(ty, 0 | 3 | 7);
        ensure!(
            ty < TYPES.len()
                && error <= 2
                && flags >> 24 == 0
                && IME.get(ime).is_some_and(|mode| !mode.is_empty())
                && (!compared || op < OPERATORS.len()),
            "invalid Dv rule flags"
        );
        let messages = [
            input.string(32)?,
            input.string(32)?,
            input.string(255)?,
            input.string(225)?,
        ];
        let terms = [input.formula()?, input.formula()?];
        let count = input.word()?;
        ensure!((1..=432).contains(&count), "invalid Dv range count");
        let mut ranges = Vec::with_capacity(usize::from(count));
        let mut origin = (0, 0);
        for index in 0..count {
            let (top, bottom, left, right) =
                (input.word()?, input.word()?, input.word()?, input.word()?);
            ensure!(
                top <= bottom && left <= right && right < 256,
                "invalid Dv range coordinates"
            );
            if index == 0 {
                origin = (top, left);
            }
            let first = row_col_to_cell(u32::from(top), left);
            ranges.push(if top == bottom && left == right {
                first
            } else {
                format!("{first}:{}", row_col_to_cell(u32::from(bottom), right))
            });
        }
        ensure!(input.0.is_empty(), "unexpected trailing Dv bytes");
        let needs_first = ty != 0;
        let needs_second = compared && op <= 1;
        let required = [needs_first, needs_second];
        let mut formulas = [None, None];
        let mut ignored = false;
        for index in 0..2 {
            if required[index] {
                formulas[index] = Some(expression(
                    terms[index],
                    Some(origin),
                    index == 0 && ty == 3 && flags & 128 != 0,
                    false,
                    &names,
                    &sheet,
                )?);
            } else if !terms[index].is_empty() {
                // BIFF defines these operand fields as ignored for this rule.
                ignored = true;
            }
        }
        Ok((
            Self {
                flags,
                messages,
                formulas,
                ranges: ranges.join(" "),
            },
            ignored,
        ))
    }

    fn write_xml(&self, output: &mut String) -> Result<()> {
        let ty = (self.flags & 15) as usize;
        let op = ((self.flags >> 20) & 15) as usize;
        let error = ((self.flags >> 4) & 7) as usize;
        let ime = ((self.flags >> 10) & 255) as usize;
        write!(
            output,
            "<dataValidation type=\"{}\" errorStyle=\"{}\"",
            TYPES[ty],
            ["stop", "warning", "information"][error]
        )?;
        if !matches!(ty, 0 | 3 | 7) {
            write!(output, " operator=\"{}\"", OPERATORS[op])?;
        }
        if ime != 0 {
            write!(output, " imeMode=\"{}\"", IME[ime])?;
        }
        for (mask, key) in [
            (256, "allowBlank"),
            (1 << 18, "showInputMessage"),
            (1 << 19, "showErrorMessage"),
        ] {
            write!(output, " {key}=\"{}\"", u8::from(self.flags & mask != 0))?;
        }
        if ty == 3 {
            write!(
                output,
                " showDropDown=\"{}\"",
                u8::from(self.flags & 512 != 0)
            )?;
        }
        for (message, key) in
            self.messages
                .iter()
                .zip(["promptTitle", "errorTitle", "prompt", "error"])
        {
            if !message.is_empty() {
                let value = escape_text(message)?
                    .replace('"', "&quot;")
                    .replace('\n', "&#10;")
                    .replace('\t', "&#9;");
                write!(output, " {key}=\"{value}\"")?;
            }
        }
        write!(output, " sqref=\"{}\">", self.ranges)?;
        for (index, formula) in self.formulas.iter().enumerate() {
            if let Some(formula) = formula {
                let tag = index + 1;
                write!(
                    output,
                    "<formula{tag}>{}</formula{tag}>",
                    escape_text(formula)?
                )?;
            }
        }
        output.push_str("</dataValidation>");
        Ok(())
    }
}

struct Cursor<'a>(&'a [u8]);

impl<'a> Cursor<'a> {
    fn take(&mut self, n: usize) -> Result<&'a [u8]> {
        let (bytes, rest) = self
            .0
            .split_at_checked(n)
            .context("truncated Dv record or token")?;
        self.0 = rest;
        Ok(bytes)
    }

    fn word(&mut self) -> Result<u16> {
        Ok(word(self.take(2)?))
    }

    fn string(&mut self, max: usize) -> Result<String> {
        let length = usize::from(self.word()?);
        ensure!(length <= max, "Dv string length exceeds format limits");
        let value = self.unicode(length)?;
        if value == "\0" {
            return Ok(String::new());
        }
        ensure!(!value.contains('\0'), "embedded NUL in Dv message");
        Ok(value)
    }

    fn unicode(&mut self, length: usize) -> Result<String> {
        let flags = self.take(1)?[0];
        ensure!(flags <= 1, "unsupported Dv text options");
        unicode(self.take(length * (usize::from(flags) + 1))?, length, flags)
    }

    fn formula(&mut self) -> Result<&'a [u8]> {
        let length = usize::from(self.word()?);
        self.take(2)?;
        self.take(length)
    }
}

fn dword(raw: &[u8]) -> Result<u32> {
    Ok(u32::from_le_bytes(raw.try_into()?))
}

fn expression(
    bytes: &[u8],
    origin: Option<(u16, u16)>,
    literal: bool,
    conditional: bool,
    names: &impl Fn(&[u8]) -> Result<String>,
    sheet: &impl Fn(u16) -> Result<String>,
) -> Result<String> {
    let mut input = Cursor(bytes);
    if literal {
        let header = input.take(2)?;
        ensure!(header[0] == 0x17, "Dv literal list must use PtgStr");
        let items = input.unicode(usize::from(header[1]))?;
        ensure!(
            input.0.is_empty()
                && !items.contains([',', '"'])
                && !items.chars().any(|ch| ch.is_control() && ch != '\0'),
            "UNSUPPORTED: ambiguous Dv literal list delimiters"
        );
        return Ok(format!("\"{}\"", items.replace('\0', ",")));
    }
    let mut stack = Vec::<String>::new();
    while !input.0.is_empty() {
        let raw = input.take(1)?[0];
        ensure!(raw <= 0x7f, "invalid Dv formula token class");
        // Value and array class variants share the reference operand layout.
        let token = if raw >= 0x20 {
            (raw & 0x1f) | 0x20
        } else {
            raw
        };
        let value = match token {
            0x03..=0x0e => {
                let right = stack.pop().context("invalid Dv binary formula stack")?;
                let left = stack.pop().context("invalid Dv binary formula stack")?;
                let op = [
                    "+", "-", "*", "/", "^", "&", "<", "<=", "=", ">=", ">", "<>",
                ][usize::from(token - 3)];
                format!("({left}{op}{right})")
            }
            0x12..=0x15 => {
                let arg = stack.pop().context("invalid Dv unary formula stack")?;
                match token {
                    0x12 => format!("(+{arg})"),
                    0x13 => format!("(-{arg})"),
                    0x14 => format!("({arg}%)"),
                    _ => format!("({arg})"),
                }
            }
            0x17 => {
                let count = usize::from(input.take(1)?[0]);
                let text = input.unicode(count)?;
                ensure!(!text.contains('\0'), "unsupported Dv string operand");
                format!("\"{}\"", text.replace('"', "\"\""))
            }
            0x19 if conditional => {
                let flags = input.take(3)?[0];
                ensure!(
                    flags == 0x10,
                    "unsupported BIFF conditional formula attribute"
                );
                conditional_function(&mut stack, 4, Some(1))?
            }
            0x1d => match input.take(1)?[0] {
                0 => "FALSE".to_owned(),
                1 => "TRUE".to_owned(),
                _ => bail!("invalid Dv boolean"),
            },
            0x1e => input.word()?.to_string(),
            0x1f => crate::finite(f64::from_le_bytes(input.take(8)?.try_into()?))?.to_string(),
            0x21 | 0x22 if conditional => {
                let count = if token == 0x22 {
                    Some(input.take(1)?[0])
                } else {
                    None
                };
                conditional_function(&mut stack, input.word()?, count)?
            }
            0x23 => names(input.take(4)?)?,
            0x24 | 0x2c | 0x3a => {
                let prefix = sheet_prefix(&mut input, token, sheet)?;
                let cell = reference(input.word()?, input.word()?, origin, token == 0x2c)?;
                format!("{prefix}{cell}")
            }
            0x25 | 0x2d | 0x3b => {
                ensure!(
                    origin.is_some(),
                    "unsupported area in CF12 scalar threshold"
                );
                let prefix = sheet_prefix(&mut input, token, sheet)?;
                let (r1, r2, c1, c2) = (input.word()?, input.word()?, input.word()?, input.word()?);
                let first = reference(r1, c1, origin, token == 0x2d)?;
                let last = reference(r2, c2, origin, token == 0x2d)?;
                format!("{prefix}{first}:{last}")
            }
            _ => bail!("UNSUPPORTED: Dv formula token 0x{raw:02x}"),
        };
        stack.push(value);
    }
    ensure!(stack.len() == 1, "invalid or empty Dv formula");
    stack.pop().context("missing Dv formula")
}

fn conditional_function(stack: &mut Vec<String>, id: u16, count: Option<u8>) -> Result<String> {
    let (name, min, max) = match id {
        3 => ("ISERROR", 1, 1),
        4 => ("SUM", 1, 255),
        5 => ("AVERAGE", 1, 255),
        6 => ("MIN", 1, 255),
        7 => ("MAX", 1, 255),
        8 => ("ROW", 0, 1),
        9 => ("COLUMN", 0, 1),
        24 => ("ABS", 1, 1),
        25 => ("INT", 1, 1),
        27 => ("ROUND", 2, 2),
        32 => ("LEN", 1, 1),
        36 => ("AND", 1, 255),
        37 => ("OR", 1, 255),
        38 => ("NOT", 1, 1),
        39 => ("MOD", 2, 2),
        127 => ("ISTEXT", 1, 1),
        128 => ("ISNUMBER", 1, 1),
        129 => ("ISBLANK", 1, 1),
        346 => ("COUNTIF", 2, 2),
        _ => bail!("unsupported BIFF conditional formula function {id:#06x}"),
    };
    let count = count
        .or((min == max).then_some(min))
        .context("variable-arity conditional function encoded without an argument count")?;
    ensure!(
        (min..=max).contains(&count),
        "invalid BIFF conditional formula argument count for {name}"
    );
    let at = stack
        .len()
        .checked_sub(usize::from(count))
        .context("truncated BIFF conditional formula function arguments")?;
    let arguments = stack.split_off(at);
    Ok(format!("{name}({})", arguments.join(",")))
}

pub(super) fn absolute_threshold_formula(bytes: &[u8]) -> Result<String> {
    expression(
        bytes,
        None,
        false,
        true,
        &|_| bail!("unsupported CF12 threshold defined name"),
        &|_| bail!("unsupported CF12 threshold sheet reference"),
    )
    .context("read BIFF CF12 threshold formula")
}

pub(super) fn classic_conditional_formula(bytes: &[u8], origin: (u16, u16)) -> Result<String> {
    expression(
        bytes,
        Some(origin),
        false,
        true,
        &|_| bail!("unsupported classic CF defined name"),
        &|_| bail!("unsupported classic CF sheet reference"),
    )
    .context("read BIFF classic CF formula")
}

fn sheet_prefix(
    input: &mut Cursor<'_>,
    token: u8,
    sheet: &impl Fn(u16) -> Result<String>,
) -> Result<String> {
    if matches!(token, 0x3a | 0x3b) {
        return Ok(format!("{}!", quote_sheet_name(&sheet(input.word()?)?)));
    }
    Ok(String::new())
}

fn reference(
    row: u16,
    col: u16,
    origin: Option<(u16, u16)>,
    encoded_relative: bool,
) -> Result<String> {
    let (row_rel, col_rel) = (col & 0x8000 != 0, col & 0x4000 != 0);
    ensure!(
        origin.is_some() || !(row_rel || col_rel),
        "invalid relative CF12 threshold reference"
    );
    let origin = origin.unwrap_or((0, 0));
    let raw_col = col & 0x3fff;
    let row = if encoded_relative && row_rel {
        origin.0.wrapping_add(row)
    } else {
        row
    };
    let column = if encoded_relative && col_rel {
        let offset = ((raw_col << 2) as i16) >> 2;
        ensure!((-255..=255).contains(&offset), "invalid relative Dv column");
        (i32::from(origin.1) + i32::from(offset)).rem_euclid(256) as u16
    } else {
        ensure!(raw_col < 256, "Dv reference outside BIFF8 columns");
        raw_col
    };
    let address = row_col_to_cell(u32::from(row), column);
    let split = address
        .find(|ch: char| ch.is_ascii_digit())
        .context("invalid Dv A1 reference")?;
    let (letters, digits) = address.split_at(split);
    Ok(format!(
        "{}{letters}{}{digits}",
        if col_rel { "" } else { "$" },
        if row_rel { "" } else { "$" }
    ))
}
