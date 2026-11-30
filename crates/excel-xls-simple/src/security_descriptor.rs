use crate::biff::word;
use anyhow::{bail, ensure, Context, Result};
use std::fmt::Write;
use std::ops::Range;

/// Convert a BIFF SDContainer into SDDL using the original trustee SIDs,
/// masks and ACE order. Never resolve a SID against the current machine.
pub(super) fn from_container(container: &[u8]) -> Result<String> {
    let size = u32_at(container, 0)? as usize;
    let descriptor = &container[4..];
    ensure!(
        size > 20 && size == descriptor.len(),
        "invalid BIFF SDContainer size"
    );
    ensure!(
        descriptor[..2] == [1, 0],
        "UNSUPPORTED: BIFF security descriptor revision"
    );
    let flags = word(&descriptor[2..]);
    const SELF_RELATIVE_DACL: u16 = 0x8004;
    const DACL_PROTECTED: u16 = 0x1000;
    const DACL_AUTO_INHERITED: u16 = 0x0400;
    const DACL_AUTO_INHERIT_REQUIRED: u16 = 0x0100;
    ensure!(
        flags & SELF_RELATIVE_DACL == SELF_RELATIVE_DACL
            && flags
                & !(SELF_RELATIVE_DACL
                    | DACL_PROTECTED
                    | DACL_AUTO_INHERITED
                    | DACL_AUTO_INHERIT_REQUIRED)
                == 0
            && u32_at(descriptor, 12)? == 0,
        "UNSUPPORTED: BIFF security descriptor control flags or SACL"
    );

    let mut output = String::new();
    let mut regions = Vec::<Range<usize>>::new();
    for (prefix, offset) in [("O:", 4), ("G:", 8)] {
        let start = u32_at(descriptor, offset)? as usize;
        if start == 0 {
            continue;
        }
        let data = region_start(descriptor, start)?;
        output.push_str(prefix);
        let size = write_sid(data, &mut output)?;
        regions.push(start..start + size);
    }

    let start = u32_at(descriptor, 16)? as usize;
    let acl = region_start(descriptor, start)?;
    let header = acl.get(..8).context("truncated security descriptor ACL")?;
    ensure!(
        header[..2] == [2, 0] && header[6..8] == [0, 0],
        "UNSUPPORTED: BIFF DACL revision or reserved data"
    );
    let size = usize::from(word(&header[2..]));
    let count = usize::from(word(&header[4..]));
    let mut aces = acl.get(8..size).context("invalid BIFF DACL size")?;
    regions.push(start..start + size);
    output.push_str("D:");
    for (mask, keyword) in [
        (DACL_PROTECTED, "P"),
        (DACL_AUTO_INHERIT_REQUIRED, "AR"),
        (DACL_AUTO_INHERITED, "AI"),
    ] {
        if flags & mask != 0 {
            output.push_str(keyword);
        }
    }
    for _ in 0..count {
        let header = aces.get(..4).context("truncated BIFF ACE header")?;
        let kind = match header[0] {
            0 => 'A',
            1 => 'D',
            _ => bail!("UNSUPPORTED: BIFF DACL contains an ACE other than allow or deny"),
        };
        let flags = header[1];
        ensure!(flags & !0x1f == 0, "UNSUPPORTED: BIFF ACE flags");
        let size = usize::from(word(&header[2..]));
        let (ace, tail) = aces
            .split_at_checked(size)
            .context("invalid BIFF ACE size")?;
        aces = tail;
        write!(output, "({kind};")?;
        for (mask, keyword) in [(1, "OI"), (2, "CI"), (4, "NP"), (8, "IO"), (16, "ID")] {
            if flags & mask != 0 {
                output.push_str(keyword);
            }
        }
        write!(output, ";0x{:x};;;", u32_at(ace, 4)?)?;
        let sid = &ace[8..];
        ensure!(
            write_sid(sid, &mut output)? == sid.len(),
            "unexpected bytes after BIFF ACE SID"
        );
        output.push(')');
    }
    ensure!(
        aces.iter().all(|byte| *byte == 0),
        "unexpected BIFF DACL slack data"
    );

    regions.sort_by_key(|region| region.start);
    regions.dedup();
    let mut end = 20;
    for region in regions {
        ensure!(region.start >= end, "overlapping BIFF descriptor regions");
        ensure!(
            descriptor[end..region.start].iter().all(|byte| *byte == 0),
            "unexpected BIFF descriptor gap data"
        );
        end = region.end;
    }
    ensure!(
        descriptor[end..].iter().all(|byte| *byte == 0),
        "unexpected BIFF descriptor trailing data"
    );
    Ok(output)
}

fn region_start(data: &[u8], offset: usize) -> Result<&[u8]> {
    ensure!(
        offset >= 20 && offset % 4 == 0 && offset < data.len(),
        "invalid BIFF security descriptor offset"
    );
    Ok(&data[offset..])
}

fn write_sid(data: &[u8], output: &mut String) -> Result<usize> {
    let header = data.get(..8).context("truncated BIFF SID header")?;
    let count = usize::from(header[1]);
    ensure!(
        header[0] == 1 && count <= 15,
        "invalid BIFF SID revision or subauthority count"
    );
    let size = 8 + count * 4;
    let authorities = data
        .get(8..size)
        .context("truncated BIFF SID subauthorities")?;
    let mut authority = [0; 8];
    authority[2..].copy_from_slice(&header[2..]);
    let authority = u64::from_be_bytes(authority);
    if authority <= u64::from(u32::MAX) {
        write!(output, "S-1-{authority}")?;
    } else {
        write!(output, "S-1-0x{authority:012x}")?;
    }
    for value in authorities.chunks_exact(4) {
        write!(output, "-{}", u32::from_le_bytes(value.try_into()?))?;
    }
    Ok(size)
}

fn u32_at(bytes: &[u8], offset: usize) -> Result<u32> {
    let field = bytes
        .get(offset..offset + 4)
        .context("truncated BIFF security descriptor field")?;
    Ok(u32::from_le_bytes(field.try_into()?))
}
