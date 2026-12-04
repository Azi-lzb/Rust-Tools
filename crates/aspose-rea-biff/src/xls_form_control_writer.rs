//! Source-bound legacy form controls for the measured BIFF8 profile.

use std::fmt::Write;

use anyhow::{ensure, Result};

use crate::{escape_attr, escape_text};

use super::xls_form_control_vml::ControlGeometry;

pub(crate) const FORM_CONTROL_SHAPE_TYPE: &str = concat!(
    "<v:shapetype id=\"_x0000_t201\" coordsize=\"21600,21600\" o:spt=\"201\" ",
    "path=\"m,l,21600r21600,l21600,xe\"/>"
);

#[derive(Clone, Copy)]
pub(crate) enum LegacyClientData<'a> {
    Button {
        text: &'a str,
        face: &'a str,
        twips: u16,
        color: u16,
    },
    DropDown {
        input_range: &'a str,
        selection: u16,
        increment: u16,
        scrollbar_width: u16,
        drop_lines: u16,
    },
    CheckBox {
        state: u16,
        no_three_d: bool,
    },
}

pub(crate) struct LegacyControl<'a> {
    pub name: &'a str,
    pub shape_id: u32,
    pub order: u32,
    pub hidden: bool,
    pub geometry: &'a ControlGeometry,
    pub linked_cell: Option<&'a str>,
    pub size_with_cells: bool,
    pub macro_name: Option<&'a str>,
    pub data: LegacyClientData<'a>,
}

fn points(pixels: u32) -> String {
    let quarters = u64::from(pixels) * 3;
    let whole = quarters / 4;
    match quarters % 4 {
        0 => whole.to_string(),
        1 => format!("{whole}.25"),
        2 => format!("{whole}.5"),
        _ => format!("{whole}.75"),
    }
}

impl LegacyControl<'_> {
    pub(crate) fn write(&self, out: &mut String) -> Result<()> {
        let g = self.geometry;
        let kind = match self.data {
            LegacyClientData::Button { .. } => "Button",
            LegacyClientData::DropDown { .. } => "Drop",
            LegacyClientData::CheckBox { .. } => "Checkbox",
        };
        let visibility = if self.hidden {
            " visibility:hidden;"
        } else {
            ""
        };
        write!(
            out,
            concat!(
                "<v:shape id=\"{}\" o:spid=\"_x0000_s{}\" type=\"#_x0000_t201\" ",
                "style=\"position:absolute;margin-left:{}pt;margin-top:{}pt;",
                "width:{}pt;height:{}pt;z-index:{};{}"
            ),
            escape_attr(self.name),
            self.shape_id,
            points(g.left_pixels),
            points(g.top_pixels),
            points(g.width_pixels),
            points(g.height_pixels),
            self.order,
            visibility
        )?;
        if let LegacyClientData::Button {
            text,
            face,
            twips,
            color,
        } = self.data
        {
            write!(out, concat!(
                "mso-wrap-style:tight\" o:button=\"t\" fillcolor=\"buttonFace [67]\"",
                " stroked=\"t\" strokecolor=\"#000000\" strokeweight=\"0.75pt\" o:insetmode=\"auto\">",
                "<v:textbox style=\"mso-direction-alt:LTR\" o:singleclick=\"f\">",
                "<div style=\"text-align:left\" o:singleclick=\"f\">",
                "<font face=\"{}\" size=\"{}\" color=\"{}\">{}</font></div></v:textbox>"
            ), escape_attr(face), twips, color, escape_text(text))?;
        } else {
            out.push_str("\">");
        }
        write!(out, "<x:ClientData ObjectType=\"{kind}\">")?;
        if self.size_with_cells {
            out.push_str("<x:SizeWithCells/>");
        }
        out.push_str("<x:Anchor>");
        let [col0, dx0, row0, dy0, col1, dx1, row1, dy1] = g.vml_anchor;
        write!(
            out,
            "{col0},{dx0},{row0},{dy0},{col1},{dx1},{row1},{dy1}</x:Anchor>"
        )?;
        if matches!(self.data, LegacyClientData::Button { .. }) {
            out.push_str("<x:PrintObject>False</x:PrintObject>");
        }
        out.push_str("<x:AutoFill>False</x:AutoFill><x:AutoLine>False</x:AutoLine>");
        if let Some(name) = self.macro_name {
            write!(out, "<x:FmlaMacro>[0]!{}</x:FmlaMacro>", escape_text(name))?;
        }
        if matches!(self.data, LegacyClientData::CheckBox { .. }) {
            out.push_str("<x:TextVAlign>Center</x:TextVAlign><x:TextHAlign>Left</x:TextHAlign>");
        }
        if let Some(address) = self.linked_cell {
            write!(out, "<x:FmlaLink>{}</x:FmlaLink>", escape_text(address))?;
        }

        match self.data {
            LegacyClientData::Button { .. } => {
                out.push_str(
                    "<x:TextVAlign>Center</x:TextVAlign><x:TextHAlign>Center</x:TextHAlign>",
                );
            }
            LegacyClientData::DropDown {
                input_range,
                selection,
                increment,
                scrollbar_width,
                drop_lines,
            } => {
                ensure!(
                    scrollbar_width == 16,
                    "unqualified drop-down scrollbar width"
                );
                write!(out, "<x:Inc>{increment}</x:Inc><x:Dx>15</x:Dx>")?;
                write!(
                    out,
                    "<x:FmlaRange>{}</x:FmlaRange>",
                    escape_text(input_range)
                )?;
                write!(out, "<x:Sel>{selection}</x:Sel>")?;
                write!(
                    out,
                    concat!(
                        "<x:NoThreeD2/><x:LCT>Normal</x:LCT><x:DropStyle>Combo</x:DropStyle>",
                        "<x:DropLines>{}</x:DropLines>"
                    ),
                    drop_lines
                )?;
            }
            LegacyClientData::CheckBox { state, no_three_d } => {
                ensure!(state <= 2, "invalid form checkbox state");
                if state != 0 {
                    write!(out, "<x:Checked>{state}</x:Checked>")?;
                }
                if no_three_d {
                    out.push_str("<x:NoThreeD/>");
                }
            }
        }
        out.push_str("</x:ClientData></v:shape>");
        Ok(())
    }
}
