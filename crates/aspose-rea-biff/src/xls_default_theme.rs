//! Measured net48 no-Theme profile,composed from DrawingML data definitions.
//! Values are observable formatting data;no reference XML is loaded at runtime.
use crate::escape_attr;

struct Xml(String);

impl Xml {
    fn open(&mut self, name: &str, attributes: &[(&str, &str)]) {
        self.0.push('<');
        self.0.push_str(name);
        for (key, value) in attributes {
            self.0
                .push_str(&format!(" {key}=\"{}\"", escape_attr(value)));
        }
        self.0.push('>');
    }

    fn close(&mut self, name: &str) {
        self.0.push_str(&format!("</{name}>"));
    }

    fn empty(&mut self, name: &str, attributes: &[(&str, &str)]) {
        self.open(name, attributes);
        self.close(name);
    }
}

// Ordered script fallbacks are part of the serialized font scheme,not the
// region-sensitive GetThemeFont result. Evidence:default-theme-evidence-001.
const SCRIPT_FONTS: &[(&str, &str, &str)] = &[
    ("Jpan", "游ゴシック Light", "游ゴシック"),
    ("Hang", "맑은 고딕", "맑은 고딕"),
    ("Hans", "等线 Light", "等线"),
    ("Hant", "新細明體", "新細明體"),
    ("Arab", "Times New Roman", "Arial"),
    ("Hebr", "Times New Roman", "Arial"),
    ("Thai", "Tahoma", "Tahoma"),
    ("Ethi", "Nyala", "Nyala"),
    ("Beng", "Vrinda", "Vrinda"),
    ("Gujr", "Shruti", "Shruti"),
    ("Khmr", "MoolBoran", "DaunPenh"),
    ("Knda", "Tunga", "Tunga"),
    ("Guru", "Raavi", "Raavi"),
    ("Cans", "Euphemia", "Euphemia"),
    ("Cher", "Plantagenet Cherokee", "Plantagenet Cherokee"),
    ("Yiii", "Microsoft Yi Baiti", "Microsoft Yi Baiti"),
    ("Tibt", "Microsoft Himalaya", "Microsoft Himalaya"),
    ("Thaa", "MV Boli", "MV Boli"),
    ("Deva", "Mangal", "Mangal"),
    ("Telu", "Gautami", "Gautami"),
    ("Taml", "Latha", "Latha"),
    ("Syrc", "Estrangelo Edessa", "Estrangelo Edessa"),
    ("Orya", "Kalinga", "Kalinga"),
    ("Mlym", "Kartika", "Kartika"),
    ("Laoo", "DokChampa", "DokChampa"),
    ("Sinh", "Iskoola Pota", "Iskoola Pota"),
    ("Mong", "Mongolian Baiti", "Mongolian Baiti"),
    ("Viet", "Times New Roman", "Arial"),
    ("Uigh", "Microsoft Uighur", "Microsoft Uighur"),
    ("Geor", "Sylfaen", "Sylfaen"),
    ("Armn", "Arial", "Arial"),
    ("Bugi", "Leelawadee UI", "Leelawadee UI"),
    ("Bopo", "Microsoft JhengHei", "Microsoft JhengHei"),
    ("Java", "Javanese Text", "Javanese Text"),
    ("Lisu", "Segoe UI", "Segoe UI"),
    ("Mymr", "Myanmar Text", "Myanmar Text"),
    ("Nkoo", "Ebrima", "Ebrima"),
    ("Olck", "Nirmala UI", "Nirmala UI"),
    ("Osma", "Ebrima", "Ebrima"),
    ("Phag", "Phagspa", "Phagspa"),
    ("Syrn", "Estrangelo Edessa", "Estrangelo Edessa"),
    ("Syrj", "Estrangelo Edessa", "Estrangelo Edessa"),
    ("Syre", "Estrangelo Edessa", "Estrangelo Edessa"),
    ("Sora", "Nirmala UI", "Nirmala UI"),
    ("Tale", "Microsoft Tai Le", "Microsoft Tai Le"),
    ("Talu", "Microsoft New Tai Lue", "Microsoft New Tai Lue"),
    ("Tfng", "Ebrima", "Ebrima"),
];

fn colors(xml: &mut Xml) {
    xml.open("a:clrScheme", &[("name", "Office")]);
    for (name, system, fallback) in [("dk1", "windowText", "000000"), ("lt1", "window", "FFFFFF")] {
        let tag = format!("a:{name}");
        xml.open(&tag, &[]);
        xml.empty("a:sysClr", &[("val", system), ("lastClr", fallback)]);
        xml.close(&tag);
    }
    for (name, rgb) in [
        ("dk2", "44546A"),
        ("lt2", "E7E6E6"),
        ("accent1", "4472C4"),
        ("accent2", "ED7D31"),
        ("accent3", "A5A5A5"),
        ("accent4", "FFC000"),
        ("accent5", "5B9BD5"),
        ("accent6", "70AD47"),
        ("hlink", "0563C1"),
        ("folHlink", "954F72"),
    ] {
        let tag = format!("a:{name}");
        xml.open(&tag, &[]);
        xml.empty("a:srgbClr", &[("val", rgb)]);
        xml.close(&tag);
    }
    xml.close("a:clrScheme");
}

fn fonts(xml: &mut Xml) {
    xml.open("a:fontScheme", &[("name", "Office")]);
    for major in [true, false] {
        let tag = if major { "a:majorFont" } else { "a:minorFont" };
        xml.open(tag, &[]);
        let (latin, panose) = if major {
            ("Calibri Light", "020F0302020204030204")
        } else {
            ("Calibri", "020F0502020204030204")
        };
        xml.empty("a:latin", &[("typeface", latin), ("panose", panose)]);
        xml.empty("a:ea", &[("typeface", "")]);
        xml.empty("a:cs", &[("typeface", "")]);
        for (script, major_font, minor_font) in SCRIPT_FONTS {
            let name = if major { major_font } else { minor_font };
            xml.empty("a:font", &[("script", script), ("typeface", name)]);
        }
        xml.close(tag);
    }
    xml.close("a:fontScheme");
}

fn placeholder(xml: &mut Xml, transforms: &[(&str, u32)]) {
    xml.open("a:schemeClr", &[("val", "phClr")]);
    for (name, value) in transforms {
        xml.empty(&format!("a:{name}"), &[("val", &value.to_string())]);
    }
    xml.close("a:schemeClr");
}

fn solid(xml: &mut Xml, transforms: &[(&str, u32)]) {
    xml.open("a:solidFill", &[]);
    placeholder(xml, transforms);
    xml.close("a:solidFill");
}

fn gradient(xml: &mut Xml, stops: &[&[(&str, u32)]; 3]) {
    xml.open("a:gradFill", &[("rotWithShape", "1")]);
    xml.open("a:gsLst", &[]);
    for (index, transforms) in stops.iter().enumerate() {
        xml.open("a:gs", &[("pos", &(index * 50000).to_string())]);
        placeholder(xml, transforms);
        xml.close("a:gs");
    }
    xml.close("a:gsLst");
    xml.empty("a:lin", &[("ang", "5400000"), ("scaled", "0")]);
    xml.close("a:gradFill");
}

fn formats(xml: &mut Xml) {
    xml.open("a:fmtScheme", &[("name", "Office")]);
    xml.open("a:fillStyleLst", &[]);
    solid(xml, &[]);
    gradient(
        xml,
        &[
            &[("lumMod", 110000), ("satMod", 105000), ("tint", 67000)],
            &[("lumMod", 105000), ("satMod", 103000), ("tint", 73000)],
            &[("lumMod", 105000), ("satMod", 109000), ("tint", 81000)],
        ],
    );
    gradient(
        xml,
        &[
            &[("satMod", 103000), ("lumMod", 102000), ("tint", 94000)],
            &[("satMod", 110000), ("lumMod", 100000), ("shade", 100000)],
            &[("lumMod", 99000), ("satMod", 120000), ("shade", 78000)],
        ],
    );
    xml.close("a:fillStyleLst");
    xml.open("a:lnStyleLst", &[]);
    for width in [6350, 12700, 19050] {
        xml.open(
            "a:ln",
            &[
                ("w", &width.to_string()),
                ("cap", "flat"),
                ("cmpd", "sng"),
                ("algn", "ctr"),
            ],
        );
        solid(xml, &[]);
        xml.empty("a:prstDash", &[("val", "solid")]);
        xml.empty("a:miter", &[("lim", "800000")]);
        xml.close("a:ln");
    }
    xml.close("a:lnStyleLst");
    xml.open("a:effectStyleLst", &[]);
    for shadow in [false, false, true] {
        xml.open("a:effectStyle", &[]);
        xml.open("a:effectLst", &[]);
        if shadow {
            xml.open(
                "a:outerShdw",
                &[
                    ("blurRad", "57150"),
                    ("dist", "19050"),
                    ("dir", "5400000"),
                    ("algn", "ctr"),
                    ("rotWithShape", "0"),
                ],
            );
            xml.open("a:srgbClr", &[("val", "000000")]);
            xml.empty("a:alpha", &[("val", "63000")]);
            xml.close("a:srgbClr");
            xml.close("a:outerShdw");
        }
        xml.close("a:effectLst");
        xml.close("a:effectStyle");
    }
    xml.close("a:effectStyleLst");
    xml.open("a:bgFillStyleLst", &[]);
    solid(xml, &[]);
    solid(xml, &[("tint", 95000), ("satMod", 170000)]);
    gradient(
        xml,
        &[
            &[
                ("tint", 93000),
                ("satMod", 150000),
                ("shade", 98000),
                ("lumMod", 102000),
            ],
            &[
                ("tint", 98000),
                ("satMod", 130000),
                ("shade", 90000),
                ("lumMod", 103000),
            ],
            &[("shade", 63000), ("satMod", 120000)],
        ],
    );
    xml.close("a:bgFillStyleLst");
    xml.close("a:fmtScheme");
}

pub(super) fn document() -> String {
    let mut xml = Xml(String::from(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>",
    ));
    xml.open(
        "a:theme",
        &[
            (
                "xmlns:a",
                "http://schemas.openxmlformats.org/drawingml/2006/main",
            ),
            ("name", "Office Theme"),
        ],
    );
    xml.open("a:themeElements", &[]);
    colors(&mut xml);
    fonts(&mut xml);
    formats(&mut xml);
    xml.close("a:themeElements");
    xml.empty("a:objectDefaults", &[]);
    xml.empty("a:extraClrSchemeLst", &[]);
    xml.open("a:extLst", &[]);
    xml.open(
        "a:ext",
        &[("uri", "{05A4C25C-085E-4340-85A3-A5531E510DB2}")],
    );
    xml.empty(
        "thm15:themeFamily",
        &[
            (
                "xmlns:thm15",
                "http://schemas.microsoft.com/office/thememl/2012/main",
            ),
            ("name", "Office Theme"),
            ("id", "{62F939B6-93AF-4DB8-9C6B-D6C7DFDC589F}"),
            ("vid", "{4A3C46E8-61CC-4603-A589-7422A47A8E4A}"),
        ],
    );
    xml.close("a:ext");
    xml.close("a:extLst");
    xml.close("a:theme");
    xml.0
}
