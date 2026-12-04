use crate::{
    part_text, relationships_part_path, resolve_part_target, XlsxEditor, MAIN_NS, OFFICE_REL_NS,
};
use anyhow::{bail, ensure, Context, Result};
use roxmltree::{Document, Node};
use std::collections::{BTreeMap, BTreeSet};

const PACKAGE_REL_NS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const XDR: &str = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const DRAWING: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const CHART: &str = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const VML: &str = "urn:schemas-microsoft-com:vml";
const EXCEL: &str = "urn:schemas-microsoft-com:office:excel";

#[derive(Clone, Debug, PartialEq, Eq)]
pub struct XlsxPackageRelationship {
    pub relationship_part: String,
    pub source_part: Option<String>,
    pub id: String,
    pub relationship_type: String,
    pub target: String,
    pub target_mode: Option<String>,
    pub target_part: Option<String>,
    pub target_exists: Option<bool>,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct XlsxDrawingMarker {
    pub row: u32,
    pub column: u32,
    pub row_offset_emu: i64,
    pub column_offset_emu: i64,
}

#[derive(Clone, Debug, PartialEq, Eq)]
pub enum XlsxAnchorGeometry {
    TwoCell {
        from: XlsxDrawingMarker,
        to: XlsxDrawingMarker,
    },
    OneCell {
        from: XlsxDrawingMarker,
        extent_emu: [i64; 2],
    },
    Absolute {
        position_emu: [i64; 2],
        extent_emu: [i64; 2],
    },
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum XlsxDrawingPlacement {
    MoveAndSize,
    Move,
    FreeFloating,
}

#[derive(Clone, Debug, PartialEq, Eq)]
pub struct XlsxChartSummary {
    pub part: String,
    pub title: String,
    pub series: usize,
    pub chart_groups: Vec<String>,
}

#[derive(Clone, Debug, PartialEq, Eq)]
pub struct XlsxDrawingReference {
    pub attribute: String,
    pub relationship: XlsxPackageRelationship,
}

#[derive(Clone, Debug, PartialEq, Eq)]
pub struct XlsxDrawingObject {
    pub kind: String,
    pub id: Option<String>,
    pub name: Option<String>,
    pub references: Vec<XlsxDrawingReference>,
    pub charts: Vec<XlsxChartSummary>,
}

#[derive(Clone, Debug, PartialEq, Eq)]
pub struct XlsxDrawingAnchor {
    pub geometry: XlsxAnchorGeometry,
    pub edit_as: Option<String>,
    pub placement: XlsxDrawingPlacement,
    pub objects: Vec<XlsxDrawingObject>,
    pub source_xml: String,
}

#[derive(Clone, Debug, PartialEq, Eq)]
pub struct XlsxVmlShape {
    pub id: Option<String>,
    pub object_type: Option<String>,
    pub anchor: Option<String>,
}

#[derive(Clone, Debug, PartialEq, Eq)]
pub struct XlsxDrawingPart {
    pub role: String,
    pub relationship: XlsxPackageRelationship,
    pub anchors: Vec<XlsxDrawingAnchor>,
    pub vml_shapes: Vec<XlsxVmlShape>,
}

impl XlsxEditor {
    /// Borrows the bytes of a named part from the current workbook.
    pub fn package_part(&self, name: &str) -> Option<&[u8]> {
        self.parts
            .iter()
            .find(|part| part.name == name && !part.is_dir)
            .map(|part| part.bytes.as_slice())
    }

    /// Reads stored relationships and resolves internal package targets.
    pub fn read_package_relationships(&self) -> Result<Vec<XlsxPackageRelationship>> {
        let mut graph = Vec::new();
        for part in self
            .parts
            .iter()
            .filter(|part| !part.is_dir && part.name.ends_with(".rels"))
        {
            let source = relationship_source(&part.name)?;
            graph.extend(self.read_relationship_part(&part.name, source.as_deref())?);
        }
        Ok(graph)
    }

    /// Reads cell anchors, named shapes and linked drawing parts for a worksheet.
    pub fn read_worksheet_drawings(&self, sheet_name: &str) -> Result<Vec<XlsxDrawingPart>> {
        let sheet = self.sheet(sheet_name)?;
        let xml = part_text(&self.parts, &sheet.part)?;
        let document = Document::parse(&xml).context("parse drawing bindings")?;
        let bindings: Vec<_> = document
            .root_element()
            .children()
            .filter(|node| {
                node.is_element()
                    && node.tag_name().namespace() == Some(MAIN_NS)
                    && matches!(
                        node.tag_name().name(),
                        "drawing" | "legacyDrawing" | "legacyDrawingHF"
                    )
            })
            .collect();
        if bindings.is_empty() {
            return Ok(Vec::new());
        }
        let links = self.links_for(&sheet.part)?;
        bindings
            .into_iter()
            .map(|binding| {
                let role = binding.tag_name().name();
                let id = binding
                    .attribute((OFFICE_REL_NS, "id"))
                    .context("drawing has no relationship id")?;
                let link = links.get(id).context("drawing relationship is missing")?;
                let expected_type = if role == "drawing" {
                    "drawing"
                } else {
                    "vmlDrawing"
                };
                ensure!(
                    link.relationship_type == format!("{OFFICE_REL_NS}/{expected_type}"),
                    "unexpected worksheet drawing relationship type"
                );
                let part = link
                    .target_part
                    .as_deref()
                    .context("drawing has no internal target")?;
                let raw = part_text(&self.parts, part)?;
                let drawing = Document::parse(&raw).context("parse worksheet drawing")?;
                let mut output = XlsxDrawingPart {
                    role: role.to_owned(),
                    relationship: link.clone(),
                    anchors: Vec::new(),
                    vml_shapes: Vec::new(),
                };
                if role == "drawing" {
                    let links = self.links_for(part)?;
                    for anchor in drawing.root_element().children().filter(|node| {
                        node.is_element()
                            && node.tag_name().namespace() == Some(XDR)
                            && matches!(
                                node.tag_name().name(),
                                "twoCellAnchor" | "oneCellAnchor" | "absoluteAnchor"
                            )
                    }) {
                        output.anchors.push(self.read_anchor(anchor, &raw, &links)?);
                    }
                } else {
                    for shape in drawing
                        .descendants()
                        .filter(|node| node.has_tag_name((VML, "shape")))
                    {
                        let client = shape
                            .children()
                            .find(|node| node.has_tag_name((EXCEL, "ClientData")));
                        output.vml_shapes.push(XlsxVmlShape {
                            id: shape.attribute("id").map(str::to_owned),
                            object_type: client
                                .and_then(|node| node.attribute("ObjectType"))
                                .map(str::to_owned),
                            anchor: client
                                .and_then(|node| {
                                    node.children()
                                        .find(|child| child.has_tag_name((EXCEL, "Anchor")))
                                })
                                .and_then(|node| node.text())
                                .map(str::to_owned),
                        });
                    }
                }
                Ok(output)
            })
            .collect()
    }

    fn links_for(&self, part: &str) -> Result<BTreeMap<String, XlsxPackageRelationship>> {
        let relations = relationships_part_path(part);
        if self.package_part(&relations).is_none() {
            return Ok(BTreeMap::new());
        }
        self.read_relationship_part(&relations, Some(part))
            .map(|links| {
                links
                    .into_iter()
                    .map(|link| (link.id.clone(), link))
                    .collect()
            })
    }

    fn read_relationship_part(
        &self,
        path: &str,
        source: Option<&str>,
    ) -> Result<Vec<XlsxPackageRelationship>> {
        let xml = part_text(&self.parts, path)?;
        let document =
            Document::parse(&xml).with_context(|| format!("parse relationships in {path}"))?;
        let root = document.root_element();
        ensure!(
            root.has_tag_name((PACKAGE_REL_NS, "Relationships")),
            "invalid relationship root in {path}"
        );
        let mut seen = BTreeSet::new();
        let mut links = Vec::new();
        for node in root
            .children()
            .filter(|node| node.has_tag_name((PACKAGE_REL_NS, "Relationship")))
        {
            let id = node.attribute("Id").context("relationship has no Id")?;
            ensure!(
                !id.is_empty() && seen.insert(id),
                "empty or duplicate relationship {id:?} in {path}"
            );
            let kind = node.attribute("Type").context("relationship has no Type")?;
            let target = node
                .attribute("Target")
                .context("relationship has no Target")?;
            let mode = node.attribute("TargetMode");
            let part = match mode {
                None | Some("Internal") => {
                    Some(resolve_part_target(source.unwrap_or_default(), target)?)
                }
                Some("External") => None,
                _ => bail!("unknown TargetMode in {path}"),
            };
            links.push(XlsxPackageRelationship {
                relationship_part: path.to_owned(),
                source_part: source.map(str::to_owned),
                id: id.to_owned(),
                relationship_type: kind.to_owned(),
                target: target.to_owned(),
                target_mode: mode.map(str::to_owned),
                target_exists: part
                    .as_deref()
                    .map(|name| self.package_part(name).is_some()),
                target_part: part,
            });
        }
        Ok(links)
    }

    fn read_anchor(
        &self,
        node: Node<'_, '_>,
        xml: &str,
        links: &BTreeMap<String, XlsxPackageRelationship>,
    ) -> Result<XlsxDrawingAnchor> {
        let edit_as = node.attribute("editAs");
        let placement = match node.tag_name().name() {
            "twoCellAnchor" => match edit_as {
                None | Some("twoCell") => XlsxDrawingPlacement::MoveAndSize,
                Some("oneCell") => XlsxDrawingPlacement::Move,
                Some("absolute") => XlsxDrawingPlacement::FreeFloating,
                _ => bail!("invalid two-cell drawing placement"),
            },
            "oneCellAnchor" => XlsxDrawingPlacement::Move,
            "absoluteAnchor" => XlsxDrawingPlacement::FreeFloating,
            _ => unreachable!("caller recognizes drawing anchor geometry"),
        };
        let geometry = anchor_geometry(node)?;
        let mut objects = Vec::new();
        for object in node.descendants().filter(|child| {
            child.is_element()
                && child.tag_name().namespace() == Some(XDR)
                && matches!(
                    child.tag_name().name(),
                    "sp" | "pic" | "graphicFrame" | "grpSp" | "cxnSp" | "contentPart"
                )
        }) {
            let props = object
                .descendants()
                .find(|child| child.has_tag_name((XDR, "cNvPr")));
            let mut references = Vec::new();
            let mut charts = Vec::new();
            for elem in object.descendants().filter(|child| child.is_element()) {
                for attr in elem.attributes().filter(|attr| {
                    attr.namespace() == Some(OFFICE_REL_NS)
                        && matches!(attr.name(), "id" | "embed" | "link")
                }) {
                    let link = links.get(attr.value()).with_context(|| {
                        format!("missing drawing relationship {:?}", attr.value())
                    })?;
                    if elem.has_tag_name((CHART, "chart")) && attr.name() == "id" {
                        let name = link
                            .target_part
                            .as_deref()
                            .context("chart has no internal target")?;
                        charts.push(self.read_chart_summary(name)?);
                    }
                    references.push(XlsxDrawingReference {
                        attribute: attr.name().to_owned(),
                        relationship: link.clone(),
                    });
                }
            }
            objects.push(XlsxDrawingObject {
                kind: object.tag_name().name().to_owned(),
                id: props
                    .and_then(|node| node.attribute("id"))
                    .map(str::to_owned),
                name: props
                    .and_then(|node| node.attribute("name"))
                    .map(str::to_owned),
                references,
                charts,
            });
        }
        Ok(XlsxDrawingAnchor {
            geometry,
            edit_as: edit_as.map(str::to_owned),
            placement,
            objects,
            source_xml: xml[node.range()].to_owned(),
        })
    }

    fn read_chart_summary(&self, name: &str) -> Result<XlsxChartSummary> {
        let xml = part_text(&self.parts, name)?;
        let doc = Document::parse(&xml).context("parse linked chart")?;
        let chart = doc
            .root_element()
            .children()
            .find(|node| node.has_tag_name((CHART, "chart")))
            .context("chart part has no chart element")?;
        let title = chart
            .children()
            .find(|node| node.has_tag_name((CHART, "title")))
            .into_iter()
            .flat_map(|node| node.descendants())
            .filter(|node| node.has_tag_name((DRAWING, "t")))
            .filter_map(|node| node.text())
            .collect();
        let plot = chart
            .children()
            .find(|node| node.has_tag_name((CHART, "plotArea")))
            .context("chart part has no plot area")?;
        let chart_groups = plot
            .children()
            .filter(|node| {
                node.is_element()
                    && node.tag_name().namespace() == Some(CHART)
                    && node.tag_name().name().ends_with("Chart")
            })
            .map(|node| node.tag_name().name().to_owned())
            .collect();
        let series = plot
            .descendants()
            .filter(|node| node.has_tag_name((CHART, "ser")))
            .count();
        Ok(XlsxChartSummary {
            part: name.to_owned(),
            title,
            series,
            chart_groups,
        })
    }
}

fn relationship_source(path: &str) -> Result<Option<String>> {
    if path == "_rels/.rels" {
        return Ok(None);
    }
    let (parent, name) = path
        .rsplit_once('/')
        .context("relationship part has no owning directory")?;
    let source = name
        .strip_suffix(".rels")
        .filter(|name| !name.is_empty())
        .context("invalid relationship part name")?;
    if parent == "_rels" {
        Ok(Some(source.to_owned()))
    } else {
        let directory = parent
            .strip_suffix("/_rels")
            .context("invalid relationship part directory")?;
        Ok(Some(format!("{directory}/{source}")))
    }
}

fn child<'a, 'input>(parent: Node<'a, 'input>, name: &str) -> Result<Node<'a, 'input>> {
    parent
        .children()
        .find(|node| node.has_tag_name((XDR, name)))
        .with_context(|| format!("drawing has no {name}"))
}

fn marker(anchor: Node<'_, '_>, name: &str) -> Result<XlsxDrawingMarker> {
    let point = child(anchor, name)?;
    let read = |field| -> Result<&str> {
        child(point, field)?
            .text()
            .map(str::trim)
            .with_context(|| format!("empty drawing marker {field}"))
    };
    Ok(XlsxDrawingMarker {
        row: read("row")?.parse()?,
        column: read("col")?.parse()?,
        row_offset_emu: read("rowOff")?.parse()?,
        column_offset_emu: read("colOff")?.parse()?,
    })
}

pub(crate) fn anchor_geometry(node: Node<'_, '_>) -> Result<XlsxAnchorGeometry> {
    ensure!(
        node.tag_name().namespace() == Some(XDR),
        "invalid drawing anchor namespace"
    );
    Ok(match node.tag_name().name() {
        "twoCellAnchor" => XlsxAnchorGeometry::TwoCell {
            from: marker(node, "from")?,
            to: marker(node, "to")?,
        },
        "oneCellAnchor" => XlsxAnchorGeometry::OneCell {
            from: marker(node, "from")?,
            extent_emu: numeric_attributes(node, "ext", ["cx", "cy"])?,
        },
        "absoluteAnchor" => XlsxAnchorGeometry::Absolute {
            position_emu: numeric_attributes(node, "pos", ["x", "y"])?,
            extent_emu: numeric_attributes(node, "ext", ["cx", "cy"])?,
        },
        _ => bail!("unsupported drawing anchor geometry"),
    })
}

fn numeric_attributes(anchor: Node<'_, '_>, name: &str, fields: [&str; 2]) -> Result<[i64; 2]> {
    let node = child(anchor, name)?;
    let read = |field| -> Result<i64> {
        node.attribute(field)
            .with_context(|| format!("drawing {name} has no {field}"))?
            .trim()
            .parse()
            .with_context(|| format!("invalid drawing {name} {field}"))
    };
    Ok([read(fields[0])?, read(fields[1])?])
}
