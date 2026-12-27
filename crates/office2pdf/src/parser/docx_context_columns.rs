use quick_xml::events::{BytesStart, Event};

use crate::ir::ColumnLayout;
use crate::parser::units::twips_to_pt;
use crate::parser::xml_util::OOXML_XML_VERSION;

/// The columns of each `w:sectPr` in document order, `None` for a section of
/// one column.
pub(in super::super) fn scan_column_layouts(xml: &str) -> Vec<Option<ColumnLayout>> {
    let mut reader = quick_xml::Reader::from_str(xml);
    let mut layouts: Vec<Option<ColumnLayout>> = Vec::new();
    let mut section: Option<SectionColumns> = None;

    loop {
        match reader.read_event() {
            Ok(Event::Start(element)) => match element.local_name().as_ref() {
                b"sectPr" => section = Some(SectionColumns::default()),
                // The properties before a tracked change are no section.
                b"sectPrChange" => {
                    if reader.read_to_end(element.name()).is_err() {
                        break;
                    }
                }
                _ => {
                    if let Some(section) = &mut section {
                        section.read(&element);
                    }
                }
            },
            Ok(Event::Empty(element)) => {
                if element.local_name().as_ref() == b"sectPr" {
                    layouts.push(None);
                } else if let Some(section) = &mut section {
                    section.read(&element);
                }
            }
            Ok(Event::End(element)) => {
                if element.local_name().as_ref() == b"sectPr"
                    && let Some(section) = section.take()
                {
                    layouts.push(section.layout());
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }

    layouts
}

/// The `w:cols` of one section.
struct SectionColumns {
    count: u32,
    space_twips: f64,
    is_equal_width: bool,
    has_separator: bool,
    /// The width and the space after it of each `w:col`.
    own: Vec<(Option<f64>, f64)>,
}

impl Default for SectionColumns {
    fn default() -> Self {
        Self {
            count: 1,
            space_twips: 720.0,
            is_equal_width: true,
            has_separator: false,
            own: Vec::new(),
        }
    }
}

impl SectionColumns {
    fn read(&mut self, element: &BytesStart<'_>) {
        let is_column: bool = match element.local_name().as_ref() {
            b"cols" => false,
            b"col" => true,
            _ => return,
        };
        if is_column {
            self.own.push((None, 0.0));
        }
        for attribute in element.attributes().flatten() {
            let Ok(value) = attribute.normalized_value(OOXML_XML_VERSION) else {
                continue;
            };
            let is_on: bool = !matches!(value.as_ref(), "0" | "false" | "off");
            let number: Option<f64> = value.parse().ok();
            match (attribute.key.local_name().as_ref(), self.own.last_mut()) {
                (b"w", Some((width, _))) if is_column => *width = number,
                (b"space", Some((_, space))) if is_column => *space = number.unwrap_or(0.0),
                (b"num", _) => self.count = value.parse().unwrap_or(self.count),
                (b"space", _) => self.space_twips = number.unwrap_or(self.space_twips),
                (b"equalWidth", _) => self.is_equal_width = is_on,
                (b"sep", _) => self.has_separator = is_on,
                _ => {}
            }
        }
    }

    fn layout(&self) -> Option<ColumnLayout> {
        let widths: Option<Vec<f64>> = self
            .own
            .iter()
            .map(|(width, _)| width.filter(|width| *width > 0.0).map(twips_to_pt))
            .collect::<Option<Vec<f64>>>()
            .filter(|widths| !self.is_equal_width && widths.len() > 1);
        let count: u32 = widths
            .as_ref()
            .map_or(self.count, |widths| widths.len() as u32);
        (count > 1).then(|| ColumnLayout {
            num_columns: count,
            spacing: twips_to_pt(self.space_twips),
            column_gaps: widths.as_ref().map(|widths| {
                self.own[..widths.len() - 1]
                    .iter()
                    .map(|(_, space)| twips_to_pt(*space))
                    .collect()
            }),
            column_widths: widths,
            has_separator: self.has_separator,
        })
    }
}

pub(in super::super) fn extract_column_layout_from_section_property(
    section_prop: &docx_rs::SectionProperty,
) -> Option<ColumnLayout> {
    if section_prop.columns < 2 {
        return None;
    }

    Some(ColumnLayout {
        num_columns: section_prop.columns as u32,
        spacing: twips_to_pt(section_prop.space as f64),
        column_widths: None,
        column_gaps: None,
        has_separator: false,
    })
}
