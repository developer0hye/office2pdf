//! The outlines of the DrawingML presets (`a:prstGeom`), from the definitions of ECMA-376
//! Annex D. [`super::shapes::prst_to_shape_kind`] draws some presets itself; the rest are
//! evaluated here like a custom geometry.

use std::collections::HashMap;
use std::ops::Range;
use std::sync::OnceLock;

use quick_xml::Reader;
use quick_xml::events::Event;

use super::custom_geometry::{ParsedGeometry, parse_geometry};
use super::geometry_guides::ShapeExtent;

const DEFINITIONS: &str = include_str!("drawingml_presets/presetShapeDefinitions.xml");

/// Where the content of each preset's element stands in [`DEFINITIONS`].
fn definitions() -> &'static HashMap<&'static str, Range<usize>> {
    static INDEX: OnceLock<HashMap<&'static str, Range<usize>>> = OnceLock::new();
    INDEX.get_or_init(|| {
        let mut reader: Reader<&[u8]> = Reader::from_str(DEFINITIONS);
        let mut result: HashMap<&'static str, Range<usize>> = HashMap::new();
        let mut depth: usize = 0;
        let mut current: Option<(&'static str, usize)> = None;
        loop {
            let start: usize = reader.buffer_position() as usize;
            match reader.read_event() {
                Ok(Event::Start(element)) => {
                    if depth == 1 {
                        // The name stands right behind the `<`.
                        let name: &str = &DEFINITIONS[start + 1..][..element.name().as_ref().len()];
                        current = Some((name, reader.buffer_position() as usize));
                    }
                    depth += 1;
                }
                Ok(Event::End(_)) => {
                    if depth == 2
                        && let Some((name, content_start)) = current.take()
                    {
                        result.insert(name, content_start..start);
                    }
                    depth = depth.saturating_sub(1);
                }
                Ok(Event::Eof) | Err(_) => break,
                _ => {}
            }
        }
        result
    })
}

/// The paths and the text rectangle of `preset` in a shape of the size `extent`, or `None`
/// for a name the standard does not have. `adjustments` are the names and formulas of its
/// `<a:avLst>`.
pub(super) fn preset_geometry(
    preset: &str,
    adjustments: &[(String, String)],
    extent: ShapeExtent,
) -> Option<ParsedGeometry> {
    let span: &Range<usize> = definitions().get(preset)?;
    let mut reader: Reader<&[u8]> = Reader::from_str(&DEFINITIONS[span.clone()]);
    Some(parse_geometry(&mut reader, extent, adjustments))
}

/// Whether the standard has a preset of this name.
pub(super) fn is_preset(name: &str) -> bool {
    definitions().contains_key(name)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn every_preset_of_the_standard_has_an_outline_in_reach_of_its_box() {
        assert_eq!(definitions().len(), 187);
        let extent = ShapeExtent::new(1_270_000.0, 635_000.0);
        for preset in definitions().keys() {
            let geometry: ParsedGeometry = preset_geometry(preset, &[], extent).unwrap();
            assert!(!geometry.paths.is_empty(), "{preset} has no outline");
            for (x, y) in geometry
                .paths
                .iter()
                .flat_map(|path| &path.subpaths)
                .flat_map(|subpath| &subpath.vertices)
            {
                // The tail of a callout stands outside of the box.
                assert!(x.abs() < 3.0 && y.abs() < 3.0, "{preset}: ({x}, {y})");
            }
        }
        assert!(preset_geometry("noSuchShape", &[], extent).is_none());
    }

    #[test]
    fn adjustments_are_found_by_name_and_not_by_order() {
        let extent = ShapeExtent::new(1_270_000.0, 635_000.0);
        let outline = |adjustments: &[(&str, &str)]| {
            let adjustments: Vec<(String, String)> = adjustments
                .iter()
                .map(|(name, formula)| (name.to_string(), formula.to_string()))
                .collect();
            preset_geometry("leftRightArrow", &adjustments, extent)
                .unwrap()
                .paths
                .remove(0)
                .subpaths
                .remove(0)
                .vertices
        };
        let (shaft, head) = (("adj1", "val 20000"), ("adj2", "val 70000"));
        assert_eq!(outline(&[shaft, head]), outline(&[head, shaft]));
        assert_ne!(outline(&[shaft, head]), outline(&[]));
        assert_ne!(outline(&[shaft]), outline(&[head]));
    }
}
