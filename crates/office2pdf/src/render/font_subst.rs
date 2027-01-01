//! Font substitution and fallback chains.
//!
//! Explicit family mappings provide preferred alternatives, including
//! metric-compatible Office substitutes. A name the table does not list is
//! answered in two further steps: the class the document itself declared for
//! that family, then — failing that — the name itself, read either as a class
//! token or, for a short list of brands that carry no such token, as a
//! known-brand match on its first word. A monospace answer gets a fixed-pitch
//! chain and a sans-serif one a sans chain, so a missing face keeps its class.
//! The requested family remains first.
//!
//! Every name in the table is itself a font a host may not have, so each
//! listed family also states its own class, and the list Typst paints from
//! ends on that class's generic faces. Without that a Calibri run on a machine
//! carrying neither Carlito nor Liberation Sans still landed on the default
//! serif. A metrics lookup gets no such tail — see [`ChainPurpose`] (issue
//! #1213).
//!
//! PPTX and DOCX populate the declared-class map. A DOCX adds the alternate
//! names of its font table, and a PPTX or XLSX the face that the Office
//! application takes for the character set of a font. These come right after a
//! requested family that the table here does not list.
//!
//! A family without any of this, and whose name suggests no class, gets what the
//! [`Application`] of the document prints: a serif face in Word (issue #2363,
//! except for a few names, see the TODO in `parser/docx_font_table.rs`) and in
//! Excel, and Calibri in PowerPoint. Without a list Typst takes any installed
//! face, such as Abadi Condensed Extra Bold.

// The substitution index also serves document- and caller-provided in-memory
// fonts. Filesystem-facing fallback paths remain compiled on WASM but unused.
#![cfg_attr(target_arch = "wasm32", allow(dead_code))]

use std::borrow::Cow;
use std::cell::RefCell;
use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};

#[cfg(target_arch = "wasm32")]
use std::path::PathBuf;
use tracing::debug;
use typst::text::{FontStretch, FontWeight};

use crate::ir::{
    Block, Document, FixedElementKind, HFInline, HeaderFooter, HeaderFooterShapeContent, ImageData,
    ImageFormat, Page, Paragraph, Run, Table, TextStyle,
};

use super::font_context::FontSearchContext;
use super::typst_gen::escape_typst_string;
use super::word_text_layer::HYPHEN_GUARD;
use crate::ir::{DeclaredFontClass, StyleSheet};
use crate::symbol_fonts::{is_symbol_character, is_symbol_font, unicode_character};

const MONOSPACE_SUBSTITUTES: &[&str] = &[
    "DejaVu Sans Mono",
    "Noto Sans Mono",
    "Liberation Mono",
    "Cousine",
];

/// Where a missing sans-serif family lands. Liberation Sans leads because it
/// is metric-compatible with Arial, which most Office sans faces are sized
/// against (issue #848). Calibri stays in the chain so an installed Office
/// face can outrank generic system fonts for an unknown theme face.
const SANS_SERIF_SUBSTITUTES: &[&str] = &[
    "Liberation Sans",
    "Calibri",
    "Arimo",
    "DejaVu Sans",
    "Helvetica",
];

/// Where a family that is known to be serif lands when it is missing. Times New
/// Roman has the widths of the first two, and is the one that macOS and Windows
/// come with.
const SERIF_SUBSTITUTES: &[&str] = &[
    "Liberation Serif",
    "Tinos",
    "Times New Roman",
    "DejaVu Serif",
];

/// What Word for Mac 16.118 paints for a missing face that is not a serif one:
/// Calibri, whatever the theme names. Carlito has its metrics.
const WORD_SANS_SERIF_SUBSTITUTES: &[&str] = &[
    "Calibri",
    "Carlito",
    "Liberation Sans",
    "Arimo",
    "DejaVu Sans",
    "Helvetica",
];

/// The same for a serif face: Cambria, whose widths Caladea has.
/// PowerPoint for Mac 16.118 takes [`WORD_SANS_SERIF_SUBSTITUTES`] for this class too.
const WORD_SERIF_SUBSTITUTES: &[&str] = &[
    "Cambria",
    "Caladea",
    "Liberation Serif",
    "Tinos",
    "Times New Roman",
    "DejaVu Serif",
];

/// Typst tries emoji faces before searching the book if its default serif
/// is absent. Those faces also contain ordinary digits for keycaps (#3165).
/// Prefer an Office serif, then another text face in the effective book.
pub(super) fn substitute_default_text_family(book: &typst::text::FontBook) -> Option<&str> {
    if book.contains_family(&crate::defaults::TYPST_DEFAULT_FONT_FAMILY.to_ascii_lowercase()) {
        return None;
    }

    WORD_SERIF_SUBSTITUTES
        .iter()
        .copied()
        .chain([crate::bundled_fonts::NOTO_SERIF_FAMILY])
        .chain(SANS_SERIF_SUBSTITUTES.iter().copied())
        .chain([crate::bundled_fonts::NOTO_SANS_FAMILY])
        .chain(book.families().map(|(family, _)| family))
        .find(|family| {
            // Custom families and subset fonts need a coverage check too.
            book.select(&family.to_lowercase(), typst::text::FontVariant::default())
                .and_then(|index| book.info(index))
                .is_some_and(|face| {
                    ('A'..='Z')
                        .chain('a'..='z')
                        .chain('0'..='9')
                        .all(|c| face.coverage.contains(u32::from(c)))
                })
        })
}

const WORD_MONOSPACE_SUBSTITUTES: &[&str] = &[
    "Courier New",
    "Liberation Mono",
    "Cousine",
    "DejaVu Sans Mono",
    "Noto Sans Mono",
];

/// The class a family belongs to, and so the generic chain its own chain ends
/// on.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum FamilyClass {
    SansSerif,
    Serif,
    Monospace,
}

impl FamilyClass {
    /// The faces that keep the class when nothing closer to the family is
    /// installed.
    fn substitutes(self) -> &'static [&'static str] {
        match self {
            Self::SansSerif => SANS_SERIF_SUBSTITUTES,
            Self::Serif => SERIF_SUBSTITUTES,
            Self::Monospace => MONOSPACE_SUBSTITUTES,
        }
    }

    /// The faces that `application` itself takes for a missing family of this
    /// class, where they were measured.
    fn substitutes_of(self, application: Application) -> Option<&'static [&'static str]> {
        match (application, self) {
            (Application::Word, Self::SansSerif) => Some(WORD_SANS_SERIF_SUBSTITUTES),
            (Application::Word, Self::Serif) => Some(WORD_SERIF_SUBSTITUTES),
            (Application::Word, Self::Monospace) => Some(WORD_MONOSPACE_SUBSTITUTES),
            // PowerPoint prints even a fixed-pitch family in Calibri. Here it
            // stays fixed-pitch, so that columns of code stay aligned.
            (Application::PowerPoint, Self::SansSerif | Self::Serif) => {
                Some(WORD_SANS_SERIF_SUBSTITUTES)
            }
            _ => None,
        }
    }
}

/// The Office application a document belongs to.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub(crate) enum Application {
    Word,
    PowerPoint,
    Excel,
    /// A document without a page, or a flow document without the compatibility
    /// mode that the DOCX parser states.
    #[default]
    Unknown,
}

impl Application {
    fn of(document: &Document) -> Self {
        if document.styles.word_compatibility_mode.is_some() {
            return Self::Word;
        }
        match document.pages.first() {
            Some(Page::Fixed(_)) => Self::PowerPoint,
            Some(Page::Sheet(_)) => Self::Excel,
            _ => Self::Unknown,
        }
    }

    /// The class of a missing family that neither the document nor the name of
    /// the family tells. Excel for Mac 16.118 prints Times New Roman for plain
    /// text in it, and Helvetica Bold for bold text.
    fn default_class(self) -> Option<FamilyClass> {
        match self {
            Self::Word | Self::Excel => Some(FamilyClass::Serif),
            Self::PowerPoint => Some(FamilyClass::SansSerif),
            Self::Unknown => None,
        }
    }
}

impl From<DeclaredFontClass> for FamilyClass {
    fn from(class: DeclaredFontClass) -> Self {
        match class {
            DeclaredFontClass::SansSerif => Self::SansSerif,
            DeclaredFontClass::Monospace => Self::Monospace,
            DeclaredFontClass::Serif => Self::Serif,
        }
    }
}

thread_local! {
    static ACTIVE_FONT_CONTEXT: RefCell<Option<FontSearchContext>> = const { RefCell::new(None) };
    static DOCUMENT_FONTS: RefCell<DocumentFonts> = RefCell::new(DocumentFonts::default());
}

/// What the document being converted says about its fonts, keyed by lowercased
/// family name.
#[derive(Default)]
struct DocumentFonts {
    /// A face that states its class outranks any guess drawn from its name
    /// (issue #891).
    classes: HashMap<String, DeclaredFontClass>,
    alternate_names: HashMap<String, String>,
    application: Application,
}

/// Run `operation` with what `document` says about its fonts.
pub(crate) fn with_fonts_of<T>(document: &Document, operation: impl FnOnce() -> T) -> T {
    with_document_fonts(Application::of(document), &document.styles, operation)
}

/// Run `operation` with what the `styles` of a document of `application` say about
/// its fonts.
fn with_document_fonts<T>(
    application: Application,
    styles: &StyleSheet,
    operation: impl FnOnce() -> T,
) -> T {
    /// Puts the fonts of the document around a nested render back, also after
    /// a panic.
    struct Restore(DocumentFonts);
    impl Drop for Restore {
        fn drop(&mut self) {
            DOCUMENT_FONTS.set(std::mem::take(&mut self.0));
        }
    }

    let _restore = Restore(DOCUMENT_FONTS.replace(DocumentFonts {
        classes: styles.declared_font_classes.clone(),
        alternate_names: styles.alternate_font_names.clone(),
        application,
    }));
    operation()
}

/// The class the document itself declared for a family, if it declared one.
fn declared_class(normalized_family: &str) -> Option<FamilyClass> {
    DOCUMENT_FONTS.with_borrow(|fonts| {
        fonts
            .classes
            .get(normalized_family)
            .copied()
            .map(FamilyClass::from)
    })
}

fn application() -> Application {
    DOCUMENT_FONTS.with_borrow(|fonts| fonts.application)
}

/// The other name the document gives for `font_family`, if any.
fn alternate_name(font_family: &str) -> Option<String> {
    DOCUMENT_FONTS.with_borrow(|fonts| {
        fonts
            .alternate_names
            .get(&font_family.trim().to_ascii_lowercase())
            .cloned()
    })
}

/// `font_family` as the key of a cache that outlives the conversion: two
/// documents can name the same missing family and ask for different faces.
pub(crate) fn family_cache_key(font_family: &str) -> String {
    let mut key: String = font_family.to_lowercase();
    DOCUMENT_FONTS.with_borrow(|fonts| {
        let family: &str = font_family.trim();
        let stated: String = family.to_ascii_lowercase();
        let alternate_name: Option<&String> = fonts.alternate_names.get(&stated);
        let class: Option<&DeclaredFontClass> = fonts.classes.get(&stated);
        if fonts.application != Application::Unknown || alternate_name.is_some() || class.is_some()
        {
            key.push_str(&format!(
                "\n{:?} {class:?} {alternate_name:?}",
                fonts.application
            ));
        }
    });
    key
}

pub(crate) fn normalized_lookup_key(font_family: &str) -> String {
    match alias_family(font_family) {
        Some(english_name) => english_name.to_ascii_lowercase(),
        None => font_family.trim().to_ascii_lowercase(),
    }
}

/// The name this module's tables use for a family that a document names in
/// another way.
///
/// OOXML files often state the localized name of an East Asian font. Where the
/// font is installed, its own name table answers for that name
/// ([`FontSearchContext::family_stating_name`]). This table is for a host
/// without the font, where the substitutes and the class of the family still
/// have to be found. Full-width letters are read as ASCII ones, because
/// `ＭＳ 明朝` is the name the font itself states.
fn alias_family(font_family: &str) -> Option<&'static str> {
    const PRETENDARD: &str = "Pretendard";
    let font_family: &str = font_family.trim();
    // Called for every font lookup, nearly always with a name in ASCII.
    let ascii_folded: Cow<'_, str> = if font_family.is_ascii() {
        Cow::Borrowed(font_family)
    } else {
        Cow::Owned(font_family.chars().map(fold_full_width).collect())
    };
    if ascii_folded
        .get(..PRETENDARD.len())
        .is_some_and(|start| start.eq_ignore_ascii_case(PRETENDARD))
    {
        return (ascii_folded.len() > PRETENDARD.len()).then_some(PRETENDARD);
    }
    match ascii_folded.as_ref() {
        "맑은 고딕" => Some("Malgun Gothic"),
        "굴림" => Some("Gulim"),
        "돋움" => Some("Dotum"),
        "바탕" => Some("Batang"),
        "궁서" => Some("Gungsuh"),
        "나눔고딕" | "나눔 고딕" => Some("Nanum Gothic"),
        "나눔명조" | "나눔 명조" => Some("Nanum Myeongjo"),
        "MS 고딕" | "MS ゴシック" => Some("MS Gothic"),
        "MS Pゴシック" => Some("MS PGothic"),
        "MS 명조" | "MS 明朝" => Some("MS Mincho"),
        "MS P明朝" => Some("MS PMincho"),
        "メイリオ" => Some("Meiryo"),
        "游ゴシック" => Some("Yu Gothic"),
        "游明朝" => Some("Yu Mincho"),
        "微软雅黑" => Some("Microsoft YaHei"),
        "宋体" | "宋體" => Some("SimSun"),
        _ => None,
    }
}

/// A full-width form of an ASCII character as that character.
fn fold_full_width(character: char) -> char {
    /// `！` to `～`, which stand in the order of `!` to `~`.
    const FULL_WIDTH_FORMS: std::ops::RangeInclusive<char> = '\u{FF01}'..='\u{FF5E}';
    const IDEOGRAPHIC_SPACE: char = '\u{3000}';
    match character {
        IDEOGRAPHIC_SPACE => ' ',
        _ if FULL_WIDTH_FORMS.contains(&character) => {
            char::from_u32(character as u32 - 0xFF01 + 0x21).unwrap_or(character)
        }
        _ => character,
    }
}

/// The family name Typst indexes a face under: the name-table family with its
/// style suffixes trimmed.
///
/// A port of typst-library's private `typographic_family`, kept byte-for-byte
/// in its suffix, modifier and separator lists. Its job is to trim a *request*
/// the way the book trimmed the *face*: `calibril.ttf` declares `Calibri
/// Light` and is registered as `Calibri` at weight 300, so a lookup keyed on
/// `Calibri Light` finds nothing even where Office ships the face. A trailing
/// suffix only counts when a separator precedes it, so `CalibriLight` and
/// `Blackadder ITC` stay whole (issue #1286).
pub(crate) fn typographic_family(family: &str) -> &str {
    const SEPARATORS: [char; 3] = [' ', '-', '_'];
    const MODIFIERS: &[&str] = &[
        "extra", "ext", "ex", "x", "semi", "sem", "sm", "demi", "dem", "ultra",
    ];
    #[rustfmt::skip]
    const SUFFIXES: &[&str] = &[
        "normal", "italic", "oblique", "slanted",
        "thin", "th", "hairline", "light", "lt", "regular", "medium", "med",
        "md", "bold", "bd", "demi", "extb", "black", "blk", "bk", "heavy",
        "narrow", "condensed", "cond", "cn", "cd", "compressed", "expanded", "exp",
        "vf", "var", "variable",
    ];

    let family: &str = family.trim().trim_start_matches('.');
    let lower: String = family.to_ascii_lowercase();
    let mut len: usize = usize::MAX;
    let mut trimmed: &str = lower.as_str();

    while trimmed.len() < len {
        len = trimmed.len();

        let mut tail: &str = trimmed;
        let mut shortened: bool = false;
        while let Some(rest) = SUFFIXES.iter().find_map(|suffix| tail.strip_suffix(suffix)) {
            shortened = true;
            tail = rest;
        }
        if !shortened {
            break;
        }

        if let Some(rest) = tail.strip_suffix(SEPARATORS) {
            trimmed = rest;
            tail = rest;
        }

        if let Some(rest) = MODIFIERS
            .iter()
            .find_map(|modifier| tail.strip_suffix(modifier))
            && let Some(stripped) = rest.strip_suffix(SEPARATORS)
        {
            trimmed = stripped;
        }
    }

    &family[..len]
}

/// The weight a family name states in its style suffix, as the member of the
/// base family it denotes: `Calibri Light` is `Calibri` at 300, `Segoe UI
/// Semibold` is `Segoe UI` at 600, `Arial Black` is `Arial` at 900.
///
/// Only the suffix counts, and only a weight suffix: a stretch such as `Arial
/// Narrow` states no weight, and a weight word inside the name — `Blackadder
/// ITC`, `Lightning Sans` — names a family, not a member of one.
///
/// TODO(no Typst name for 350): `Semilight` and `Demilight` are trimmed by the
/// book but have no named weight the emitter can state, so they answer `None`
/// and keep the pre-#1286 behaviour.
pub(crate) fn weight_stated_by_family_name(font_family: &str) -> Option<FontWeight> {
    let requested: &str = font_family.trim();
    let base_family: &str = typographic_family(requested);
    if base_family.len() >= requested.len() {
        return None;
    }
    let suffix: String = requested[base_family.len()..]
        .chars()
        .filter(|character| !matches!(character, ' ' | '-' | '_'))
        .map(|character| character.to_ascii_lowercase())
        .collect();
    Some(match suffix.as_str() {
        "thin" | "hairline" => FontWeight::THIN,
        "extralight" | "ultralight" => FontWeight::EXTRALIGHT,
        "light" => FontWeight::LIGHT,
        "medium" => FontWeight::MEDIUM,
        "semibold" | "demibold" | "demi" => FontWeight::SEMIBOLD,
        "bold" => FontWeight::BOLD,
        "extrabold" | "ultrabold" | "extb" => FontWeight::EXTRABOLD,
        "black" | "heavy" => FontWeight::BLACK,
        _ => return None,
    })
}

/// The width a family name states in its style suffix, as the member of the
/// base family it denotes: `Arial Narrow` is `Arial` at 75%, `Aptos Narrow`
/// is `Aptos` condensed, `Noto Sans SemiCondensed` is `Noto Sans` at 87.5%.
///
/// The book files a width member under its base family at the stretch its
/// OS/2 `usWidthClass` declares, so the suffixed name is never a family key
/// and the member is reachable only through the base family at that width.
/// Selection takes the nearest stretch, so `Aptos-Narrow.ttf`, which declares
/// semi-condensed, still answers a condensed request.
///
/// Only a pure width suffix counts: `Arial Narrow Bold` states both and is
/// left alone, as before.
pub(crate) fn stretch_stated_by_family_name(font_family: &str) -> Option<FontStretch> {
    let requested: &str = font_family.trim();
    let base_family: &str = typographic_family(requested);
    if base_family.len() >= requested.len() {
        return None;
    }
    let suffix: String = requested[base_family.len()..]
        .chars()
        .filter(|character| !matches!(character, ' ' | '-' | '_'))
        .map(|character| character.to_ascii_lowercase())
        .collect();
    Some(match suffix.as_str() {
        "ultracondensed" => FontStretch::ULTRA_CONDENSED,
        "extracondensed" => FontStretch::EXTRA_CONDENSED,
        "narrow" | "condensed" | "cond" | "cn" | "cd" => FontStretch::CONDENSED,
        "semicondensed" | "semicond" => FontStretch::SEMI_CONDENSED,
        "semiexpanded" => FontStretch::SEMI_EXPANDED,
        "expanded" | "exp" => FontStretch::EXPANDED,
        "extraexpanded" => FontStretch::EXTRA_EXPANDED,
        "ultraexpanded" => FontStretch::ULTRA_EXPANDED,
        _ => return None,
    })
}

/// Index into `book` of the face that carries `font_family` as its own name,
/// when the request names a weight member and has not been asked for a heavier
/// one.
///
/// Nearest-weight selection reaches a weight member only while the member
/// agrees with its own name. Word's `GillSansUltraBold.ttf` does not: it is
/// named `Gill Sans Ultra Bold` and declares `usWeightClass` 400, and the book
/// files it under `Gill Sans` beside a Bold member at 700. Against the
/// EXTRABOLD [`weight_stated_by_family_name`] reads off the request, Bold
/// scores a weight distance of 100 and the face the name denotes scores 400, so
/// the search can never land on it: twelve single-spaced 20pt paragraphs
/// advanced 23.154pt — Gill Sans Bold's line box — against a native Word 16
/// export's 24.916pt, Gill Sans UltraBold's own (issue #1836). The face's own
/// `name` table is then the only thing that identifies it.
///
/// Answers `None` unless the request states a weight in its suffix *and* the
/// composed `variant` still asks for exactly that weight. A run that states a
/// heavier weight on top of the name has escalated past the member the name
/// denotes — a bold cell in `Segoe UI Semibold` paints the family's Bold
/// member, so it must measure that member and not Semibold — and that case
/// belongs to the nearest-weight search over the whole base family, as before
/// (issue #1643).
///
/// `face` opens the face at an index; the book alone cannot answer, because it
/// stores only the *trimmed* family name.
pub(crate) fn member_carrying_requested_name(
    book: &typst::text::FontBook,
    font_family: &str,
    variant: typst::text::FontVariant,
    face: impl Fn(usize) -> Option<typst::text::Font>,
) -> Option<usize> {
    let requested: &str = font_family.trim();
    if weight_stated_by_family_name(requested) != Some(variant.weight) {
        return None;
    }
    let requested_name: String = requested.to_lowercase();
    let base_family_key: String = typographic_family(requested).to_lowercase();
    let named: Vec<usize> = book
        .select_family(&base_family_key)
        .filter(|&index| {
            face(index).is_some_and(|font| declares_family_name(&font, &requested_name))
        })
        .collect();
    let scoped: Vec<typst::text::FontInfo> = named
        .iter()
        .filter_map(|&index| book.info(index))
        .map(scoped_info)
        .collect();
    if scoped.len() != named.len() || scoped.is_empty() {
        return None;
    }
    // One name is shared by a whole style group — `Calibri Light` names both
    // the upright and the italic face — so the variant still decides between
    // them, and Typst's own scorer is what decides it everywhere else.
    let index: usize =
        typst::text::FontBook::from_infos(scoped).select(SCOPED_FAMILY_KEY, variant)?;
    named.get(index).copied()
}

/// The family key [`member_carrying_requested_name`] files every candidate
/// under, so the scoped book holds exactly one family and its selected index
/// is an index into the candidate list.
const SCOPED_FAMILY_KEY: &str = "scoped";

/// `info` refiled under [`SCOPED_FAMILY_KEY`], with its coverage dropped.
///
/// Coverage is the expensive field and `FontBook::select` never reads it — only
/// `select_fallback`, which scores by the text it has to shape, does.
fn scoped_info(info: &typst::text::FontInfo) -> typst::text::FontInfo {
    typst::text::FontInfo {
        family: SCOPED_FAMILY_KEY.to_string(),
        variant: info.variant,
        flags: info.flags,
        axes: info.axes.clone(),
        coverage: typst::text::Coverage::from_vec(Vec::new()),
    }
}

/// Whether `font` declares `family_name` (already lowercased) as its own
/// `name` table family.
///
/// Every family record is read rather than the first, because a face can carry
/// both a Macintosh and a Windows copy and only one of them may decode. A
/// record in a legacy code page that carries a non-ASCII byte stays unreadable
/// — see [`declared_family_names`] — and the caller then falls back to the
/// nearest-weight search.
fn declares_family_name(font: &typst::text::Font, family_name: &str) -> bool {
    declared_family_names_of_font(font)
        .iter()
        .any(|name| name.to_lowercase() == family_name)
}

/// The family a face declares in its own `name` table (ID 1), trimmed.
///
/// The first record that decodes is taken, because that is the record Typst
/// itself read to derive the face's family — the two answers are then the same
/// string, one trimmed of its style suffixes and one not.
pub(crate) fn declared_family_name(font: &typst::text::Font) -> Option<String> {
    declared_family_names_of_font(font).into_iter().next()
}

/// Every `name` table family (ID 1) a face declares, trimmed, in table order.
///
/// Read straight off the face rather than through
/// [`super::pdf::measured_instance`], because instantiating a face builds a
/// rustybuzz face and memoizes it. Refiling only needs names for collision
/// candidates — families with repeated variants — so opening full faces would
/// pin each inspected candidate in the memo cache for no benefit.
pub(crate) fn declared_family_names(names: ttf_parser::name::Names<'_>) -> Vec<String> {
    /// `name` table record holding the font family name.
    const FAMILY_NAME_ID: u16 = 1;
    names
        .into_iter()
        .filter(|name| name.name_id == FAMILY_NAME_ID)
        .filter_map(|name| {
            // A face can carry both a Macintosh and a Windows copy of its
            // name, and `ttf_parser` decodes only the Unicode encodings.
            // `GillSans.ttc`'s members carry the Macintosh record alone, so
            // without a fallback the family that owns the `Gill Sans` key
            // reads as nameless and the intruder filed beside it cannot be
            // told apart from it (issue #1837).
            //
            // The fallback reads an undecodable record only while every byte
            // is ASCII, where Mac OS Roman and the legacy Windows code pages
            // all agree with it. A family name that needs one of those code
            // pages stays unreadable, and its face is then left exactly where
            // the book filed it.
            name.to_string()
                .or_else(|| name.name.is_ascii().then(|| ascii_string(name.name)))
        })
        .map(|name| name.trim().to_string())
        .filter(|name| !name.is_empty())
        .collect()
}

/// [`declared_family_names`] for a loaded face.
pub(crate) fn declared_family_names_of_font(font: &typst::text::Font) -> Vec<String> {
    ttf_parser::Face::parse(font.data(), font.index())
        .map(|face| declared_family_names(face.names()))
        .unwrap_or_default()
}

/// `bytes`, every one of which is ASCII, as a string.
fn ascii_string(bytes: &[u8]) -> String {
    bytes.iter().map(|&byte| byte as char).collect()
}

/// Refile suffix-trimmed faces when their shared family key is ambiguous.
/// Answers how many faces moved.
///
/// Typst keys its book on `name` ID 1 with style suffixes trimmed, so Word's
/// `GillSansUltraBold.ttf` — whose own name is `Gill Sans Ultra Bold` — is
/// filed under `Gill Sans` beside the `GillSans.ttc` members that carry that
/// name themselves. It declares `usWeightClass` 400, the class Gill Sans
/// Regular declares, so the two score an identical weight distance and
/// [`typst::text::FontBook`] keeps whichever the scan pushed first. Book order
/// alone then decided which of two unrelated designs a document got: twelve
/// single-spaced 20pt paragraphs naming plain `Gill Sans` were painted and
/// paced in Ultra Bold, 24.922pt lines against a native Word 16 export's
/// 22.975pt (issue #1837).
///
/// For a repeated-variant family, when a face declares the key only a name
/// group tied at the owner's variant moves; the key stays available to family
/// requests. When no face claims the key, every suffix-trimmed group moves
/// under its declared name, leaving bare-family requests to the ordinary
/// fallback and member-name requests to the named face. This matches Word's
/// native behavior for Franklin Gothic and Arial Rounded MT (issue #1935).
///
/// A family with an owner but no repeated variant is left alone: `calibril.ttf`
/// is filed as `Calibri` at 300 against Calibri's own 400, and nearest-weight
/// selection can already distinguish them — which is how `Calibri Light` has
/// reached its member since issue #1286. Names that do not trim back to the
/// family key remain untouched because Typst may have filed them there through
/// a name-table exception rather than suffix trimming.
///
/// The whole name group moves together, not just the tied face. A family whose
/// upright intruder ties and whose italic sibling does not would otherwise be
/// split, and a request for the intruder's name would land on the italic as its
/// only member.
///
/// `declared_family` reads a face's own name by index; the book alone cannot
/// answer, because it stores only the trimmed family.
pub(crate) fn refile_faces_shadowing_their_family(
    infos: &mut [typst::text::FontInfo],
    declared_family: impl Fn(usize) -> Option<String>,
) -> usize {
    let mut members_by_key: BTreeMap<String, Vec<usize>> = BTreeMap::new();
    for (index, info) in infos.iter().enumerate() {
        members_by_key
            .entry(info.family.trim().to_lowercase())
            .or_default()
            .push(index);
    }

    let mut moves: Vec<(usize, String)> = Vec::new();
    for (family_key, members) in &members_by_key {
        // Reading a face's name means reading its file, so the collision the
        // rule is about — two members one key and one variant cannot tell
        // apart — gates the expensive step. A family whose members all sit at
        // distinct variants is answered by nearest-weight selection already.
        if members.len() < 2 || !holds_repeated_variant(infos, members) {
            continue;
        }

        let declared: Vec<Option<String>> = members
            .iter()
            .map(|&index| declared_family(index))
            .collect();
        let owned_variants: HashSet<typst::text::FontVariant> = members
            .iter()
            .zip(&declared)
            .filter(|(_, name)| {
                name.as_deref()
                    .is_some_and(|name| name.to_lowercase() == *family_key)
            })
            .map(|(&index, _)| infos[index].variant)
            .collect();
        let mut group_members: BTreeMap<String, Vec<usize>> = BTreeMap::new();
        let mut group_name: BTreeMap<String, String> = BTreeMap::new();
        for (&index, name) in members.iter().zip(&declared) {
            let Some(name) = name else { continue };
            let key: String = name.to_lowercase();
            // A name that does not trim back to the key was filed under it by
            // Typst's PostScript-name exception table rather than by the
            // trimmer, and refiling would undo that deliberate override.
            if key == *family_key || typographic_family(name).to_lowercase() != *family_key {
                continue;
            }
            group_name
                .entry(key.clone())
                .or_insert_with(|| name.clone());
            group_members.entry(key).or_default().push(index);
        }

        for (key, group) in group_members {
            let should_refile = owned_variants.is_empty()
                || group
                    .iter()
                    .any(|&index| owned_variants.contains(&infos[index].variant));
            if !should_refile {
                continue;
            }
            let name: &String = &group_name[&key];
            moves.extend(group.into_iter().map(|index| (index, name.clone())));
        }
    }

    let moved: usize = moves.len();
    for (index, family) in moves {
        debug!(
            face = index,
            from = %infos[index].family,
            to = %family,
            "refiled a face shadowing another design's family",
        );
        infos[index].family = family;
    }
    moved
}

/// Whether two of `members` sit at the very same variant, so the family key
/// and a variant together cannot tell them apart.
fn holds_repeated_variant(infos: &[typst::text::FontInfo], members: &[usize]) -> bool {
    let mut seen: Vec<typst::text::FontVariant> = Vec::with_capacity(members.len());
    for &index in members {
        let variant: typst::text::FontVariant = infos[index].variant;
        if seen.contains(&variant) {
            return true;
        }
        seen.push(variant);
    }
    false
}

/// The base family a weight-suffixed request has to reach for its member:
/// `Some("Calibri")` for `Calibri Light`, `None` for a name stating no
/// weight.
/// The family a variable-font request is filed under: typst 0.15 trims
/// `Variable`, `Var` and `VF` from a face's family, so `Pretendard Variable` is
/// indexed as `Pretendard`. Unlike a weight suffix, the suffix names the face
/// the request means, not another member of its family.
fn variable_font_base_family(font_family: &str) -> Option<&str> {
    let requested: &str = font_family.trim();
    let base_family: &str = typographic_family(requested);
    if base_family.len() >= requested.len() {
        return None;
    }
    let suffix: String = requested[base_family.len()..]
        .chars()
        .filter(|character| !matches!(character, ' ' | '-' | '_'))
        .map(|character| character.to_ascii_lowercase())
        .collect();
    matches!(suffix.as_str(), "variable" | "var" | "vf").then_some(base_family)
}

fn weight_member_base_family(font_family: &str) -> Option<&str> {
    weight_stated_by_family_name(font_family)?;
    Some(typographic_family(font_family.trim()))
}

/// The base family a width-suffixed request has to reach for its member:
/// `Some("Arial")` for `Arial Narrow`, `None` for a name stating no width.
fn width_member_base_family(font_family: &str) -> Option<&str> {
    stretch_stated_by_family_name(font_family)?;
    Some(typographic_family(font_family.trim()))
}

/// What a candidate list is being built for.
///
/// The two answers differ only in the generic class tail. Painting wants it:
/// Typst walks the list per glyph, so a face of the family's own class beats
/// whatever face Typst would take by itself. Reading a family's *metrics*
/// does not — [`family_candidates`] takes the numbers of the first candidate
/// that resolves, whole, and a generic class face's numbers are not the
/// family's. A fit-to-page sheet whose Normal font is `Trebuchet MS` re-scaled
/// by 13% on a host without Ubuntu once the tail handed its column unit
/// Liberation Sans's digit advance, and a Korean footer on a host without a
/// Korean font reported a Latin line box (issue #1213).
///
/// A weight-suffixed request's base family is *not* one of those differences:
/// both chains carry it, because the resolver walks them at the weight the
/// name states and so lands on the same member (issue #1643).
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum ChainPurpose {
    /// Choosing the faces Typst paints with.
    Paint,
    /// Resolving one face to read its metrics from.
    Metrics,
}

fn fallback_candidates(
    font_family: &str,
    context: Option<&FontSearchContext>,
    purpose: ChainPurpose,
) -> Vec<String> {
    let mut candidates: Vec<String> = Vec::new();
    let requested = font_family.trim();

    // Typst never finds a family called `Calibri Light`: the book holds that
    // face as `Calibri` at 300. Both chains follow the base family so the
    // weight the run states lands on the member it names — the resolver walks
    // this list at that weight, so a metrics lookup reads the same face the
    // paint chain shapes with rather than the family's regular member (issues
    // #1286 and #1643). A variable-font suffix, which typst 0.15 trims too,
    // names the very face requested, so both follow it as well. A width
    // member — `Arial Narrow`, filed as `Arial` at 75% — is reached the same
    // way, at the stretch the run states beside the list.
    let base_family: Option<&str> = variable_font_base_family(requested)
        .or_else(|| weight_member_base_family(requested))
        .or_else(|| {
            width_member_base_family(requested)
                .filter(|_| requested_family_leads(requested, context))
        });
    if let Some(base_family) = base_family {
        candidates.push(base_family.to_string());
    }

    if let Some(alias) = alias_family(requested)
        && !alias.eq_ignore_ascii_case(requested)
        && !candidates
            .iter()
            .any(|candidate| candidate.eq_ignore_ascii_case(alias))
    {
        candidates.push(alias.to_string());
    }

    let push_alternate_name = |candidates: &mut Vec<String>| {
        if let Some(alternate_name) = alternate_name(requested)
            && !candidates
                .iter()
                .any(|candidate| candidate.eq_ignore_ascii_case(&alternate_name))
        {
            candidates.push(alternate_name);
        }
    };

    // Rank the family's own substitutes by source, then rank the generic class
    // tail separately. The tail is a last resort and must never jump ahead of
    // a metric-compatible stand-in merely because its file came from a
    // higher-priority search path (issue #1213).
    let normalized_family: String = normalized_lookup_key(requested);
    let append_ranked_group = |candidates: &mut Vec<String>, group: &'static [&'static str]| {
        let mut ordered: Vec<&'static str> = Vec::new();
        for sub in group.iter().copied() {
            let already_named: bool = sub.eq_ignore_ascii_case(requested)
                || candidates
                    .iter()
                    .any(|candidate| candidate.eq_ignore_ascii_case(sub))
                || ordered.iter().any(|kept| kept.eq_ignore_ascii_case(sub));
            if !already_named {
                ordered.push(sub);
            }
        }

        let mut ranked: Vec<(u8, usize, &'static str)> = ordered
            .iter()
            .enumerate()
            .map(|(index, sub)| {
                let rank = context.map(|ctx| ctx.family_source_rank(sub)).unwrap_or(2);
                (rank, index, *sub)
            })
            .collect();
        ranked.sort_by_key(|(rank, index, _)| (*rank, *index));
        candidates.extend(ranked.into_iter().map(|(_, _, sub)| sub.to_string()));
    };

    let own_substitutes: &'static [&'static str] = substitutes(requested).unwrap_or(&[]);
    if table_entry(&normalized_family).is_some() {
        // The table is chosen for the look of the face itself, which the author's
        // Word most likely had; the alternate name only for a host without it.
        append_ranked_group(&mut candidates, own_substitutes);
        push_alternate_name(&mut candidates);
    } else {
        push_alternate_name(&mut candidates);
        // The application's own order, wherever the files came from.
        let group_size: usize = if has_measured_substitutes(&normalized_family) {
            1
        } else {
            own_substitutes.len().max(1)
        };
        for group in own_substitutes.chunks(group_size) {
            append_ranked_group(&mut candidates, group);
        }
    }
    if purpose == ChainPurpose::Paint {
        append_ranked_group(&mut candidates, class_tail(&normalized_family));
    }

    candidates
}

/// The substitution table's entry for a family it lists: the class the family
/// belongs to, and the faces that stand in for it, in preference order.
///
/// The class travels with the faces because a chain of real fonts can run out.
/// Every name here is a font a host may simply not have, and once the last one
/// is missing the family has nothing left — see [`class_tail`] (issue #1213).
fn table_entry(normalized_family: &str) -> Option<(FamilyClass, &'static [&'static str])> {
    use FamilyClass::{Monospace, SansSerif, Serif};
    Some(match normalized_family {
        "calibri" => (SansSerif, &["Carlito", "Liberation Sans"]),
        // LibreOffice 25.2 resolves the unembedded Aptos footer in the Office
        // poster fixture to Noto Sans 2.015. The paint-chain builder also
        // suppresses an incidental host Aptos while preserving a caller- or
        // package-provided face (issue #1463).
        "aptos" => (SansSerif, &["Noto Sans"]),
        // The Gift Budget workbook from issue #982 declares Segoe UI but does
        // not embed it. A host without that proprietary face used Typst's
        // Libertinus Serif default, changing the native instruction panel's
        // wrap boundaries. Reuse the bundled, reproducible sans face instead
        // of making this result depend on the host font book (issue #1472).
        "segoe ui" => (SansSerif, &["Selawik"]),
        // `Calibri Light` is the `majorHAnsi` face of every Office theme since
        // 2013, so it is the face every built-in `Heading N` resolves to. It
        // needs its own entry even where Office ships it: Typst keys its font
        // book on the family name with style suffixes trimmed, so `calibril.ttf`
        // is indexed under `Calibri` at weight 300 and the stated name matches
        // nothing. Without an entry the run got no chain and, through
        // `best_face`, no metrics either — so `word_line_height_settings` left
        // a theme-headed paragraph on Typst's glyph-tight line box and the gap
        // below the heading came out a descender short (issue #1197).
        //
        // `Calibri` leads because the light member declares Calibri's own hhea
        // line — both are 1950/-550/0 on 2048 upem — so it reproduces the line
        // box either way. Since #1643 the chain builder adds `Calibri` to both
        // chains for every weight-suffixed name, and the resolver picks the 300
        // member off it; this entry stays because it also orders the substitutes
        // a host without Calibri falls back on.
        "calibri light" => (SansSerif, &["Calibri", "Carlito", "Liberation Sans"]),
        "carlito" => (SansSerif, &["Calibri", "Liberation Sans", "Arimo", "Arial"]),
        "cambria" => (Serif, &["Caladea", "Liberation Serif"]),
        // Typst's own math font: equations need its layout table, and text in this
        // face is mostly math signs, which the substitutes of Cambria lack.
        "cambria math" => (Serif, &["New Computer Modern Math"]),
        "arial" => (SansSerif, &["Liberation Sans", "Arimo"]),
        "times new roman" => (Serif, &["Liberation Serif", "Tinos"]),
        // The same pair the other way round. LibreOffice writes `Liberation
        // Serif` into every document it authors with the default style, and
        // the name carries no class token this table's inference reads, so
        // the family had no chain at all: `substitutes` answered `None` and
        // the run degraded through whatever else its paragraph named. Times
        // New Roman leads because Liberation Serif is its metric twin by
        // design, which is also the face Word substitutes when Liberation
        // Serif is absent (issue #1707).
        "liberation serif" => (Serif, &["Times New Roman", "Tinos"]),
        // Liberation Sans and Mono are metric-compatible LibreOffice faces for
        // Office's Arial and Courier New. When a host lacks them, lead with the
        // corresponding metric twin rather than the broader class fallback
        // (issue #1911).
        "liberation sans" => (SansSerif, &["Arial", "Arimo"]),
        "liberation mono" => (Monospace, &["Courier New", "Cousine"]),
        "courier new" => (Monospace, &["Liberation Mono", "Cousine"]),
        "comic sans ms" => (SansSerif, &["Comic Neue"]),
        "verdana" => (SansSerif, &["DejaVu Sans"]),
        // Tahoma is Verdana's narrower sibling, so it takes Arial's chain, not
        // Verdana's. Over the lines a Word export set in Tahoma 10 in the
        // docxide-pdf cases of issue #2235, Liberation Sans runs 2.9% wide and
        // DejaVu Sans 13.2%. LibreOffice's VCL.xcu also substitutes Tahoma with
        // Arial-metric faces, and docxide-pdf paints it in Liberation Sans.
        "tahoma" => (SansSerif, &["Liberation Sans", "Arimo"]),
        "georgia" => (Serif, &["DejaVu Serif"]),
        "consolas" => (Monospace, &["Inconsolata"]),
        "trebuchet ms" => (SansSerif, &["Ubuntu"]),
        "impact" => (SansSerif, &["Oswald"]),
        // LibreOffice 25.2 resolves the unembedded display faces in the
        // Office poster template from issue #1458 to Noto Serif 2.015. Keep
        // those declarations on the same reproducible OFL face instead of
        // letting Typst fall through to its unrelated default serif.
        "avenir next lt pro" | "avenir next w1g medium" | "the hand black" => {
            (Serif, &["Noto Serif"])
        }
        "raleway" => (
            SansSerif,
            &[
                "Helvetica",
                "Arial",
                "Arial Unicode MS",
                "Apple SD Gothic Neo",
                "Noto Sans CJK KR",
                "Malgun Gothic",
                "Liberation Sans",
            ],
        ),
        "lato" => (
            SansSerif,
            &[
                "Helvetica",
                "Arial",
                "Arial Unicode MS",
                "Apple SD Gothic Neo",
                "Noto Sans CJK KR",
                "Malgun Gothic",
                "Liberation Sans",
            ],
        ),
        "pretendard" => (
            SansSerif,
            &[
                "Apple SD Gothic Neo",
                "Noto Sans CJK KR",
                "Malgun Gothic",
                "Arial Unicode MS",
                "Helvetica",
                "Arial",
                "Liberation Sans",
            ],
        ),
        // Korean font names → English equivalents + fallbacks
        "malgun gothic" => (
            SansSerif,
            &[
                "Malgun Gothic",
                "Apple SD Gothic Neo",
                "Noto Sans CJK KR",
                "Arial Unicode MS",
            ],
        ),
        "gulim" => (
            SansSerif,
            &[
                "Gulim",
                "Apple SD Gothic Neo",
                "Noto Sans CJK KR",
                "Malgun Gothic",
                "Arial Unicode MS",
            ],
        ),
        "dotum" => (
            SansSerif,
            &[
                "Dotum",
                "Apple SD Gothic Neo",
                "Noto Sans CJK KR",
                "Malgun Gothic",
                "Arial Unicode MS",
            ],
        ),
        "batang" => (
            Serif,
            &[
                "Batang",
                "Noto Serif CJK KR",
                "Apple Myungjo",
                "Arial Unicode MS",
            ],
        ),
        "gungsuh" => (
            Serif,
            &[
                "Gungsuh",
                "Noto Serif CJK KR",
                "Apple Myungjo",
                "Arial Unicode MS",
            ],
        ),
        "nanum gothic" => (
            SansSerif,
            &[
                "Nanum Gothic",
                "Apple SD Gothic Neo",
                "Noto Sans CJK KR",
                "Malgun Gothic",
                "Arial Unicode MS",
            ],
        ),
        "nanum myeongjo" => (
            Serif,
            &[
                "Nanum Myeongjo",
                "Noto Serif CJK KR",
                "Apple Myungjo",
                "Batang",
                "Arial Unicode MS",
            ],
        ),
        // Japanese font names → English equivalents + fallbacks
        "ms gothic" | "ms pgothic" => (
            SansSerif,
            &["MS Gothic", "Noto Sans CJK JP", "Hiragino Sans"],
        ),
        "ms mincho" | "ms pmincho" | "yu mincho" => (
            Serif,
            &["MS Mincho", "Noto Serif CJK JP", "Hiragino Mincho ProN"],
        ),
        "meiryo" => (SansSerif, &["Meiryo", "Noto Sans CJK JP", "Hiragino Sans"]),
        "yu gothic" => (
            SansSerif,
            &["Yu Gothic", "Noto Sans CJK JP", "Hiragino Sans"],
        ),
        // Chinese font names → English equivalents + fallbacks
        "microsoft yahei" => (
            SansSerif,
            &[
                "Microsoft YaHei",
                "Noto Sans CJK SC",
                "PingFang SC",
                "Arial Unicode MS",
            ],
        ),
        "simsun" => (
            Serif,
            &["SimSun", "Noto Serif CJK SC", "STSong", "Arial Unicode MS"],
        ),
        // Noto CJK families are common in documents authored on Linux or with
        // Google Fonts, but are rarely installed on macOS/Windows. Without a
        // chain the renderer emits a one-element font stack and Typst's own
        // fallback picks a regular-only face, silently dropping bold/italic.
        // Short names ("Noto Sans KR") are the Google Fonts per-language
        // builds of the same designs.
        "noto sans cjk kr" | "noto sans kr" => (
            SansSerif,
            &[
                "Noto Sans CJK KR",
                "Noto Sans KR",
                "Apple SD Gothic Neo",
                "Malgun Gothic",
                "Arial Unicode MS",
            ],
        ),
        "noto sans cjk sc" | "noto sans sc" => (
            SansSerif,
            &[
                "Noto Sans CJK SC",
                "Noto Sans SC",
                "PingFang SC",
                "Microsoft YaHei",
                "Apple SD Gothic Neo",
                "Arial Unicode MS",
            ],
        ),
        "noto sans cjk tc" | "noto sans tc" => (
            SansSerif,
            &[
                "Noto Sans CJK TC",
                "Noto Sans TC",
                "PingFang TC",
                "Microsoft JhengHei",
                "Arial Unicode MS",
            ],
        ),
        "noto sans cjk jp" | "noto sans jp" => (
            SansSerif,
            &[
                "Noto Sans CJK JP",
                "Noto Sans JP",
                "Hiragino Sans",
                "Yu Gothic",
                "Meiryo",
                "Arial Unicode MS",
            ],
        ),
        "noto serif cjk kr" | "noto serif kr" => (
            Serif,
            &[
                "Noto Serif CJK KR",
                "Noto Serif KR",
                "Apple Myungjo",
                "Batang",
                "Arial Unicode MS",
            ],
        ),
        "noto serif cjk sc" | "noto serif sc" => (
            Serif,
            &[
                "Noto Serif CJK SC",
                "Noto Serif SC",
                "STSong",
                "SimSun",
                "Arial Unicode MS",
            ],
        ),
        "noto serif cjk tc" | "noto serif tc" => (
            Serif,
            &["Noto Serif CJK TC", "Noto Serif TC", "Arial Unicode MS"],
        ),
        "noto serif cjk jp" | "noto serif jp" => (
            Serif,
            &[
                "Noto Serif CJK JP",
                "Noto Serif JP",
                "Hiragino Mincho ProN",
                "Yu Mincho",
                "Arial Unicode MS",
            ],
        ),
        "corbel" | "candara" => (SansSerif, SANS_SERIF_SUBSTITUTES),
        _ => return None,
    })
}

/// The class a family the table does not list states for itself: the class the
/// document declared for it, then a class token in its own name, then a
/// known-brand match on its first word.
///
/// The document's own declaration outranks anything read off the name (issue
/// #891). A family without any of these has the class that the application of
/// the document takes for it.
fn inferred_class(normalized_family: &str) -> Option<FamilyClass> {
    declared_class(normalized_family)
        // Monospace first: a name carrying both tokens, as "… Sans Mono"
        // does, is fixed-pitch.
        .or_else(|| {
            family_name_declares_monospace(normalized_family).then_some(FamilyClass::Monospace)
        })
        .or_else(|| {
            (family_name_declares_sans_serif(normalized_family)
                || family_name_is_known_sans_serif_brand(normalized_family))
            .then_some(FamilyClass::SansSerif)
        })
        .or_else(|| application().default_class())
}

/// Whether a family that the table does not list gets the faces that the
/// application of the document was seen to take.
fn has_measured_substitutes(normalized_family: &str) -> bool {
    inferred_class(normalized_family)
        .is_some_and(|class| class.substitutes_of(application()).is_some())
}

/// The generic chain a family's own substitutes end on when Typst paints with
/// them, so a family that exhausts them lands on its own class instead of on
/// whatever face the engine takes by itself (issue #1213).
///
/// Only a family the table lists has a tail to add. One the table does not
/// list is already answered with its class chain and nothing else, so there is
/// nothing left to append. See [`ChainPurpose`] for why a metrics lookup gets
/// no tail at all.
fn class_tail(normalized_family: &str) -> &'static [&'static str] {
    match table_entry(normalized_family) {
        Some((class, _)) => class.substitutes(),
        None => &[],
    }
}

/// Return metric- or family-class-compatible substitutes for a font family.
///
/// Returns `None` if no substitution is defined and the name provides no
/// reliable family-class signal. While a document of an Office application is
/// rendered, a family without such a signal gets the class that the application
/// takes for it, and the class-derived lists of a Word document, and those of a
/// PowerPoint one that are not fixed-pitch, start with the faces the application
/// takes itself.
///
/// The returned slice is ordered by preference. Explicit mappings preserve the
/// known family's intent; class-derived mappings preserve the class the
/// document declared for the family, or failing that the one its own name
/// suggests, except that a PowerPoint document gives a serif family the faces of
/// a sans-serif one, as PowerPoint does. The generic tail a listed family falls
/// back on once these are exhausted is [`class_tail`], which the chain builders
/// append; it stands in for the class rather than for the family, so it is not
/// reported here.
pub fn substitutes(font_family: &str) -> Option<&'static [&'static str]> {
    let normalized_family = normalized_lookup_key(font_family);
    if let Some((_, families)) = table_entry(&normalized_family) {
        return Some(families);
    }
    let class: FamilyClass = inferred_class(&normalized_family)?;
    Some(
        class
            .substitutes_of(application())
            .unwrap_or_else(|| class.substitutes()),
    )
}

/// OOXML may provide no usable family class beyond the requested name. A
/// standalone class token still lets a missing fixed-pitch face avoid Typst's
/// proportional default without mistaking brand names such as Monotype.
fn family_name_declares_monospace(normalized_family: &str) -> bool {
    normalized_family
        .split(|character: char| !character.is_ascii_alphanumeric())
        .any(|token| matches!(token, "mono" | "monospace" | "typewriter"))
}

/// A standalone class token marking the requested family as sans-serif.
///
/// Without this an unlisted sans family fell through to the document's default
/// face, which is a serif — a family-class error rather than the metric
/// difference a substitution normally costs (issue #848). Matching whole
/// tokens keeps brand names out of it, the same discipline
/// [`family_name_declares_monospace`] uses: `Sansation` and `Gothamist` are
/// not classified, `Microsoft Sans Serif` and `Franklin Gothic Demi` are.
///
/// `sans` is tested for its own sake, so `Microsoft Sans Serif` resolves as
/// sans despite also carrying `serif`.
fn family_name_declares_sans_serif(normalized_family: &str) -> bool {
    normalized_family
        .split(|character: char| !character.is_ascii_alphanumeric())
        .any(|token| matches!(token, "sans" | "gothic" | "grotesk" | "grotesque"))
}

/// A sans-serif family that says so nowhere a heuristic can read it: no class
/// token in its name, and no declared class either where the source names a
/// face as a bare string — an XLSX header/footer's `&"Font"` code carries
/// nothing else at all.
///
/// Matched on the family's *first* token, so every weight and width of the
/// family lands with it without enumerating them. The monospace check runs
/// first, so a fixed-pitch member such as `Aptos Mono` still resolves as
/// monospace.
///
/// `Aptos` has been Microsoft 365's default face since 2024, which puts it in
/// every document a current Office build creates; without this it fell through
/// to the document's serif default (issue #949).
fn family_name_is_known_sans_serif_brand(normalized_family: &str) -> bool {
    let first_token: Option<&str> = normalized_family
        .split(|character: char| !character.is_ascii_alphanumeric())
        .find(|token| !token.is_empty());
    matches!(first_token, Some("aptos"))
}

/// The names under which the font book files the faces `font_family` asks for,
/// in the order to try them, ahead of every substitute: the name itself, the
/// name the book gives a face that states `font_family` in another language,
/// the family of a weight or width member, and the installed face the
/// document's font table names for it. The last one counts only for a family
/// without substitutes in [`table_entry`]. A family installed under its very
/// name gets that name alone.
///
/// Typst looks a run's families up one by one for each glyph. Were one of these
/// behind the faces of the run's script, those would draw the run: kanji in
/// `游明朝` came out in Microsoft YaHei, and kanji in `Yu Mincho Light` in
/// SimSun, where Word draws both in Yu Mincho (issues #2301 and #2926).
fn own_families(font_family: &str, context: Option<&FontSearchContext>) -> Vec<String> {
    let mut families: Vec<String> = Vec::new();
    if requested_family_leads(font_family, context) {
        families.push(font_family.to_string());
    }
    let Some(context) = context else {
        return families;
    };
    // The usual case: the font is installed under the very name.
    if !families.is_empty() && context.has_family(font_family) {
        return families;
    }
    families.extend(installed_name(font_family, context));
    if table_entry(&normalized_lookup_key(font_family)).is_none()
        && let Some(alternate_name) = alternate_name(font_family)
    {
        families.extend(installed_name(&alternate_name, context));
    }
    families
}

/// The family of the font book that holds the faces `font_family` names, if one
/// does.
fn installed_name(font_family: &str, context: &FontSearchContext) -> Option<String> {
    if !requested_family_leads(font_family, Some(context)) {
        return None;
    }
    if context.has_family(font_family) {
        return Some(font_family.to_string());
    }
    if let Some(family) = context.family_stating_name(font_family) {
        return Some(family);
    }
    let requested: &str = font_family.trim();
    let base_family: &str = typographic_family(requested);
    let has_member: bool = if let Some(weight) = weight_stated_by_family_name(requested) {
        context.has_face_weight(base_family, weight)
    } else if variable_font_base_family(requested).is_some() {
        context.has_family(base_family)
    } else if let Some(stretch) = stretch_stated_by_family_name(requested) {
        // `Arial Narrow` is `Arial` at 75%, so a face on that side of normal
        // width is enough.
        context.has_face_toward_stretch(base_family, stretch)
    } else {
        false
    };
    has_member.then(|| base_family.to_string())
}

/// Whether the declared family itself stays at the front of a conversion's
/// paint and metric chains.
///
/// Aptos is special only when it is unembedded: its incidental presence in a
/// host Office installation made the #1407 DOCX footer narrower on that host
/// than on CI and in LibreOffice. An embedded face, a caller font path, or
/// registered bytes remain explicit conversion inputs and still lead. With no
/// active context, preserve the historical declaration-first behaviour. Width
/// members inherit the base family's source policy, so an incidental narrow
/// face cannot bypass the same restriction.
fn requested_family_leads(font_family: &str, context: Option<&FontSearchContext>) -> bool {
    let policy_family: &str = width_member_base_family(font_family).unwrap_or(font_family);
    normalized_lookup_key(policy_family) != "aptos"
        || context.is_none_or(|context| {
            context.is_user_family(policy_family) || context.is_user_family(font_family)
        })
}

/// Check whether the given font family is available in the current font context:
/// under its own name, another name its font states, its alias, or as a member
/// of an installed family. Returns `true` when no context is active to preserve
/// existing behaviour.
///
/// A name stating a weight member — `Calibri Light`, `Segoe UI Semibold` — is
/// available when the base family the book indexes it under ships a face at
/// that weight. The book never lists the suffixed name itself, so without this
/// the check answered `false` for the theme heading face of every Word
/// package on a host where Office ships it, and the inferred weight was
/// dropped for Typst's `#heading` bold (issue #1286).
pub fn is_primary_font_available(font_family: &str) -> bool {
    ACTIVE_FONT_CONTEXT.with(|cell| {
        let guard = cell.borrow();
        let Some(ctx) = guard.as_ref() else {
            return true;
        };
        requested_family_leads(font_family, Some(ctx))
            && (installed_name(font_family, ctx).is_some()
                || alias_family(font_family).is_some_and(|alias| ctx.has_family(alias)))
    })
}

/// The East Asian script a run's text is written in, as font selection sees it.
///
/// A run states a family; the text states a script, and the two need not agree.
/// A PowerPoint run can declare `<a:ea typeface="Calibri"/>` over Hangul, and a
/// workbook can declare a Simplified Chinese family over Korean text. In both
/// cases the declared family has no glyph for what the run actually holds, and
/// the chain it carries has none either, so the text landed on whatever the
/// font book happened to offer first — Gulim, which has no bold member at all
/// (#543), or a Chinese face 13.5% narrower than the one Excel picks (#537).
#[derive(Clone, Copy, Debug, PartialEq, Eq, PartialOrd, Ord)]
pub(crate) enum TextScript {
    /// No East Asian character appears, so no script chain applies.
    Latin,
    Korean,
    Japanese,
    Chinese,
}

impl TextScript {
    /// Faces that cover the script, in the order Word and PowerPoint reach for
    /// them.
    ///
    /// Appending these lets the per-glyph fallback answer the question the text
    /// asks rather than the one its family name asks.
    fn fallbacks(self, serif: bool) -> &'static [&'static str] {
        match (self, serif) {
            (Self::Latin, _) => &[],
            // PowerPoint substitutes a serif CJK face for a serif request, to
            // keep the typographic voice. Reaching the sans chain regardless
            // put 29 slide titles declaring a serif `a:ea` into a geometric
            // sans at a much heavier weight (issue #687).
            (Self::Korean, true) => &[
                "Batang",
                "Noto Serif CJK KR",
                "Apple Myungjo",
                "Gungsuh",
                "Arial Unicode MS",
            ],
            (Self::Korean, false) => &[
                "Malgun Gothic",
                "Apple SD Gothic Neo",
                "Noto Sans CJK KR",
                "Arial Unicode MS",
            ],
            (Self::Japanese, true) => &[
                "MS Mincho",
                "Noto Serif CJK JP",
                "Hiragino Mincho ProN",
                "YuMincho",
            ],
            (Self::Japanese, false) => &[
                "Yu Gothic",
                "Hiragino Sans",
                "Noto Sans CJK JP",
                "MS Gothic",
            ],
            (Self::Chinese, true) => &["SimSun", "Noto Serif CJK SC", "Songti SC", "STSong"],
            (Self::Chinese, false) => &[
                "Microsoft YaHei",
                "PingFang SC",
                "Noto Sans CJK SC",
                "SimSun",
            ],
        }
    }
}

/// Whether `font_family` names an East Asian face.
///
/// Keyed on the family, not on any text: Word's East Asian line metrics follow
/// the face a line is set in, and a CJK family shapes its own Latin glyphs.
/// A run naming `w:eastAsia="Arial"` — which the Latin business fixtures do —
/// is not East Asian and must not be caught here.
pub(crate) fn is_east_asian_family(font_family: &str) -> bool {
    matches!(
        normalized_lookup_key(font_family).as_str(),
        "malgun gothic"
            | "gulim"
            | "dotum"
            | "batang"
            | "gungsuh"
            | "nanum gothic"
            | "nanum myeongjo"
            | "ms gothic"
            | "ms mincho"
            | "meiryo"
            | "yu gothic"
            | "microsoft yahei"
            | "simsun"
    )
}

/// Classify `text` by the first script-specific character it carries.
pub(crate) fn text_script(text: &str) -> TextScript {
    let mut has_han = false;
    for character in text.chars() {
        match character as u32 {
            // Hangul syllables, Jamo, and compatibility Jamo.
            0xAC00..=0xD7AF | 0x1100..=0x11FF | 0x3130..=0x318F => return TextScript::Korean,
            // Hiragana and Katakana.
            0x3040..=0x30FF => return TextScript::Japanese,
            // Han, which Korean and Japanese also use — only decisive when no
            // script-specific character appears anywhere in the run.
            0x4E00..=0x9FFF | 0x3400..=0x4DBF => has_han = true,
            _ => {}
        }
    }
    if has_han {
        TextScript::Chinese
    } else {
        TextScript::Latin
    }
}

/// Whether `font_family` names a serif face.
///
/// Keyed on the family the document *asks for*, because that is what decides
/// the voice the substitute has to keep. Recognises the Office serif families
/// by name and anything that says so in its own name, which covers the
/// metric-compatible substitutes (`Liberation Serif`, `Tinos`, `Caladea`) and
/// the CJK serif families whose names do not contain "serif".
fn family_is_serif(font_family: &str) -> bool {
    let normalized = normalized_lookup_key(font_family);
    if matches!(
        normalized.as_str(),
        "cambria"
            | "times new roman"
            | "georgia"
            | "garamond"
            | "book antiqua"
            | "palatino"
            | "palatino linotype"
            | "constantia"
            | "bookman old style"
            | "century schoolbook"
            | "caladea"
            | "tinos"
    ) {
        return true;
    }
    ["serif", "batang", "gungsuh", "myungjo", "myeongjo", "mincho", "songti", "simsun"]
        .iter()
        .any(|token| normalized.contains(token))
        // "Sans Serif" and "Noto Sans CJK" are not serif despite the substring.
        && !normalized.contains("sans")
}

fn script_fallbacks(font_family: &str, text: &str) -> &'static [&'static str] {
    text_script(text).fallbacks(family_is_serif(font_family))
}

/// Latin faces that carry the symbol blocks list markers are drawn from.
///
/// Word resolves a marker its declared family lacks to Arial, not to that
/// family's own substitute chain. Liberation Sans is metric-compatible and
/// carries U+25E6 at 0.3545em — the advance Word's ArialMT uses.
const SYMBOL_FALLBACKS: &[&str] = &["Arial", "Liberation Sans", "Arimo", "Helvetica"];

/// Whether `text` carries a symbol a CJK family is likely to be missing.
///
/// Restricted to the blocks list bullets actually come from. General
/// punctuation is deliberately excluded: an em dash or a bullet that the
/// declared family *does* carry must keep that family's glyph, and widening
/// this predicate would put a Latin face ahead of the substitute chain for
/// text that never needed one.
fn has_symbol_needing_latin_fallback(text: &str) -> bool {
    text.chars().any(|character| {
        matches!(character as u32,
            0x2190..=0x21FF   // Arrows
            | 0x25A0..=0x25FF // Geometric Shapes — U+25E6 WHITE BULLET
            | 0x2600..=0x26FF // Miscellaneous Symbols
            | 0x2700..=0x27BF // Dingbats
        )
    })
}

/// Latin faces to try for `text`, after the declared family and its script's
/// faces but ahead of the family's own substitute chain.
fn symbol_fallbacks(text: &str) -> &'static [&'static str] {
    if has_symbol_needing_latin_fallback(text) {
        SYMBOL_FALLBACKS
    } else {
        &[]
    }
}

/// One entry of the font list of a run.
#[derive(Clone, Debug, PartialEq, Eq)]
pub(crate) struct RunFamily {
    pub(crate) name: String,
    /// Whether the family leaves the run's East Asian characters to the entries
    /// behind it, because the run names another font for them.
    skips_east_asian: bool,
}

impl From<String> for RunFamily {
    fn from(name: String) -> Self {
        Self {
            name,
            skips_east_asian: false,
        }
    }
}

impl From<&str> for RunFamily {
    fn from(name: &str) -> Self {
        name.to_string().into()
    }
}

impl RunFamily {
    /// Whether the family may draw `character`, if its font has the glyph.
    pub(crate) fn may_draw(&self, character: char) -> bool {
        !self.skips_east_asian || !takes_east_asian_font(character)
    }

    /// Whether the family may draw the characters of `text` that belong to
    /// `script`. For [`TextScript::Latin`] these are the ones with the Latin
    /// font: `（4）` has one, `。` none.
    fn may_draw_script(&self, text: &str, script: TextScript) -> bool {
        !self.skips_east_asian
            || (script == TextScript::Latin
                && text.chars().any(|character| {
                    !character.is_whitespace() && !takes_east_asian_font(character)
                }))
    }

    /// The entry in Typst source.
    fn source(&self) -> String {
        let name: String = escape_typst_string(&self.name);
        if !self.skips_east_asian {
            return format!("\"{name}\"");
        }
        let ranges: String = EAST_ASIAN_FONT_RANGES
            .iter()
            .map(|(first, last)| format!("\\u{{{first:x}}}-\\u{{{last:x}}}"))
            .collect();
        format!("(name: \"{name}\", covers: regex(\"[^{ranges}]\"))")
    }
}

/// The advance of every character of `text`, in ems, each from the font that
/// draws it: the East Asian family has the characters that take the East Asian
/// font, `latin_family` the others. A stretch of characters of one kind is
/// measured on the other family when its own lacks a glyph of it, which is an
/// approximation: the font list may have a substitute between the two.
pub(crate) fn run_glyph_advances_em(
    latin_family: &str,
    east_asian_family: Option<&str>,
    bold: bool,
    text: &str,
) -> Option<Vec<f64>> {
    use crate::render::pdf::glyph_advances_em;

    let Some(east_asian_family) =
        east_asian_family.filter(|family| !family.eq_ignore_ascii_case(latin_family))
    else {
        return glyph_advances_em(latin_family, bold, text);
    };
    let characters: Vec<char> = text.chars().collect();
    let mut advances_em: Vec<f64> = Vec::with_capacity(characters.len());
    for segment in characters
        .chunk_by(|left, right| takes_east_asian_font(*left) == takes_east_asian_font(*right))
    {
        let (own, other) = if takes_east_asian_font(segment[0]) {
            (east_asian_family, latin_family)
        } else {
            (latin_family, east_asian_family)
        };
        let segment: String = segment.iter().collect();
        advances_em.extend(
            glyph_advances_em(own, bold, &segment)
                .or_else(|| glyph_advances_em(other, bold, &segment))?,
        );
    }
    Some(advances_em)
}

/// Whether Word and PowerPoint draw `character` in the East Asian font of its
/// run whatever the Latin font is.
///
/// Quotation marks, dashes, `…`, `·` or `①` are not among these: Word gives
/// them the Latin font.
// TODO(#2929): Word gives them the East Asian font in a run with
// `w:hint="eastAsia"`, and PowerPoint gives it some symbols, such as `■`, `°`
// and `☆`, in every run.
fn takes_east_asian_font(character: char) -> bool {
    EAST_ASIAN_FONT_RANGES
        .iter()
        .any(|(first, last)| (*first..=*last).contains(&(character as u32)))
}

/// The code points of [`takes_east_asian_font`], from ECMA-376 Part 1, 17.3.2.26,
/// checked against Word and PowerPoint for Mac 16.118 with characters that
/// Chinese, Japanese and Korean text uses (issue #2928).
const EAST_ASIAN_FONT_RANGES: [(u32, u32); 7] = [
    // Hangul Jamo.
    (0x1100, 0x11FF),
    // From the CJK radicals over punctuation, kana, squared forms and the
    // ideographs to the Yi radicals.
    (0x2E80, 0xA4CF),
    // Hangul syllables.
    (0xAC00, 0xD7AF),
    // Compatibility ideographs.
    (0xF900, 0xFAFF),
    // Vertical and small forms.
    (0xFE30, 0xFE6F),
    // Half-width and full-width forms.
    (0xFF00, 0xFFEF),
    // The ideographs beyond the basic plane.
    (0x20000, 0x3FFFF),
];

/// The font list for `family` covering the script `text` is written in.
///
/// The declared family leads, so a run naming a face that does cover its own
/// text keeps it, followed by the other names under which the font book may
/// file it ([`own_families`]). The script's faces come next, ahead of the family's
/// substitute chain: those substitutes preserve the requested family's metrics
/// or class, which is the wrong priority for a glyph the family does not have.
/// Placing them first is what sent Korean text through a Chinese face that
/// happens to carry some Hangul (issue #537).
///
/// Symbol-block glyphs — arrows, geometric shapes, dingbats — then get a Latin
/// chain, still ahead of the family's substitutes, because Word resolves a
/// marker its family lacks to Arial rather than through that family's own
/// chain. See [`symbol_fallbacks`] (issue #642).
///
/// This ordering assumes `text` is one run, and so one script. See
/// [`font_for_mixed_script_text`] for the case where one face has to cover
/// several at once.
pub fn font_with_fallbacks_for_text(font_family: &str, text: &str) -> String {
    ACTIVE_FONT_CONTEXT.with(|active_context| {
        let context = active_context.borrow();
        join_font_list(&latin_family_chain(font_family, text, context.as_ref()))
    })
}

/// `text`, a run in the symbol font `font_family`, in characters that some font
/// draws, and whether `font_family` is that font. `None` for any other run.
///
/// The private characters of a symbol font are other pictures in another symbol
/// font, and nothing elsewhere. Without the font, each gives way to the common
/// character that looks like it, or to a box. An installed font draws them, with
/// its own box for a missing glyph, as in Word. The Symbol font of macOS has the
/// common characters instead.
pub(crate) fn symbols_to_draw(font_family: &str, text: &str) -> Option<(String, bool)> {
    if !text.contains(is_symbol_character) || !is_symbol_font(font_family) {
        return None;
    }
    ACTIVE_FONT_CONTEXT.with(|active_context| {
        let context = active_context.borrow();
        let installed: Option<&FontSearchContext> = context
            .as_ref()
            .filter(|context| context.has_family(font_family));
        let drawn: String = text
            .chars()
            .map(|character| {
                let covers = |character: char| {
                    installed.is_some_and(|context| {
                        context.family_covers_character(font_family, character)
                    })
                };
                match unicode_character(font_family, character) {
                    Some(common)
                        if installed.is_none() || (!covers(character) && covers(common)) =>
                    {
                        common
                    }
                    None if installed.is_none() && is_symbol_character(character) => '\u{25A1}',
                    _ => character,
                }
            })
            .collect();
        Some((drawn, installed.is_some()))
    })
}

/// The ordered candidate list behind [`font_with_fallbacks_for_text`], before
/// it is joined into a Typst value. Shared with
/// [`needs_synthetic_oblique`], which has to reason about the same chain the
/// emitter writes out.
fn latin_family_chain(
    font_family: &str,
    text: &str,
    context: Option<&FontSearchContext>,
) -> Vec<RunFamily> {
    let mut families: Vec<RunFamily> = own_entries(font_family, context).collect();
    families.extend(names(script_fallbacks(font_family, text)));
    families.extend(names(symbol_fallbacks(text)));
    families.extend(fallbacks_to_paint(font_family, context));
    append_character_coverage_fallbacks(text, &mut families, context);
    append_last_resort(&mut families, context);
    families
}

fn names(families: &'static [&'static str]) -> impl Iterator<Item = RunFamily> {
    families.iter().map(|family| (*family).into())
}

/// [`own_families`] as entries of a font list.
fn own_entries(
    font_family: &str,
    context: Option<&FontSearchContext>,
) -> impl Iterator<Item = RunFamily> {
    own_families(font_family, context)
        .into_iter()
        .map(RunFamily::from)
}

/// [`fallback_candidates`] for painting, as entries of a font list.
fn fallbacks_to_paint(
    font_family: &str,
    context: Option<&FontSearchContext>,
) -> impl Iterator<Item = RunFamily> {
    fallback_candidates(font_family, context, ChainPurpose::Paint)
        .into_iter()
        .map(RunFamily::from)
}

/// Add native fallback-book families for characters the declared and named
/// chain cannot paint. An explicit LastResort family is tried before Typst
/// searches that book, so known covering families must precede it.
fn append_character_coverage_fallbacks(
    text: &str,
    families: &mut Vec<RunFamily>,
    context: Option<&FontSearchContext>,
) {
    let Some(context) = context else {
        return;
    };

    let mut examined_characters: HashSet<char> = HashSet::new();
    let mut coverage_fallbacks: Vec<(u32, Vec<String>)> = Vec::new();
    for character in text.chars().filter(|character| {
        // Typst looks for no glyph for a guard.
        !character.is_whitespace() && !character.is_control() && *character != HYPHEN_GUARD
    }) {
        if !examined_characters.insert(character)
            || families.iter().any(|family| {
                family.may_draw(character)
                    && context.family_covers_character(&family.name, character)
            })
        {
            continue;
        }

        let covering_families: Vec<String> = context.families_covering_character(character);
        if !covering_families.is_empty() {
            coverage_fallbacks.push((character as u32, covering_families.clone()));
        }
        for family in covering_families {
            if !families.iter().any(|existing| {
                existing.may_draw(character) && existing.name.eq_ignore_ascii_case(&family)
            }) {
                families.push(family.into());
            }
        }
    }

    if !coverage_fallbacks.is_empty() {
        debug!(
            coverage_fallbacks = ?coverage_fallbacks,
            "added cmap-backed font fallback families"
        );
    }
}

/// The font list for one face that has to cover text in several scripts at
/// once.
///
/// A chart sets a single face for every string it draws, so the sample handed
/// here mixes the title, the categories and the series names — and with them
/// their scripts. [`font_with_fallbacks_for_text`] puts the script's faces
/// ahead of the declared family's substitutes, which is right when the run's
/// text *is* that script: a substitute preserving Latin metrics is the wrong
/// answer for a Hangul glyph. Applied to a mixed sample it is the wrong answer
/// the other way round — the Hangul face covers Latin too, so it takes the
/// Latin glyphs before the chain ever reaches the stand-in for the face the
/// chart asked for, and a Korean chart rendered its `DOCX` label in Malgun
/// Gothic instead of Calibri's substitute.
///
/// So the declared family's own substitutes come first here, and the script
/// faces catch only what neither covers (issue #668).
pub(crate) fn font_for_mixed_script_text(font_family: &str, text: &str) -> String {
    ACTIVE_FONT_CONTEXT.with(|active_context| {
        let context = active_context.borrow();
        let mut families: Vec<RunFamily> = own_entries(font_family, context.as_ref()).collect();
        families.extend(fallbacks_to_paint(font_family, context.as_ref()));
        families.extend(names(script_fallbacks(font_family, text)));
        families.extend(names(symbol_fallbacks(text)));
        append_character_coverage_fallbacks(text, &mut families, context.as_ref());
        append_last_resort(&mut families, context.as_ref());
        join_font_list(&families)
    })
}

fn append_last_resort(families: &mut Vec<RunFamily>, context: Option<&FontSearchContext>) {
    let Some(family) = context.and_then(FontSearchContext::last_resort_font_family) else {
        return;
    };
    if !families
        .iter()
        .any(|candidate| candidate.name.eq_ignore_ascii_case(family))
    {
        families.push(family.into());
    }
}

/// Whether `character` is written in an East Asian script, so the font list's
/// East Asian entries — not its Latin ones — decide the face it lands on.
///
/// The ranges are [`text_script`]'s, read one character at a time: a run that
/// mixes scripts resolves per glyph in Typst, and the synthetic-oblique
/// decision has to follow it (issue #686).
pub(crate) fn is_east_asian_char(character: char) -> bool {
    matches!(character as u32,
        0xAC00..=0xD7AF | 0x1100..=0x11FF | 0x3130..=0x318F // Hangul
        | 0x3040..=0x30FF                                   // Kana
        | 0x4E00..=0x9FFF | 0x3400..=0x4DBF                 // Han
    )
}

/// Whether a run marked italic has to be slanted by hand for `script`.
///
/// Word and PowerPoint synthesise an oblique when the face they resolve ships
/// no italic member; Typst has no such fallback and renders the text upright,
/// dropping the emphasis silently (issue #686). This answers whether that is
/// about to happen, by naming the family that will actually shape the script
/// and asking the font context what faces it has.
///
/// `false` whenever the answer is not certain — no active font context, no
/// declared family, or a family chain the context has never seen. Guessing the
/// other way would slant text that a real italic face is about to handle.
pub(crate) fn needs_synthetic_oblique(
    latin_family: Option<&str>,
    east_asian_family: Option<&str>,
    text: &str,
    script: TextScript,
) -> bool {
    let Some(latin_family) = latin_family else {
        return false;
    };
    ACTIVE_FONT_CONTEXT.with(|active_context| {
        let context = active_context.borrow();
        let Some(context) = context.as_ref() else {
            return false;
        };
        family_chain_for_text_with_context(latin_family, east_asian_family, text, Some(context))
            .iter()
            .filter(|family| family.may_draw_script(text, script))
            .map(|family| family.name.as_str())
            .find_map(|family| {
                covers_script_with_alias(context, family, script).then(|| {
                    !context.has_italic_face(family)
                        && !alias_family(family).is_some_and(|alias| context.has_italic_face(alias))
                })
            })
            .unwrap_or(false)
    })
}

/// [`FontSearchContext::covers_script`] through the alias table, so a family
/// the context knows only under its substitute's name still answers.
fn covers_script_with_alias(context: &FontSearchContext, family: &str, script: TextScript) -> bool {
    context.covers_script(family, script)
        || alias_family(family).is_some_and(|alias| context.covers_script(alias, script))
}

/// Render a candidate list as a Typst font value, dropping repeats. A family
/// that skips the East Asian characters does not make a later, whole entry of
/// the same name a repeat.
///
/// A lone whole family stays a bare string rather than a one-element list: that
/// is what a document naming a face with nothing to fall back to should emit,
/// and it keeps the generated source readable.
fn join_font_list(families: &[RunFamily]) -> String {
    let mut kept: Vec<&RunFamily> = Vec::with_capacity(families.len());
    for family in families {
        let is_repeated: bool = kept.iter().any(|seen| {
            seen.name.eq_ignore_ascii_case(&family.name)
                && (!seen.skips_east_asian || family.skips_east_asian)
        });
        if !is_repeated {
            kept.push(family);
        }
    }
    if let [only] = kept.as_slice()
        && !only.skips_east_asian
    {
        return only.source();
    }
    let entries: Vec<String> = kept.into_iter().map(RunFamily::source).collect();
    // The comma makes a list of one entry a list.
    let end: &str = if entries.len() == 1 { ",)" } else { ")" };
    format!("({}{end}", entries.join(", "))
}

/// The families to try, in order, when resolving a declared family to a real
/// face: the family itself under every name the font book may file it under
/// ([`own_families`]), then its alias and substitutes.
///
/// A metrics lookup needs this as much as rendering does. Word documents name
/// East Asian families in their own script — `맑은 고딕` rather than `Malgun
/// Gothic` — and a font book files a face under one name, for nearly every font
/// the English one, so selecting on the declared name alone finds nothing and
/// the caller silently loses the font's line metrics (issue #575).
pub(crate) fn family_candidates(font_family: &str) -> Vec<String> {
    ACTIVE_FONT_CONTEXT.with(|active_context| {
        let context = active_context.borrow();
        let mut candidates: Vec<String> = own_families(font_family, context.as_ref());
        candidates.extend(fallback_candidates(
            font_family,
            context.as_ref(),
            ChainPurpose::Metrics,
        ));
        if let Some(family) = context
            .as_ref()
            .and_then(FontSearchContext::last_resort_font_family)
            && !candidates
                .iter()
                .any(|candidate| candidate.eq_ignore_ascii_case(family))
        {
            candidates.push(family.to_string());
        }
        candidates
    })
}

/// Resolve a document- or caller-provided in-memory face from the active
/// conversion context.
pub(crate) fn active_in_memory_font(
    font_family: &str,
    variant: typst::text::FontVariant,
) -> Option<typst::text::Font> {
    let candidates = family_candidates(font_family);
    ACTIVE_FONT_CONTEXT.with(|active_context| {
        let context = active_context.borrow();
        let context = context.as_ref()?;
        candidates
            .iter()
            .find_map(|candidate| context.in_memory_font(candidate, variant))
    })
}

/// The document- or caller-provided face registered under exactly
/// `font_family`, without walking its alias and substitute chain.
///
/// The native metric lookups walk that chain themselves and interleave each
/// candidate's in-memory face with its on-disk resolution, which is the
/// compiler's own order: a family held in memory outranks its copy on disk,
/// but a chain tail held in memory never outranks a candidate that resolves
/// earlier on a search path (issue #1629). [`active_in_memory_font`] answers
/// for the whole chain at once where no on-disk book exists.
pub(crate) fn active_in_memory_font_named(
    font_family: &str,
    variant: typst::text::FontVariant,
) -> Option<typst::text::Font> {
    ACTIVE_FONT_CONTEXT.with(|active_context| {
        active_context
            .borrow()
            .as_ref()?
            .in_memory_font(font_family, variant)
    })
}

/// Every document- or caller-provided face in the same priority order the
/// compiler prepends to its fallback font book.
pub(crate) fn active_in_memory_fonts() -> Vec<typst::text::Font> {
    ACTIVE_FONT_CONTEXT.with(|active_context| {
        active_context
            .borrow()
            .as_ref()
            .map(|context| context.in_memory_fonts().to_vec())
            .unwrap_or_default()
    })
}

/// The conversion-local filesystem font paths, when code generation is
/// running under a native font context.
///
/// Returning `Some` for an active context with no extra paths is intentional:
/// its fallback chain can still differ through a conversion-local last-resort
/// family, so family-only process caches are not authoritative in that scope.
#[cfg(not(target_arch = "wasm32"))]
pub(crate) fn active_font_search_paths() -> Option<Vec<std::path::PathBuf>> {
    ACTIVE_FONT_CONTEXT.with(|active_context| {
        active_context
            .borrow()
            .as_ref()
            .map(|context| context.search_paths().to_vec())
    })
}

/// The font list for a run that states a Latin family and an East Asian one.
///
/// Word draws the Latin characters of a run with `w:ascii` and its East Asian
/// ones with `w:eastAsia`.
///
/// Typst takes the font of each character from the list: the first family that
/// has a glyph for it. So the Latin family leads and the East Asian family
/// comes straight after it. A Latin font without East Asian characters leaves
/// them to the East Asian font, and not to whatever the Latin family's own
/// substitutes happen to cover (issue #575). A Latin font that has some of the
/// run's East Asian characters is listed with `covers`, which leaves them out
/// (issue #2928). The script's own faces come next,
/// then a Latin chain for symbol-block glyphs, then the East Asian family's
/// substitutes and the Latin family's, so a document naming a face the system
/// does not have still degrades the way each family's chain says it should.
/// Both declared families outrank those substitutes for the reason given on
/// [`font_with_fallbacks_for_text`]: a family substitute preserves metrics or
/// class, which is the wrong priority for a glyph the family does not have.
///
/// A run carrying no East Asian character at all is the Latin slot's, so that
/// slot resolves whole — the family, then its substitutes — before the East
/// Asian family is reached. Ranking the East Asian faces first painted the
/// `fr-FR` body of a LibreOffice-authored fixture in SimSun, because neither
/// its `Liberation Serif` nor its `Noto Serif CJK SC` is installed on macOS
/// and SimSun was the first face in the list that covers Latin at all. Word
/// substitutes Times New Roman there (issue #1707).
pub fn font_with_east_asian_fallbacks(
    latin_family: &str,
    east_asian_family: &str,
    text: &str,
) -> String {
    ACTIVE_FONT_CONTEXT.with(|active_context| {
        let context = active_context.borrow();
        join_font_list(&east_asian_family_chain(
            latin_family,
            east_asian_family,
            text,
            context.as_ref(),
        ))
    })
}

/// The family from an emitted font list that will paint `text`'s script.
///
/// Typst walks the list per glyph, whereas [`family_candidates`] resolves one
/// declared name through its metric-substitution chain. Those answers differ
/// when the declared face is present but does not cover the text: the Noto face
/// resolved for the Korean quotation fixture is first in the cell's list but
/// has no Hangul, so Malgun Gothic supplies both the glyphs and the line metrics
/// that must seat them (issue #1239).
///
/// Without an active font context, coverage is unknowable. In that case this
/// preserves the prior declared-family answer instead of guessing.
pub(crate) fn painted_family_for_text(
    latin_family: &str,
    east_asian_family: Option<&str>,
    text: &str,
) -> String {
    let script: TextScript = text_script(text);
    let declared_family: &str = if script == TextScript::Latin {
        latin_family
    } else {
        east_asian_family.unwrap_or(latin_family)
    };
    ACTIVE_FONT_CONTEXT.with(|active_context| {
        let context = active_context.borrow();
        let Some(context) = context.as_ref() else {
            return declared_family.to_string();
        };
        family_chain_for_text_with_context(latin_family, east_asian_family, text, Some(context))
            .into_iter()
            .filter(|family| family.may_draw_script(text, script))
            .map(|family| family.name)
            .find(|family| covers_script_with_alias(context, family, script))
            .unwrap_or_else(|| declared_family.to_string())
    })
}

/// The exact ordered family list the emitter states for one run.
///
/// Metric callers that must reproduce Typst's implicit fallback need the
/// entire list: when every named family is absent, Typst selects a fallback
/// from its font book rather than resolving one declared name in isolation.
pub(crate) fn family_chain_for_text(
    latin_family: &str,
    east_asian_family: Option<&str>,
    text: &str,
) -> Vec<RunFamily> {
    ACTIVE_FONT_CONTEXT.with(|active_context| {
        let context = active_context.borrow();
        family_chain_for_text_with_context(latin_family, east_asian_family, text, context.as_ref())
    })
}

fn family_chain_for_text_with_context(
    latin_family: &str,
    east_asian_family: Option<&str>,
    text: &str,
    context: Option<&FontSearchContext>,
) -> Vec<RunFamily> {
    match east_asian_family {
        Some(east_asian) if !east_asian.eq_ignore_ascii_case(latin_family) => {
            east_asian_family_chain(latin_family, east_asian, text, context)
        }
        _ => latin_family_chain(latin_family, text, context),
    }
}

/// The ordered candidate list behind [`font_with_east_asian_fallbacks`], for
/// the same reason [`latin_family_chain`] exists.
fn east_asian_family_chain(
    latin_family: &str,
    east_asian_family: &str,
    text: &str,
    context: Option<&FontSearchContext>,
) -> Vec<RunFamily> {
    // Which declared slot owns the run. Word shapes Latin codepoints with
    // `w:ascii`, so a run holding no East Asian character never reaches the
    // `w:eastAsia` face in Word and must not reach it here either until the
    // Latin slot has been resolved in full (issue #1707).
    let latin_run: bool = !text.chars().any(takes_east_asian_font);

    // An entry says that it skips the East Asian characters only where its font
    // has some of them. Any other font leaves them out by itself.
    let has_east_asian_glyphs = |family: &str| {
        context.is_some_and(|context| {
            text.chars().any(|character| {
                takes_east_asian_font(character)
                    && context.family_covers_character(family, character)
            })
        })
    };
    let mut families: Vec<RunFamily> = own_entries(latin_family, context)
        .map(|family| RunFamily {
            skips_east_asian: has_east_asian_glyphs(&family.name),
            ..family
        })
        .collect();
    if !latin_run {
        families.extend(own_entries(east_asian_family, context));
    }
    // The East Asian slot names the face whose voice must be kept — the
    // deck in #687 puts a serif Latin family there — and the Latin slot
    // decides when it says nothing.
    let serif_source: &str = if family_is_serif(east_asian_family) {
        east_asian_family
    } else {
        latin_family
    };
    families.extend(names(script_fallbacks(serif_source, text)));
    families.extend(names(symbol_fallbacks(text)));
    if latin_run {
        families.extend(fallbacks_to_paint(latin_family, context));
        // The East Asian slot still trails the list: a Latin run can hold a
        // character neither the Latin family nor its substitutes carry, and
        // the declared East Asian face is a better answer for it than
        // nothing.
        families.extend(own_entries(east_asian_family, context));
        families.extend(fallbacks_to_paint(east_asian_family, context));
    } else {
        families.extend(fallbacks_to_paint(east_asian_family, context));
        families.extend(fallbacks_to_paint(latin_family, context));
    }
    append_character_coverage_fallbacks(text, &mut families, context);
    append_last_resort(&mut families, context);
    families
}

pub(crate) fn with_font_search_context<T>(
    context: Option<&FontSearchContext>,
    operation: impl FnOnce() -> T,
) -> T {
    ACTIVE_FONT_CONTEXT.with(|active_context| {
        let previous = active_context.replace(context.cloned());
        let result = std::panic::catch_unwind(std::panic::AssertUnwindSafe(operation));
        active_context.replace(previous);
        match result {
            Ok(value) => value,
            Err(panic) => std::panic::resume_unwind(panic),
        }
    })
}

/// Walk the IR tree rooted at a `Block`, calling `visitor` with each text it
/// draws and the font family declared for it, `None` where the text leaves the
/// family to the defaults. The visitor returns `true` to continue walking or
/// `false` to short-circuit. Returns `false` when the visitor short-circuited.
///
/// The text travels with the family because the face a run ends up in depends
/// on both: the same family resolves to a different face over Hangul than over
/// Latin (issue #617).
fn visit_block_fonts(block: &Block, visitor: &mut impl FnMut(Option<&str>, &str) -> bool) -> bool {
    match block {
        Block::Paragraph(paragraph) => visit_paragraph_fonts(paragraph, visitor),
        // A contents page's entries are built from what it points at, so it
        // names no font of its own.
        Block::TableOfContents(_) => true,
        Block::Caption(caption) => visit_paragraph_fonts(&caption.paragraph, visitor),
        Block::Table(table) => visit_table_fonts(table, visitor),
        Block::FloatingTable(table) => visit_table_fonts(&table.table, visitor),
        Block::FloatingTextBox(text_box) => visit_blocks_fonts(&text_box.content, visitor),
        Block::TextFrame(frame) => visit_blocks_fonts(&frame.content, visitor),
        Block::List(list) => {
            list.level_styles.values().all(|level| {
                // The literal text of a number (`제1장`) decides the font, not
                // the digits.
                let number_literals: String = level
                    .numbering_pattern
                    .iter()
                    .flat_map(|pattern| {
                        pattern
                            .pieces
                            .iter()
                            .map(|(literal, _)| literal.as_str())
                            .chain([pattern.suffix.as_str()])
                    })
                    .collect();
                let label: &str = level.marker_text.as_deref().unwrap_or(&number_literals);
                let style: Option<&TextStyle> = level.marker_style.as_ref();
                let family: Option<&str> = style.and_then(|style| style.font_family.as_deref());
                // The bullet of a symbol font is drawn with another character
                // (`displayable_bullet`), which that font may not have: finding the
                // font would not help.
                let (drawn_label, _) = crate::numbering::displayable_bullet(label, family);
                let style: Option<&TextStyle> = style.filter(|_| drawn_label == label);
                visit_text_fonts(style, &drawn_label, visitor)
            }) && list.items.iter().all(|item| {
                item.content
                    .iter()
                    .all(|paragraph| visit_paragraph_fonts(paragraph, visitor))
            })
        }
        Block::Chart(chart) => visit_chart_fonts(chart, visitor),
        Block::DrawingGroup(group) => group
            .elements
            .iter()
            .all(|element| visit_element_fonts(&element.kind, visitor)),
        Block::Image(image) => visit_picture_fonts(image, visitor),
        Block::InlineImages(images) => images
            .iter()
            .all(|image| visit_picture_fonts(image, visitor)),
        Block::FloatingImage(floating) => visit_picture_fonts(&floating.image, visitor),
        Block::FloatingShape(_) | Block::PageBreak | Block::ColumnBreak => true,
        Block::MathEquation(_) => visitor(Some(super::typst_gen::EQUATION_FONT), ""),
    }
}

/// Walk an element of a slide or of a drawing group.
fn visit_element_fonts(
    element: &FixedElementKind,
    visitor: &mut impl FnMut(Option<&str>, &str) -> bool,
) -> bool {
    match element {
        FixedElementKind::TextBox(text_box) => visit_blocks_fonts(&text_box.content, visitor),
        FixedElementKind::Table(table) => visit_table_fonts(table, visitor),
        FixedElementKind::Chart(chart) => visit_chart_fonts(chart, visitor),
        FixedElementKind::SmartArt(smart_art) => {
            smart_art.items.iter().all(|node| visitor(None, &node.text))
        }
        FixedElementKind::Image(image) => visit_picture_fonts(image, visitor),
        FixedElementKind::Shape(_) => true,
    }
}

/// Walk the texts of a vector picture, each with the first family that it names.
/// The metafile converters write them, and choose the characters of a symbol font
/// by the installed one, so the compiler has to see the same fonts (issue #2981).
fn visit_picture_fonts(
    image: &ImageData,
    visitor: &mut impl FnMut(Option<&str>, &str) -> bool,
) -> bool {
    if image.format != ImageFormat::Svg {
        return true;
    }
    let svg: Cow<'_, str> = String::from_utf8_lossy(&image.data);
    svg.split(" font-family=\"").skip(1).all(|element| {
        // The markup in the text is ASCII, which says nothing about the script.
        let text: &str = element.split("</text>").next().unwrap_or_default();
        let families: &str = text.split('"').next().unwrap_or_default();
        let family: &str = families.split(',').next().unwrap_or_default();
        let family: Cow<'_, str> =
            quick_xml::escape::unescape(family).unwrap_or(Cow::Borrowed(family));
        visitor(
            declared_family(Some(family.trim().trim_matches(['\'', '"']))),
            text,
        )
    })
}

/// Offer the chart default and axis faces to the visitor with their text
/// sample, `None` for a face the chart leaves to the defaults, and walk the
/// paragraphs of the shapes drawn on the chart.
///
/// Chart strings decide each face's fallback chain as a run's text does.
/// A document whose *only* font request
/// comes from a chart still needs the font search context, or the directories
/// holding the requested face are never scanned and the chart falls back to the
/// engine's default — which is the very thing resolving the theme font was
/// meant to stop (issues #668, #461).
pub(super) fn visit_chart_fonts(
    chart: &crate::ir::Chart,
    visitor: &mut impl FnMut(Option<&str>, &str) -> bool,
) -> bool {
    let sample: String = chart.text_sample();
    [
        chart.text_font_family.as_deref(),
        chart.category_axis_text_font_family.as_deref(),
        chart.value_axis_text_font_family.as_deref(),
        // The secondary axis names its face independently too (issue #1374).
        chart
            .secondary_value_axis
            .as_ref()
            .and_then(|axis| axis.text_font_family.as_deref()),
    ]
    .into_iter()
    .all(|family| visitor(declared_family(family), &sample))
        && chart.user_shapes.iter().all(|shape| {
            shape
                .paragraphs
                .iter()
                .all(|paragraph| visit_paragraph_fonts(paragraph, visitor))
        })
}

/// Walk a slice of blocks, calling `visitor` for each font family found.
fn visit_blocks_fonts(
    blocks: &[Block],
    visitor: &mut impl FnMut(Option<&str>, &str) -> bool,
) -> bool {
    blocks.iter().all(|block| visit_block_fonts(block, visitor))
}

/// Call `visitor` with the families that draw `text`: the East Asian one of the
/// style where the text has such characters, and the Latin one.
fn visit_text_fonts(
    style: Option<&TextStyle>,
    text: &str,
    visitor: &mut impl FnMut(Option<&str>, &str) -> bool,
) -> bool {
    let latin: Option<&str> = declared_family(style.and_then(|style| style.font_family.as_deref()));
    let east_asian: Option<&str> =
        declared_family(style.and_then(|style| style.east_asian_font_family.as_deref()))
            .filter(|_| text_script(text) != TextScript::Latin);
    match east_asian {
        Some(east_asian) => visitor(Some(east_asian), text) && visitor(latin, ""),
        None => visitor(latin, text),
    }
}

/// Walk runs, calling `visitor` for the fonts of each.
fn visit_runs_fonts(runs: &[Run], visitor: &mut impl FnMut(Option<&str>, &str) -> bool) -> bool {
    runs.iter().all(|run| {
        visit_text_fonts(Some(&run.style), &run.text, visitor)
            // Neither a note nor an inline text box is in the body's flow, so
            // walk them here or their declared faces fall back to the engine
            // default (issues #1690, #1889, #2938).
            && run
                .footnote
                .as_ref()
                .is_none_or(|note| visit_runs_fonts(&note.content, visitor))
            && run
                .inline_box
                .as_ref()
                .is_none_or(|inline_box| visit_blocks_fonts(&inline_box.content, visitor))
    })
}

/// Walk a `Paragraph`'s runs, calling `visitor` for each font family.
fn visit_paragraph_fonts(
    paragraph: &Paragraph,
    visitor: &mut impl FnMut(Option<&str>, &str) -> bool,
) -> bool {
    visit_runs_fonts(&paragraph.runs, visitor)
}

/// Walk a `Table`'s cells, calling `visitor` for each font family found.
fn visit_table_fonts(table: &Table, visitor: &mut impl FnMut(Option<&str>, &str) -> bool) -> bool {
    table.rows.iter().all(|row| {
        row.cells
            .iter()
            .all(|cell| visit_blocks_fonts(&cell.content, visitor))
    })
}

/// Walk a `HeaderFooter`'s paragraphs, tables and text boxes, calling `visitor`
/// for each font family.
fn visit_header_footer_fonts(
    header_footer: &HeaderFooter,
    visitor: &mut impl FnMut(Option<&str>, &str) -> bool,
) -> bool {
    header_footer.paragraphs.iter().all(|paragraph| {
        paragraph.elements.iter().all(|inline| match inline {
            HFInline::Run(run) => visit_runs_fonts(std::slice::from_ref(run), visitor),
            HFInline::PageNumber(style) | HFInline::TotalPages(style) => {
                visit_text_fonts(Some(style), "", visitor)
            }
            HFInline::Image(image) => visit_picture_fonts(image, visitor),
            HFInline::PositionedTab(_) => true,
        })
    }) && header_footer
        .shapes
        .iter()
        .all(|shape| match &shape.content {
            HeaderFooterShapeContent::Table(table) => visit_table_fonts(table, visitor),
            HeaderFooterShapeContent::Picture(picture) => {
                visit_picture_fonts(&picture.image, visitor)
            }
            HeaderFooterShapeContent::TextBox(text_box) => {
                visit_blocks_fonts(&text_box.content, visitor)
            }
            HeaderFooterShapeContent::Shape(_) => true,
        })
}

/// Walk every text of the document, as [`visit_block_fonts`] does for a block.
/// The margin line numbers, which take the document's default font, are not
/// walked.
fn visit_document_fonts(
    doc: &Document,
    visitor: &mut impl FnMut(Option<&str>, &str) -> bool,
) -> bool {
    doc.pages.iter().all(|page| match page {
        Page::Flow(page) | Page::FlowContinuous(page) => {
            page.stories()
                .all(|story| visit_header_footer_fonts(story, visitor))
                && visit_blocks_fonts(&page.content, visitor)
        }
        Page::Fixed(page) => page
            .elements
            .iter()
            .all(|element| visit_element_fonts(&element.kind, visitor)),
        // Worksheet drawings carry their own text; a workbook whose only font
        // request comes from a shape label or a chart still needs the font
        // search context, or the compiler never sees the directories that hold
        // the requested face (issue #461).
        Page::Sheet(page) => {
            [&page.header, &page.footer]
                .into_iter()
                .flatten()
                .all(|story| visit_header_footer_fonts(story, visitor))
                && visit_table_fonts(&page.table, visitor)
                && page.text_boxes.iter().all(|text_box| {
                    text_box
                        .paragraphs
                        .iter()
                        .all(|paragraph| visit_paragraph_fonts(paragraph, visitor))
                })
                && page
                    .charts
                    .iter()
                    .all(|sheet_chart| visit_chart_fonts(&sheet_chart.chart, visitor))
                && page
                    .images
                    .iter()
                    .all(|picture| visit_picture_fonts(&picture.image, visitor))
        }
    })
}

/// The family a run declares, or `None` when it leaves the choice to defaults.
fn declared_family(font_family: Option<&str>) -> Option<&str> {
    font_family
        .map(str::trim)
        .filter(|family| !family.is_empty())
}

fn text_uses_context_free_fallbacks(font_family: Option<&str>, text: &str) -> bool {
    // These two families' static substitution chains are sufficient for Typst
    // to select the installed face, so the separate availability scan is
    // skipped for them. Both are ubiquitous, and Times New Roman is also the
    // face a DOCX naming no `w:rFonts` resolves (issue #1196) — the role Arial
    // held before, and the reason the skip has to move with it. Without it,
    // every package that states no font at all reports a substitution on any
    // host that does not install the face: the scan is what emits
    // `ConvertWarning::FallbackUsed`, and a synthetic default is not a request
    // the document made.
    //
    // That holds for Latin text only. Neither family has East Asian
    // characters, and the faces that Word takes for them, such as Batang,
    // Gulim or Malgun Gothic, come with Office for Mac and not with the
    // system, so only the scan finds them there (issue #2938). A substitution
    // that it then reports, also for the synthetic default, did take place.
    text_script(text) == TextScript::Latin
        && font_family.is_none_or(|font_family| {
            CONTEXT_FREE_FALLBACK_FAMILIES
                .iter()
                .any(|family| font_family.eq_ignore_ascii_case(family))
        })
}

/// Families the availability scan skips for Latin text; see
/// [`text_uses_context_free_fallbacks`].
const CONTEXT_FREE_FALLBACK_FAMILIES: [&str; 2] = ["Arial", "Times New Roman"];

/// A family as declared, paired with the script of the text it was declared
/// over. Both halves decide which face the run ends up in.
type FontRequest = (String, TextScript);

fn collect_document_font_requests(doc: &Document) -> BTreeSet<FontRequest> {
    let mut fonts = BTreeSet::new();
    visit_document_fonts(doc, &mut |font, text| {
        fonts.extend(font.map(|font| (font.to_string(), text_script(text))));
        true
    });
    fonts
}

/// Whether this document names one of the unembedded poster faces whose
/// reproducible fallback is the bundled Noto Serif 2.015 (issue #1458).
///
/// Loading the two faces only for a document that can select them keeps the
/// generic Typst fallback order unchanged for every unrelated conversion.
pub(crate) fn document_requests_bundled_noto_serif(doc: &Document) -> bool {
    collect_document_font_requests(doc)
        .into_iter()
        .any(|(family, _)| {
            matches!(
                normalized_lookup_key(&family).as_str(),
                "avenir next lt pro" | "avenir next w1g medium" | "the hand black"
            )
        })
}

/// Whether this document names Aptos, whose reproducible fallback bundle is
/// Noto Sans 2.015. Explicitly supplied Aptos still leads the paint chain
/// (issue #1463).
pub(crate) fn document_requests_bundled_noto_sans(doc: &Document) -> bool {
    collect_document_font_requests(doc)
        .into_iter()
        .any(|(family, _)| normalized_lookup_key(&family) == "aptos")
}

/// Whether this document names Segoe UI, whose bundled OFL fallback is
/// Selawik 1.01 (issue #1472). Regular Basic Latin advances match, but its
/// line metrics differ from the source face (#1603).
pub(crate) fn document_requests_bundled_selawik(doc: &Document) -> bool {
    collect_document_font_requests(doc)
        .into_iter()
        .any(|(family, _)| normalized_lookup_key(&family) == "segoe ui")
}

/// Whether the document has a text whose face only the font search can find.
pub(crate) fn document_requests_font_families(doc: &Document) -> bool {
    !visit_document_fonts(doc, &mut text_uses_context_free_fallbacks)
}

/// The face a run declaring `font_family` over `script` actually renders in, or
/// `None` when the declared family is installed and nothing is substituted.
///
/// The candidate order mirrors [`font_with_fallbacks_for_text`] exactly — the
/// script's own faces ahead of the family's substitute chain. Consulting only
/// the substitutes named a Chinese face for Korean text that renders in Malgun
/// Gothic, sending anyone reading the log after a substitution that never
/// happened (issue #617).
fn resolve_available_fallback(
    font_family: &str,
    script: TextScript,
    context: &FontSearchContext,
) -> Option<String> {
    // A symbol font draws its text although it covers no script.
    if installed_name(font_family, context).is_some_and(|family| {
        is_symbol_font(&family) || family_covers_or_is_unindexed(context, &family, script)
    }) {
        return None;
    }

    own_families(font_family, Some(context))
        .into_iter()
        .chain(
            script
                .fallbacks(family_is_serif(font_family))
                .iter()
                .map(|face| (*face).to_string()),
        )
        .chain(fallback_candidates(
            font_family,
            Some(context),
            ChainPurpose::Paint,
        ))
        .chain(context.last_resort_font_family().map(str::to_string))
        .find(|candidate| family_covers_or_is_unindexed(context, candidate, script))
        .or_else(|| (script != TextScript::Latin).then(|| ".notdef".to_string()))
}

fn family_covers_or_is_unindexed(
    context: &FontSearchContext,
    family: &str,
    script: TextScript,
) -> bool {
    context.has_family(family)
        && (!context.knows_script_coverage(family) || context.covers_script(family, script))
}

pub(crate) fn detect_missing_font_fallbacks_with_context(
    doc: &Document,
    context: &FontSearchContext,
) -> Vec<(String, String)> {
    let requested_fonts = collect_document_font_requests(doc);
    if requested_fonts.is_empty() {
        return Vec::new();
    }

    // A family resolving differently per script yields one warning per
    // resolution; a family used over several scripts that all land on the same
    // face yields one, hence the set rather than a plain map.
    with_fonts_of(doc, || {
        requested_fonts
            .into_iter()
            .filter_map(|(font, script)| {
                resolve_available_fallback(&font, script, context).map(|to| (font, to))
            })
            .collect::<BTreeSet<(String, String)>>()
            .into_iter()
            .collect()
    })
}

#[cfg(target_arch = "wasm32")]
pub fn detect_missing_font_fallbacks(
    _doc: &Document,
    _font_paths: &[PathBuf],
) -> Vec<(String, String)> {
    Vec::new()
}

#[cfg(test)]
#[path = "font_subst_tests.rs"]
mod tests;

#[cfg(test)]
#[path = "font_subst_east_asian_slot_tests.rs"]
mod east_asian_slot_tests;

#[cfg(test)]
#[path = "font_subst_own_families_tests.rs"]
mod own_families_tests;

#[cfg(test)]
#[path = "font_subst_request_tests.rs"]
mod request_tests;
