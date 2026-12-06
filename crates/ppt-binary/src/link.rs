//! Hyperlinks and click actions: the `MouseClickInteractiveInfoContainer` and
//! `MouseOverInteractiveInfoContainer` of a shape's client data or of a text range ([MS-PPT]
//! §2.6.8–2.6.11, §2.9.56–2.9.59), with link targets from the document's `ExObjListContainer`.
//!
//! What is read: jumps to the next, previous, first, last and last viewed slide, to a slide of
//! this presentation and to the end of the show; web and file links (the `TargetAtom`, with a
//! file's `LocationAtom` after a `#`, as a `.pptx` link keeps a place in its target); named shows,
//! programs to run and media to play, as the `.pptx` reader keeps them; "stop other sounds"; and
//! whether the link is highlighted when clicked. The sound to play is kept as the soundIdRef,
//! which the caller resolves against the sound collection. What is left out: macros and OLE verbs
//! (the model holds neither).
//!
//! [MS-PPT] does not give a slide link's `LocationAtom` format; files hold "slideId,slideNumber,
//! title" there, and "Slide n" as the friendly name. The slide is found by the id, else the
//! number, else the friendly name's number; a link none of them finds is left out.

use std::cell::Cell;
use std::collections::{HashMap, HashSet};

use craft_pptx::text::{Action, Hyperlink};
use craft_pptx::{Shape, SlideId};

use crate::doc::{LinkTarget, cstring_units, rt};
use crate::record::Rec;

/// `MouseClickInteractiveInfoContainer` / `MouseClickTextInteractiveInfoAtom` record instance.
pub const CLICK: u16 = 0;
/// `MouseOverInteractiveInfoContainer` / `MouseOverTextInteractiveInfoAtom` record instance.
pub const OVER: u16 = 1;

// InteractiveInfoActionEnum (§2.13.13).
const RUN_PROGRAM: u8 = 0x02;
const JUMP: u8 = 0x03;
const HYPERLINK: u8 = 0x04;
const MEDIA: u8 = 0x06;
const CUSTOM_SHOW: u8 = 0x07;

// LinkToEnum (§2.13.15).
const LT_NEXT_SLIDE: u8 = 0x00;
const LT_PREVIOUS_SLIDE: u8 = 0x01;
const LT_FIRST_SLIDE: u8 = 0x02;
const LT_LAST_SLIDE: u8 = 0x03;
const LT_SLIDE_NUMBER: u8 = 0x07;
const LT_URL: u8 = 0x08;
const LT_OTHER_PRESENTATION: u8 = 0x09;
const LT_OTHER_FILE: u8 = 0x0A;

/// `MacroNameAtom`'s CString instance (§2.6.11).
const MACRO_NAME: u16 = 2;

/// The most text a document's actions copy out, in bytes: link targets, show names and program
/// paths together. Many actions can name one target, and one range's action is copied into each
/// of its runs, so without a total a small file could ask for one long text over and over; an
/// action past this total is left out.
pub const MAX_LINK_TARGET_BYTES: usize = 16 << 20;

/// An `InteractiveInfoAtom` (§2.6.10) and its container's `MacroNameAtom`.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct Info {
    action: u8,
    jump: u8,
    link: u32,
    link_type: u8,
    stop_sound: bool,
    /// The sound to play (`SoundIdRef`), 0 for none.
    pub(crate) sound: u32,
    show_returns: bool,
    highlight_click: bool,
    /// The macro, program or named show.
    name: String,
}

/// Reads an `InteractiveInfo` container (`MouseClick…` or `MouseOver…`, told apart by its
/// instance). `None` when its atom is missing or short.
pub fn read(container: &Rec) -> Option<Info> {
    let atom = container.child(rt::INTERACTIVE_INFO_ATOM)?;
    // soundIdRef (4), exHyperlinkIdRef (4), action, oleVerb, jump, flags, hyperlinkType.
    let sound = atom.u32(0)?;
    let flags = atom.u8(11)?;
    let name = container
        .children()
        .find(|r| r.kind == rt::CSTRING && r.instance == MACRO_NAME)
        .map(|r| String::from_utf16_lossy(&cstring_units(r.data).collect::<Vec<u16>>()))
        .unwrap_or_default();
    Some(Info {
        link: atom.u32(4)?,
        action: atom.u8(8)?,
        jump: atom.u8(10)?,
        // fAnimated is bit 0, fStopSound bit 1, fCustomShowReturn bit 2. fStopSound is ignored
        // when soundIdRef names a sound to play.
        stop_sound: flags & 0x02 != 0 && sound == 0,
        show_returns: flags & 0x04 != 0,
        sound,
        highlight_click: flags & 0x01 != 0,
        link_type: atom.u8(12)?,
        name,
    })
}

/// What links resolve against: the document's hyperlinks by `exHyperlinkId`, and its slides.
#[derive(Debug, Default)]
pub struct Links {
    pub targets: HashMap<u32, LinkTarget>,
    /// Slides by persist `slideId` (`SlidePersistAtom`).
    pub slide_ids: HashMap<u32, SlideId>,
    /// The file's slides in order, read or not: slide number n is `slides[n - 1]`, `None` for a
    /// slide that is not read.
    pub slides: Vec<Option<SlideId>>,
}

impl Links {
    /// The slide a slide link names: by the location's slide id, else its slide number, else the
    /// number in a friendly name "Slide n".
    fn slide(&self, t: &LinkTarget) -> Option<SlideId> {
        let mut fields = t.location.splitn(3, ',').map(str::trim);
        if let Some(id) = fields.next().and_then(|f| f.parse::<u32>().ok()).and_then(|id| self.slide_ids.get(&id)) {
            return Some(*id);
        }
        let numbered = |n: usize| self.slides.get(n.checked_sub(1)?).copied().flatten();
        let named = || numbered(t.friendly.trim().strip_prefix("Slide ")?.trim().parse::<usize>().ok()?);
        fields.next().and_then(|f| f.parse::<usize>().ok()).and_then(numbered).or_else(named)
    }
}

/// Leaves out every link to a slide in `gone` from `shapes` and their text, groups included: a
/// master's links are read before it is known which slides are read.
pub fn drop_slide_links(shapes: &mut [Shape], gone: &HashSet<SlideId>, depth: usize) {
    let to_gone = |h: &Option<Hyperlink>| matches!(h, Some(Hyperlink { action: Action::Slide { slide }, .. }) if gone.contains(slide));
    let clear = |h: &mut Option<Hyperlink>| {
        if to_gone(h) {
            *h = None;
        }
    };
    for s in shapes {
        clear(&mut s.click);
        clear(&mut s.hover);
        for p in s.text.iter_mut().flat_map(|t| t.paragraphs.iter_mut()) {
            for props in p.runs.iter_mut().map(|r| &mut r.props).chain([&mut p.end_props]) {
                clear(&mut props.link);
                clear(&mut props.hover);
            }
        }
        if depth < crate::record::MAX_DEPTH
            && let Some(children) = s.children_mut()
        {
            drop_slide_links(children, gone, depth + 1);
        }
    }
}

/// An action, or one whose text (a link target, a show name or a program path) is not copied yet.
enum Planned<'t> {
    Action(Action),
    /// A target, and a place in it to add after a `#`.
    Url(&'t str, Option<&'t str>),
    CustomShow(&'t str),
    Program(&'t str),
}

/// What `info` does, without copying any text. `None` for no action, one the model can't hold,
/// or a link whose target (or slide) is missing.
fn plan<'t>(info: &'t Info, links: &'t Links) -> Option<Planned<'t>> {
    let named = Some(info.name.as_str()).filter(|n| !n.is_empty());
    let action = match info.action {
        // InteractiveInfoJumpEnum (§2.13.14).
        JUMP => match info.jump {
            0x01 => Action::NextSlide,
            0x02 => Action::PreviousSlide,
            0x03 => Action::FirstSlide,
            0x04 => Action::LastSlide,
            0x05 => Action::LastViewed,
            0x06 => Action::EndShow,
            _ => return None,
        },
        HYPERLINK => match info.link_type {
            LT_NEXT_SLIDE => Action::NextSlide,
            LT_PREVIOUS_SLIDE => Action::PreviousSlide,
            LT_FIRST_SLIDE => Action::FirstSlide,
            LT_LAST_SLIDE => Action::LastSlide,
            LT_SLIDE_NUMBER => Action::Slide { slide: links.slide(links.targets.get(&info.link)?)? },
            LT_URL => {
                // A web link may keep its address in the friendly name alone, ended by a CR.
                let t = links.targets.get(&info.link)?;
                let url = if t.target.is_empty() { t.friendly.trim_end_matches(['\r', ' ']) } else { t.target.as_str() };
                return Some(Planned::Url(Some(url).filter(|u| !u.is_empty())?, None));
            }
            LT_OTHER_PRESENTATION | LT_OTHER_FILE => {
                let t = links.targets.get(&info.link).filter(|t| !t.target.is_empty())?;
                return Some(Planned::Url(&t.target, Some(t.location.as_str()).filter(|l| !l.is_empty())));
            }
            _ => return None,
        },
        CUSTOM_SHOW => return Some(Planned::CustomShow(named?)),
        RUN_PROGRAM => return Some(Planned::Program(named?)),
        MEDIA => Action::PlayMedia,
        _ => return None,
    };
    Some(Planned::Action(action))
}

/// Whether [`hyperlink`] gives `info` an action, given enough of the link-target budget.
pub fn resolves(info: &Info, links: &Links) -> bool {
    plan(info, links).is_some()
}

/// The action `info` performs, with `links` the document's hyperlinks and slides. The text an
/// action copies (a link's target, a show name or a program path) is charged to `budget` (bytes
/// left of [`MAX_LINK_TARGET_BYTES`]). `None` for no action, one the model can't hold, a link
/// whose target (or slide) is missing, or one past the budget.
pub fn hyperlink(info: &Info, links: &Links, budget: &Cell<usize>) -> Option<Hyperlink> {
    // Charged before anything is copied.
    let copy = |parts: &[&str]| {
        budget.set(budget.get().checked_sub(parts.iter().map(|p| p.len()).sum())?);
        Some(parts.concat())
    };
    let action = match plan(info, links)? {
        Planned::Action(action) => action,
        Planned::Url(target, None) => Action::Url { url: copy(&[target])? },
        Planned::Url(target, Some(place)) => Action::Url { url: copy(&[target, "#", place])? },
        Planned::CustomShow(name) => Action::CustomShow { name: copy(&[name])?, returns: info.show_returns },
        Planned::Program(path) => Action::Program { path: copy(&[path])? },
    };
    Some(Hyperlink {
        action,
        tooltip: String::new(),
        highlight_click: info.highlight_click,
        sound: None,
        stop_sound: info.stop_sound,
        zoom_return: None,
    })
}

// The write side.

/// What the export report names for an action sound the file can't hold.
pub(crate) const LOST_SOUND: &str = "click action sounds that aren't embedded WAV or AIFF";

/// The sound id `h` plays, from `sounds`, and whether it has a sound that can't be written.
pub(crate) fn sound_id(h: &Hyperlink, sounds: &mut crate::sound::Collection) -> (Option<u32>, bool) {
    let id = h.sound.and_then(|m| sounds.id(m));
    (id, h.sound.is_some() && id.is_none())
}

/// The text range a text action covers (`TextInteractiveInfoAtom`).
pub(crate) const TEXT_INTERACTIVE_INFO: u16 = rt::TEXT_INTERACTIVE_INFO_ATOM;
const EX_OBJ_LIST_ATOM: u16 = 0x040A;
/// `CString` instances in an `ExHyperlinkContainer`.
const FRIENDLY_NAME: u16 = 0;
const TARGET: u16 = 1;
const LOCATION: u16 = 3;
/// `InteractiveInfoAtom` flag bits: fAnimated, fStopSound, fCustomShowReturn.
const ANIMATED: u8 = 0x1;
const STOP_SOUND: u8 = 0x2;
const CUSTOM_SHOW_RETURN: u8 = 0x4;

/// The document's hyperlink list being written, and the slides' file ids by model id.
#[derive(Default)]
pub(crate) struct LinkList {
    list: Vec<Vec<u8>>,
    /// Each link's target and location, for the document's `_PID_HLINKS` list.
    pub targets: Vec<(String, String)>,
    pub slides: HashMap<SlideId, (u32, u32)>,
}

impl LinkList {
    fn hyperlink(&mut self, friendly: &str, target: Option<&str>, location: Option<&str>) -> u32 {
        let id = self.list.len() as u32 + 1;
        let text = |inst: u16, s: &str| crate::write::atom(rt::CSTRING, inst, &s.encode_utf16().flat_map(u16::to_le_bytes).collect::<Vec<u8>>());
        let mut kids = vec![crate::write::atom(rt::EX_HYPERLINK_ATOM, 0, &id.to_le_bytes()), text(FRIENDLY_NAME, friendly)];
        kids.extend(target.map(|t| text(TARGET, t)));
        kids.extend(location.map(|l| text(LOCATION, l)));
        self.list.push(crate::write::container(rt::EX_HYPERLINK, 0, &kids));
        self.targets.push((target.unwrap_or_default().to_owned(), location.unwrap_or_default().to_owned()));
        id
    }

    /// The `InteractiveInfoContainer` for a link, click (instance 0) or mouse over (1), with the
    /// id of its sound in the document's collection; `None` when its target can't be written (a
    /// slide not in the file).
    pub fn info(&mut self, h: &Hyperlink, instance: u16, sound: Option<u32>) -> Option<Vec<u8>> {
        let mut a = [0u8; 16];
        let mut name = None;
        let (action, jump, link_to, link) = match &h.action {
            Action::NextSlide => (JUMP, 1, 0, 0),
            Action::PreviousSlide => (JUMP, 2, 1, 0),
            Action::FirstSlide => (JUMP, 3, 2, 0),
            Action::LastSlide => (JUMP, 4, 3, 0),
            Action::LastViewed => (JUMP, 5, 0xFF, 0),
            Action::EndShow => (JUMP, 6, 0xFF, 0),
            Action::Slide { slide } => {
                let (id, n) = *self.slides.get(slide)?;
                let title = format!("Slide {n}");
                (HYPERLINK, 0, LT_SLIDE_NUMBER, self.hyperlink(&title, None, Some(&format!("{id},{n},{title}"))))
            }
            Action::Url { url } => (HYPERLINK, 0, LT_URL, self.hyperlink(url, Some(url), None)),
            Action::Program { path } => {
                name = Some(path.as_str());
                (RUN_PROGRAM, 0, 0xFF, 0)
            }
            Action::PlayMedia => (MEDIA, 0, 0xFF, 0),
            Action::CustomShow { name: show, .. } => {
                name = Some(show.as_str());
                (CUSTOM_SHOW, 0, 6, 0)
            }
        };
        a[0..4].copy_from_slice(&sound.unwrap_or(0).to_le_bytes());
        a[4..8].copy_from_slice(&link.to_le_bytes());
        (a[8], a[10], a[12]) = (action, jump, link_to);
        let returns = matches!(h.action, Action::CustomShow { returns: true, .. });
        a[11] =
            if h.highlight_click { ANIMATED } else { 0 } | if h.stop_sound { STOP_SOUND } else { 0 } | if returns { CUSTOM_SHOW_RETURN } else { 0 };
        let mut kids = vec![crate::write::atom(rt::INTERACTIVE_INFO_ATOM, 0, &a)];
        if let Some(n) = name {
            kids.push(crate::write::atom(rt::CSTRING, MACRO_NAME, &n.encode_utf16().flat_map(u16::to_le_bytes).collect::<Vec<u8>>()));
        }
        Some(crate::write::container(rt::INTERACTIVE_INFO, instance, &kids))
    }

    /// The document's `ExObjListContainer`, when any link was written.
    pub fn list(&self) -> Option<Vec<u8>> {
        if self.list.is_empty() {
            return None;
        }
        let mut kids = vec![crate::write::atom(EX_OBJ_LIST_ATOM, 0, &(self.list.len() as u32).to_le_bytes())];
        kids.extend(self.list.iter().cloned());
        Some(crate::write::container(rt::EX_OBJ_LIST, 0, &kids))
    }
}
