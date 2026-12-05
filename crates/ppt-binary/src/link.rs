//! Hyperlinks and click actions: the `MouseClickInteractiveInfoContainer` and
//! `MouseOverInteractiveInfoContainer` of a shape's client data or of a text range ([MS-PPT]
//! §2.6.8–2.6.11, §2.9.56–2.9.59), with link targets from the document's `ExObjListContainer`.
//!
//! What is read: jumps to the next, previous, first, last and last viewed slide and to the end of
//! the show; web and file links (the `TargetAtom`); named shows, programs to run and media to
//! play, as the `.pptx` reader keeps them; and "stop other sounds". What is left out: macros and
//! OLE verbs (the model holds neither), and a link to a specific slide of the same presentation, whose `LocationAtom` format
//! [MS-PPT] does not specify.

use std::cell::Cell;
use std::collections::HashMap;

use craft_pptx::SlideId;
use craft_pptx::text::{Action, Hyperlink};

use crate::doc::{cstring_units, rt};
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
        link_type: atom.u8(12)?,
        name,
    })
}

/// An action, or one whose text (a link target, a show name or a program path) is not copied yet.
enum Planned<'t> {
    Action(Action),
    Url(&'t str),
    CustomShow(&'t str),
    Program(&'t str),
}

/// What `info` does, without copying any text. `None` for no action, one the model can't hold,
/// or a link whose target is missing.
fn plan<'t>(info: &'t Info, targets: &'t HashMap<u32, String>) -> Option<Planned<'t>> {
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
            LT_URL | LT_OTHER_PRESENTATION | LT_OTHER_FILE => {
                return Some(Planned::Url(targets.get(&info.link).filter(|t| !t.is_empty())?));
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
pub fn resolves(info: &Info, targets: &HashMap<u32, String>) -> bool {
    plan(info, targets).is_some()
}

/// The action `info` performs, with `targets` the document's hyperlink targets by id. The text
/// an action copies (a link's target, a show name or a program path) is charged to `budget`
/// (bytes left of [`MAX_LINK_TARGET_BYTES`]). `None` for no action, one the model can't hold, a
/// link whose target is missing, or one past the budget.
pub fn hyperlink(info: &Info, targets: &HashMap<u32, String>, budget: &Cell<usize>) -> Option<Hyperlink> {
    let copy = |text: &str| {
        budget.set(budget.get().checked_sub(text.len())?);
        Some(text.to_owned())
    };
    let action = match plan(info, targets)? {
        Planned::Action(action) => action,
        Planned::Url(target) => Action::Url { url: copy(target)? },
        Planned::CustomShow(name) => Action::CustomShow { name: copy(name)?, returns: info.show_returns },
        Planned::Program(path) => Action::Program { path: copy(path)? },
    };
    Some(Hyperlink { action, tooltip: String::new(), highlight_click: false, sound: None, stop_sound: info.stop_sound, zoom_return: None })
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
pub(crate) struct Links {
    list: Vec<Vec<u8>>,
    /// Each link's target and location, for the document's `_PID_HLINKS` list.
    pub targets: Vec<(String, String)>,
    pub slides: HashMap<SlideId, (u32, u32)>,
}

impl Links {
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
