//! Links and click actions ([MS-PPT] 2.10.17-2.10.19, 2.11.x): an `InteractiveInfoContainer` (click,
//! instance 0, or mouse over, instance 1) on a shape's client data, or in its text before the
//! `TextInteractiveInfoAtom` giving the characters it covers. Its atom names the action; URLs and
//! slide targets live in the document's `ExHyperlinkContainer`s.

use std::collections::HashMap;

use craft_pptx::SlideId;
use craft_pptx::text::{Action, Hyperlink};

use crate::doc::{cstring_units, rt};
use crate::record::Rec;

pub(crate) const INTERACTIVE_INFO: u16 = 0x0FF2;
const INTERACTIVE_INFO_ATOM: u16 = 0x0FF3;
pub(crate) const TEXT_INTERACTIVE_INFO: u16 = 0x0FDF;
pub(crate) const EX_OBJ_LIST: u16 = 0x0409;
const EX_OBJ_LIST_ATOM: u16 = 0x040A;
const EX_HYPERLINK: u16 = 0x0FD7;
const EX_HYPERLINK_ATOM: u16 = 0x0FD3;

/// `CString` instances in an `ExHyperlinkContainer`, and of a `MacroNameAtom`.
const FRIENDLY_NAME: u16 = 0;
const TARGET: u16 = 1;
const MACRO_NAME: u16 = 2;
const LOCATION: u16 = 3;

/// Actions (`InteractiveInfoActionEnum`).
const PROGRAM: u8 = 2;
const JUMP: u8 = 3;
const HYPERLINK: u8 = 4;
const MEDIA: u8 = 6;
const CUSTOM_SHOW: u8 = 7;

/// Flag bits (the byte at +11).
const ANIMATED: u8 = 0x1;
const STOP_SOUND: u8 = 0x2;
const CUSTOM_SHOW_RETURN: u8 = 0x4;

/// `LinkToEnum`.
const LT_SLIDE: u8 = 7;
const LT_URL: u8 = 8;

/// Hyperlinks a document may list; more are left out.
const MAX_LINKS: usize = 100_000;

/// An `InteractiveInfoContainer`'s atom body and macro name, as read.
#[derive(Clone, Debug, Default)]
pub struct LinkInfo {
    pub atom: Vec<u8>,
    pub name: Option<String>,
}

impl LinkInfo {
    /// The sound the action plays (`soundIdRef`), if any.
    pub fn sound(&self) -> Option<u32> {
        self.atom.get(..4).map(|b| u32::from_le_bytes([b[0], b[1], b[2], b[3]])).filter(|&id| id != 0)
    }
}

fn cstring(r: &Rec) -> String {
    String::from_utf16_lossy(&cstring_units(r.data).collect::<Vec<u16>>())
}

/// The action in an `InteractiveInfoContainer`.
pub(crate) fn info(r: &Rec) -> Option<LinkInfo> {
    let atom = r.child(INTERACTIVE_INFO_ATOM)?;
    let name = r.children().find(|c| c.kind == rt::CSTRING && c.instance == MACRO_NAME).map(|c| cstring(&c));
    Some(LinkInfo { atom: atom.data.to_vec(), name })
}

/// A hyperlink's friendly name, target and location.
type Target = (String, String, String);

/// The document's hyperlinks (by id) and its slides (by slide id, and in order), to resolve
/// actions against.
#[derive(Default)]
pub(crate) struct Targets {
    pub links: HashMap<u32, Target>,
    pub slides: HashMap<u32, SlideId>,
    pub order: Vec<SlideId>,
}

impl Targets {
    pub fn read(document: &Rec) -> Self {
        let mut t = Targets::default();
        let Some(list) = document.child(EX_OBJ_LIST) else { return t };
        for h in list.children_of(EX_HYPERLINK).take(MAX_LINKS) {
            let Some(id) = h.child(EX_HYPERLINK_ATOM).and_then(|a| a.u32(0)) else { continue };
            let s = |inst: u16| h.children().find(|c| c.kind == rt::CSTRING && c.instance == inst).map(|c| cstring(&c)).unwrap_or_default();
            t.links.insert(id, (s(FRIENDLY_NAME), s(TARGET), s(LOCATION)));
        }
        t
    }

    /// The model's link for an action; `None` for no action or one the model has no form for
    /// (macros, OLE verbs).
    pub fn resolve(&self, l: &LinkInfo) -> Option<Hyperlink> {
        let a = &l.atom;
        let link_id = u32::from_le_bytes(a.get(4..8)?.try_into().ok()?);
        let (action, jump, flags, link_to) = (*a.get(8)?, *a.get(10)?, *a.get(11)?, *a.get(12)?);
        let (friendly, target, location) = self.links.get(&link_id).cloned().unwrap_or_default();
        // Older writers keep only the friendly name: the URL, or "Slide n".
        let slide = || match location.split(',').next().and_then(|i| i.trim().parse::<u32>().ok()) {
            Some(id) if !location.is_empty() => self.slides.get(&id).copied(),
            _ => self.order.get(friendly.rsplit(' ').next()?.parse::<usize>().ok()?.checked_sub(1)?).copied(),
        };
        let jump_to = |j: u8| {
            Some(match j {
                1 => Action::NextSlide,
                2 => Action::PreviousSlide,
                3 => Action::FirstSlide,
                4 => Action::LastSlide,
                5 => Action::LastViewed,
                6 => Action::EndShow,
                _ => return None,
            })
        };
        let action = match action {
            PROGRAM => Action::Program { path: l.name.clone().filter(|n| !n.is_empty())? },
            JUMP => jump_to(jump)?,
            HYPERLINK => match link_to {
                0..=3 => jump_to(link_to + 1)?,
                // "slide id,slide number,title".
                LT_SLIDE => Action::Slide { slide: slide()? },
                _ if !target.is_empty() => Action::Url { url: if location.is_empty() { target } else { format!("{target}#{location}") } },
                _ if !friendly.is_empty() => Action::Url { url: friendly.trim_end().to_string() },
                _ => return None,
            },
            MEDIA => Action::PlayMedia,
            CUSTOM_SHOW => Action::CustomShow { name: l.name.clone()?, returns: flags & CUSTOM_SHOW_RETURN != 0 },
            _ => return None,
        };
        Some(Hyperlink {
            action,
            tooltip: String::new(),
            highlight_click: flags & ANIMATED != 0,
            sound: None,
            stop_sound: flags & STOP_SOUND != 0,
            zoom_return: None,
        })
    }
}

/// What the export report names for an action sound the file can't hold.
pub(crate) const LOST_SOUND: &str = "click action sounds that aren't embedded WAV or AIFF";

/// The sound id `h` plays, from `sounds`, and whether it has a sound that can't be written.
pub(crate) fn sound_id(h: &Hyperlink, sounds: &mut crate::sound::Collection) -> (Option<u32>, bool) {
    let id = h.sound.and_then(|m| sounds.id(m));
    (id, h.sound.is_some() && id.is_none())
}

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
        let mut kids = vec![crate::write::atom(EX_HYPERLINK_ATOM, 0, &id.to_le_bytes()), text(FRIENDLY_NAME, friendly)];
        kids.extend(target.map(|t| text(TARGET, t)));
        kids.extend(location.map(|l| text(LOCATION, l)));
        self.list.push(crate::write::container(EX_HYPERLINK, 0, &kids));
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
                (HYPERLINK, 0, LT_SLIDE, self.hyperlink(&title, None, Some(&format!("{id},{n},{title}"))))
            }
            Action::Url { url } => (HYPERLINK, 0, LT_URL, self.hyperlink(url, Some(url), None)),
            Action::Program { path } => {
                name = Some(path.as_str());
                (PROGRAM, 0, 0xFF, 0)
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
        let mut kids = vec![crate::write::atom(INTERACTIVE_INFO_ATOM, 0, &a)];
        if let Some(n) = name {
            kids.push(crate::write::atom(rt::CSTRING, MACRO_NAME, &n.encode_utf16().flat_map(u16::to_le_bytes).collect::<Vec<u8>>()));
        }
        Some(crate::write::container(INTERACTIVE_INFO, instance, &kids))
    }

    /// The document's `ExObjListContainer`, when any link was written.
    pub fn list(&self) -> Option<Vec<u8>> {
        if self.list.is_empty() {
            return None;
        }
        let mut kids = vec![crate::write::atom(EX_OBJ_LIST_ATOM, 0, &(self.list.len() as u32).to_le_bytes())];
        kids.extend(self.list.iter().cloned());
        Some(crate::write::container(EX_OBJ_LIST, 0, &kids))
    }
}
