//! Round trips: a presentation written here and read back by this crate's reader.
#![allow(clippy::unwrap_used, clippy::panic)]

use std::sync::Arc;

use craft_pptx::text::{Action, Align, Bullet, Hyperlink, ParaProps};
use craft_pptx::{
    ColorRef, Defaults, Fill, Line, Paragraph, PhType, Placeholder, Presentation, Rgba, Run, RunProps, Shape, ShapeId, ShapeKind, Size, Slide,
    SlideId, TextBody, Xfrm,
};

use crate::doc::rt;
use crate::tests::AppDefaults;

fn png() -> Vec<u8> {
    let mut buf = std::io::Cursor::new(Vec::new());
    image::RgbaImage::from_pixel(3, 2, image::Rgba([10, 200, 30, 255])).write_to(&mut buf, image::ImageFormat::Png).unwrap();
    buf.into_inner()
}

fn shape(id: u32, x: [f64; 4]) -> Shape {
    Shape { id: ShapeId(id), name: format!("Shape {id}"), xfrm: Some(Xfrm::new(x[0], x[1], x[2], x[3])), ..Default::default() }
}

/// A deck with a title, a formatted text box, a filled shape, a picture, a group, notes and a
/// hidden second slide.
fn deck() -> Presentation {
    let size = Size::new(720.0, 540.0);
    let (master, next) = AppDefaults.master(size, 0);
    let layout = master.layouts.iter().find(|l| l.kind == craft_pptx::LayoutType::TitleAndContent).unwrap().id;
    let blank = master.layouts.iter().find(|l| l.kind == craft_pptx::LayoutType::Blank).unwrap().id;
    let mut p = Presentation { slide_size: size, notes_size: Size::new(540.0, 720.0), next_id: next + 1, ..Default::default() };
    p.masters.push(Arc::new(master));
    let media = p.add_media("image1.png", "image/png", png()).unwrap();

    let mut title = shape(1001, [40.0, 30.0, 640.0, 80.0]);
    title.ph = Some(Placeholder { kind: PhType::Title, ..Default::default() });
    title.text = Some(TextBody::from_text("Quarterly review"));

    let mut tb = shape(1002, [60.0, 150.0, 300.0, 100.0]);
    tb.text_box = true;
    let red = Fill::solid(ColorRef::rgb(Rgba::rgb(200, 20, 20)));
    let run =
        |text: &str, bold: bool| Run::with(text, RunProps { bold: Some(bold), size: Some(28.0), fill: Some(red.clone()), ..Default::default() });
    tb.text = Some(TextBody {
        paragraphs: vec![
            Paragraph { runs: vec![run("Plain ", false), run("bold", true)], ..Default::default() },
            Paragraph {
                level: 1,
                props: ParaProps { align: Some(Align::Center), bullet: Some(Bullet::Char { char: "•".into() }), ..Default::default() },
                runs: vec![run("Second Ω é", false)],
                ..Default::default()
            },
        ],
        ..Default::default()
    });

    let mut rect = shape(1003, [400.0, 150.0, 200.0, 120.0]);
    rect.fill = Some(Fill::solid(ColorRef::rgb(Rgba::rgb(30, 60, 220))));
    rect.line = Some(Line::solid(ColorRef::rgb(Rgba::rgb(0, 0, 0)), 3.0));
    rect.xfrm.as_mut().unwrap().rot = 30.0;

    let mut pic = shape(1004, [60.0, 300.0, 150.0, 100.0]);
    pic.kind = ShapeKind::Picture { fill: craft_pptx::style::PictureFill { media, ..Default::default() } };

    let mut a = shape(1006, [0.0, 0.0, 100.0, 100.0]);
    a.fill = Some(Fill::solid(ColorRef::rgb(Rgba::rgb(250, 200, 0))));
    let mut b = shape(1007, [100.0, 100.0, 100.0, 100.0]);
    b.geom = craft_pptx::Geom::Preset { name: "ellipse".into(), adj: vec![] };
    let mut group = shape(1005, [400.0, 320.0, 100.0, 100.0]);
    group.kind = ShapeKind::Group { children: vec![a, b], child: Xfrm::new(0.0, 0.0, 200.0, 200.0) };

    p.slides.push(Arc::new(Slide {
        id: SlideId(256),
        layout,
        shapes: vec![title, tb, rect, pic, group],
        notes: TextBody::from_text("Speak slowly\nThen stop"),
        show_master_shapes: true,
        ..Default::default()
    }));
    p.slides.push(Arc::new(Slide {
        id: SlideId(257),
        layout: blank,
        hidden: true,
        shapes: vec![shape(1010, [10.0, 10.0, 50.0, 50.0])],
        ..Default::default()
    }));
    p
}

fn read(bytes: &[u8]) -> Presentation {
    assert!(crate::sniff(bytes));
    crate::import(bytes, &AppDefaults).unwrap()
}

fn find(s: &Slide, f: impl Fn(&Shape) -> bool) -> &Shape {
    s.shapes.iter().find(|sh| f(sh)).unwrap()
}

#[test]
fn a_written_deck_reads_back_with_its_slides_text_and_shapes() {
    let p = deck();
    let back = read(&crate::export(&p).unwrap());
    assert_eq!(back.slides.len(), p.slides.len());
    let s = &back.slides[0];
    let title = find(s, |sh| sh.ph_type() == Some(PhType::Title));
    assert_eq!(title.text.as_ref().unwrap().text(), "Quarterly review");
    assert_eq!(s.notes.text(), "Speak slowly\nThen stop");
    assert!(back.slides[1].hidden && !s.hidden);

    let tb = find(s, |sh| sh.text.as_ref().is_some_and(|t| t.text().starts_with("Plain")));
    let t = tb.text.as_ref().unwrap();
    assert_eq!(t.text(), "Plain bold\nSecond Ω é");
    let bold: Vec<bool> = t.paragraphs[0].runs.iter().map(|r| r.props.bold == Some(true)).collect();
    assert_eq!(bold, [false, true]);
    let second = &t.paragraphs[1];
    assert_eq!((second.level, second.props.align), (1, Some(Align::Center)));
    assert!(matches!(&second.props.bullet, Some(Bullet::Char { char }) if char == "•"));
    let run = &t.paragraphs[0].runs[0].props;
    assert_eq!(run.size, Some(28.0));
    assert_eq!(run.fill, Some(Fill::solid(ColorRef::rgb(Rgba::rgb(200, 20, 20)))));
    let x = tb.xfrm.unwrap();
    assert!((x.x - 60.0).abs() < 0.2 && (x.w - 300.0).abs() < 0.2, "{x:?}");

    let rect = find(s, |sh| sh.fill == Some(Fill::solid(ColorRef::rgb(Rgba::rgb(30, 60, 220)))));
    let rx = rect.xfrm.unwrap();
    assert!((rx.rot - 30.0).abs() < 0.01 && (rx.w - 200.0).abs() < 0.2);
    let line = rect.line.as_ref().unwrap();
    assert!((line.width.unwrap() - 3.0).abs() < 0.01);

    let pic = find(s, |sh| matches!(sh.kind, ShapeKind::Picture { .. }));
    let ShapeKind::Picture { fill } = &pic.kind else { panic!("not a picture") };
    assert_eq!(back.media(fill.media).unwrap().data.as_slice(), png().as_slice());

    let group = find(s, |sh| matches!(sh.kind, ShapeKind::Group { .. }));
    let ShapeKind::Group { children, .. } = &group.kind else { panic!("not a group") };
    assert_eq!(children.len(), 2);
    // The second child sits in the group's lower right quarter.
    let (g, c) = (group.xfrm.unwrap(), children[1].xfrm.unwrap());
    assert!(c.x > g.x + g.w / 2.0 - 0.5 && c.y > g.y + g.h / 2.0 - 0.5, "{c:?} in {g:?}");
    assert_eq!(children[1].geom, craft_pptx::Geom::Preset { name: "ellipse".into(), adj: vec![] });
}

#[test]
fn a_deck_read_from_a_file_writes_back_the_same_text() {
    let first = crate::import(&crate::tests::file(), &AppDefaults).unwrap();
    let again = read(&crate::export(&first).unwrap());
    let texts = |p: &Presentation| {
        p.slides
            .iter()
            .map(|s| (s.shapes.iter().filter_map(|sh| sh.text.as_ref().map(TextBody::text)).collect::<Vec<_>>(), s.notes.text()))
            .collect::<Vec<_>>()
    };
    assert_eq!(texts(&again), texts(&first));
    assert_eq!(again.slides.iter().map(|s| s.hidden).collect::<Vec<_>>(), first.slides.iter().map(|s| s.hidden).collect::<Vec<_>>());
}

#[test]
fn what_the_file_cannot_hold_is_named() {
    let mut p = deck();
    let s = Arc::make_mut(&mut p.slides[0]);
    let mut ink = shape(1020, [0.0, 0.0, 10.0, 10.0]);
    ink.kind = ShapeKind::Ink { strokes: vec![] };
    s.shapes.push(ink);
    let mut gear = shape(1022, [40.0, 20.0, 10.0, 10.0]);
    gear.geom = craft_pptx::Geom::Preset { name: "gear6".into(), adj: vec![] };
    s.shapes.push(gear);
    let written = s.shapes.len();
    let (bytes, lost) = crate::export_report(&p).unwrap();
    assert!(lost.iter().any(|l| l.contains("ink")), "{lost:?}");
    // A preset PowerPoint 97 has no shape type for is named, and the check says so beforehand.
    assert!(lost.iter().any(|l| l.contains("rectangles")), "{lost:?}");
    assert!(!crate::writable_preset("gear6") && crate::writable_preset("rightArrow"));
    let back = read(&bytes);
    assert!(back.slides[0].shapes.len() < written);
    let gear = find(&back.slides[0], |sh| sh.name == "Shape 1022");
    assert!(matches!(&gear.geom, craft_pptx::Geom::Preset { name, .. } if name == "rect"), "{:?}", gear.geom);
    // Only the ink is left out.
    let names: Vec<&str> = back.slides[0].shapes.iter().map(|s| s.name.as_str()).collect();
    for kept in p.slides[0].shapes.iter().filter(|s| !matches!(s.kind, ShapeKind::Ink { .. })) {
        assert!(names.contains(&kept.name.as_str()), "{} missing from {names:?}", kept.name);
    }
    let (_, clean) = crate::export_report(&deck()).unwrap();
    assert!(clean.is_empty(), "{clean:?}");
}

fn link(action: Action) -> Hyperlink {
    Hyperlink { action, tooltip: String::new(), highlight_click: true, sound: None, stop_sound: false, zoom_return: None }
}

#[test]
fn links_and_actions_on_shapes_and_text_read_back() {
    let mut p = deck();
    let second = p.slides[1].id;
    let s = Arc::make_mut(&mut p.slides[0]);
    let mut button = shape(1021, [20.0, 20.0, 10.0, 10.0]);
    button.click = Some(link(Action::Slide { slide: second }));
    button.hover = Some(link(Action::Url { url: "https://example.com/a".into() }));
    s.shapes.push(button);
    let mut back_button = shape(1022, [40.0, 20.0, 10.0, 10.0]);
    back_button.click = Some(link(Action::PreviousSlide));
    s.shapes.push(back_button);
    // A run in a free text box, and one in the title, which is outline text.
    let tb = s.shapes.iter_mut().find(|sh| sh.id == ShapeId(1002)).unwrap();
    tb.text.as_mut().unwrap().paragraphs[0].runs[1].props.link = Some(link(Action::Url { url: "mailto:a@example.com".into() }));
    let title = s.shapes.iter_mut().find(|sh| sh.id == ShapeId(1001)).unwrap();
    title.text.as_mut().unwrap().paragraphs[0].runs[0].props.hover = Some(link(Action::Program { path: "notes.txt".into() }));
    let (bytes, lost) = crate::export_report(&p).unwrap();
    assert!(lost.is_empty(), "{lost:?}");
    let back = read(&bytes);
    let s = &back.slides[0];
    let button = find(s, |sh| sh.name == "Shape 1021");
    // The reader leaves slide jumps out; the file names the slide where other readers find it.
    let file = craft_cfb::CompoundFile::open(&bytes).unwrap();
    let (list, ..) = crate::props::doc_summary_for_tests(&file.read_path_capped(crate::props::DOC_SUMMARY_STREAM, 1 << 20).unwrap());
    assert!(list.iter().any(|(t, l)| t.is_empty() && l.contains(",2,")), "{list:?}");
    assert_eq!(button.hover.as_ref().map(|h| &h.action), Some(&Action::Url { url: "https://example.com/a".into() }));
    assert_eq!(find(s, |sh| sh.name == "Shape 1022").click.as_ref().map(|h| &h.action), Some(&Action::PreviousSlide));
    let runs = |sh: &Shape| sh.text.as_ref().unwrap().paragraphs.iter().flat_map(|p| p.runs.clone()).collect::<Vec<_>>();
    let tb = runs(find(s, |sh| sh.name == "Shape 1002"));
    let linked: Vec<&str> = tb.iter().filter(|r| r.props.link.is_some()).map(|r| r.text.as_str()).collect();
    assert_eq!(linked, ["bold"]);
    let title = runs(find(s, |sh| sh.ph_type() == Some(PhType::Title)));
    assert!(title.iter().all(|r| r.props.hover.as_ref().map(|h| &h.action) == Some(&Action::Program { path: "notes.txt".into() })));
}

#[test]
fn a_slides_title_text_is_in_the_slide_list_where_the_outline_reads_it() {
    let bytes = crate::export(&deck()).unwrap();
    let file = craft_cfb::CompoundFile::open(&bytes).unwrap();
    let stream = file.read_path_capped(crate::DOCUMENT_STREAM, bytes.len() as u64).unwrap();
    let user = file.read_path_capped("Current User", bytes.len() as u64).unwrap();
    let d = crate::doc::read(&user, &stream).unwrap();
    // The first slide's title is outline text; the free text box keeps its own.
    assert_eq!(d.slides[0].outline.len(), 1);
    assert!(d.slides[1].outline.is_empty());
    let back = read(&bytes);
    let title = find(&back.slides[0], |sh| sh.ph_type() == Some(PhType::Title));
    assert_eq!(title.text.as_ref().unwrap().text(), "Quarterly review");
}

/// The document stream's top-level records, and the records under `kind` (searched depth first).
fn records(bytes: &[u8]) -> Vec<u8> {
    let file = craft_cfb::CompoundFile::open(bytes).unwrap();
    file.read_path_capped(crate::DOCUMENT_STREAM, bytes.len() as u64).unwrap()
}

fn each_record(b: &[u8], f: &mut dyn FnMut(&crate::record::Rec)) {
    for r in crate::record::Records::new(b) {
        f(&r);
        if r.ver == 0xF {
            each_record(r.data, f);
        }
    }
}

#[test]
fn record_versions_are_the_ones_the_format_requires() {
    let stream = records(&crate::export(&deck()).unwrap());
    let mut seen = vec![];
    each_record(&stream, &mut |r| {
        if let Some(v) = match r.kind {
            rt::DOCUMENT_ATOM | rt::NOTES_ATOM => Some(1),
            rt::SLIDE_ATOM => Some(2),
            _ => None,
        } {
            seen.push((r.kind, r.ver, v));
        }
    });
    assert!(seen.iter().any(|s| s.0 == rt::NOTES_ATOM));
    assert!(seen.iter().all(|(_, have, want)| have == want), "{seen:?}");
}

#[test]
fn shape_ids_stay_unique_when_a_drawing_fills_its_cluster() {
    let mut p = deck();
    let s = Arc::make_mut(&mut p.slides[0]);
    s.shapes.extend((0..1100).map(|i| shape(5000 + i, [1.0, 1.0, 5.0, 5.0])));
    let stream = records(&crate::export(&p).unwrap());
    let mut ids = vec![];
    each_record(&stream, &mut |r| {
        if r.kind == rt::FSP {
            ids.extend(r.u32(0));
        }
    });
    let n = ids.len();
    ids.sort_unstable();
    ids.dedup();
    assert!(n > 1100);
    assert_eq!(ids.len(), n, "a shape id is used twice");
}

#[test]
fn a_deck_with_more_pages_than_drawing_ids_is_refused() {
    let mut p = deck();
    let more = p.slides[0].clone();
    p.slides.extend((0..2100).map(|_| more.clone()));
    assert!(matches!(crate::export(&p), Err(crate::WriteError::TooLarge(_))));
}

#[test]
fn body_text_written_before_the_title_still_takes_the_second_outline_slot() {
    let mut p = deck();
    let s = Arc::make_mut(&mut p.slides[0]);
    let mut body = shape(1030, [40.0, 120.0, 640.0, 300.0]);
    body.ph = Some(Placeholder { kind: PhType::Body, idx: 1, ..Default::default() });
    body.text = Some(TextBody::from_text("Agenda"));
    s.shapes.insert(0, body);
    let bytes = crate::export(&p).unwrap();
    let file = craft_cfb::CompoundFile::open(&bytes).unwrap();
    let user = file.read_path_capped("Current User", bytes.len() as u64).unwrap();
    let stream = records(&bytes);
    let d = crate::doc::read(&user, &stream).unwrap();
    // Each block's header is numbered by its place, the title's first.
    let headers: Vec<(u16, u32)> =
        d.slides[0].outline.iter().map(|b| b.clone().next().map(|h| (h.instance, h.u32(0).unwrap_or(9))).unwrap()).collect();
    assert_eq!(headers, [(0, super::text::ty::TITLE), (1, super::text::ty::BODY)]);
    let back = read(&bytes);
    let text = |k: PhType| find(&back.slides[0], |sh| sh.ph_type() == Some(k)).text.as_ref().unwrap().text();
    assert_eq!((text(PhType::Title), text(PhType::Body)), ("Quarterly review".to_string(), "Agenda".to_string()));
}

#[test]
fn numbered_paragraphs_read_back_numbered_in_outline_text_and_text_boxes() {
    let mut p = deck();
    let s = Arc::make_mut(&mut p.slides[0]);
    let numbered =
        |scheme: &str, start_at: u32| ParaProps { bullet: Some(Bullet::AutoNum { scheme: scheme.into(), start_at }), ..Default::default() };
    let mut body = shape(1030, [40.0, 120.0, 640.0, 300.0]);
    body.ph = Some(Placeholder { kind: PhType::Body, idx: 1, ..Default::default() });
    body.text = Some(TextBody {
        paragraphs: vec![
            Paragraph { props: numbered("romanUcPeriod", 1), runs: vec![Run::new("One")], ..Default::default() },
            Paragraph { props: ParaProps { bullet: Some(Bullet::None), ..Default::default() }, runs: vec![Run::new("Plain")], ..Default::default() },
        ],
        ..Default::default()
    });
    s.shapes.push(body);
    let tb = s.shapes.iter_mut().find(|sh| sh.id == ShapeId(1002)).unwrap();
    tb.text.as_mut().unwrap().paragraphs[1].props.bullet = Some(Bullet::AutoNum { scheme: "alphaLcParenR".into(), start_at: 3 });
    let (bytes, lost) = crate::export_report(&p).unwrap();
    assert!(lost.is_empty(), "{lost:?}");
    let back = read(&bytes);
    let bullets = |name: &str| -> Vec<Option<Bullet>> {
        find(&back.slides[0], |sh| sh.name == name).text.as_ref().unwrap().paragraphs.iter().map(|p| p.props.bullet.clone()).collect()
    };
    assert_eq!(bullets("Shape 1030")[0], Some(Bullet::AutoNum { scheme: "romanUcPeriod".into(), start_at: 1 }));
    assert!(!matches!(bullets("Shape 1030")[1], Some(Bullet::AutoNum { .. })));
    assert_eq!(bullets("Shape 1002")[1], Some(Bullet::AutoNum { scheme: "alphaLcParenR".into(), start_at: 3 }));
}

#[test]
fn groups_keep_their_turn_and_hidden_flag_and_gradients_their_colours() {
    let mut p = deck();
    let s = Arc::make_mut(&mut p.slides[0]);
    let group = s.shapes.iter_mut().find(|sh| sh.id == ShapeId(1005)).unwrap();
    group.xfrm.as_mut().unwrap().rot = 30.0;
    group.hidden = true;
    let rect = s.shapes.iter_mut().find(|sh| sh.id == ShapeId(1003)).unwrap();
    let c = |r, g, b| ColorRef::rgb(Rgba::rgb(r, g, b));
    let stop = |pos: f64, color: ColorRef| craft_pptx::style::GradientStop { pos, color };
    rect.fill = Some(Fill::Gradient(craft_pptx::style::Gradient {
        stops: vec![stop(0.0, c(255, 0, 0)), stop(0.4, c(0, 255, 0)), stop(1.0, c(0, 0, 255))],
        shape: Some(craft_pptx::style::GradientShape::Linear { angle: 90.0, scaled: false }),
        flip: None,
        rotate_with_shape: Some(true),
        tile: [0.0; 4],
    }));
    let (bytes, lost) = crate::export_report(&p).unwrap();
    assert!(lost.is_empty(), "{lost:?}");
    let back = read(&bytes);
    let g = find(&back.slides[0], |sh| sh.name == "Shape 1005");
    assert!(g.hidden);
    assert!((g.xfrm.unwrap().rot - 30.0).abs() < 0.01);
    let Some(Fill::Gradient(gr)) = &find(&back.slides[0], |sh| sh.name == "Shape 1003").fill else { panic!("no gradient") };
    let colours: Vec<Rgba> = gr.stops.iter().map(|s| s.color.resolve(&back.masters[0].scheme(), None)).collect();
    assert_eq!(colours, [Rgba::rgb(255, 0, 0), Rgba::rgb(0, 255, 0), Rgba::rgb(0, 0, 255)]);
    assert!(gr.stops.windows(2).all(|w| w[0].pos < w[1].pos));
}

#[test]
fn a_slide_on_a_layout_with_its_own_background_keeps_it() {
    let mut p = deck();
    let m = Arc::make_mut(&mut p.masters[0]);
    let id = p.slides[0].layout;
    let green = Fill::solid(ColorRef::rgb(Rgba::rgb(0, 160, 0)));
    m.layouts.iter_mut().find(|l| l.id == id).unwrap().background = Some(craft_pptx::Background::Fill { fill: green.clone() });
    let back = read(&crate::export(&p).unwrap());
    assert_eq!(back.slides[0].background, Some(craft_pptx::Background::Fill { fill: green }));
    assert_eq!(back.slides[1].background, None);
}

#[test]
fn the_document_footer_settings_read_back() {
    let mut p = deck();
    p.header_footer = craft_pptx::HeaderFooter { footer: true, footer_text: "Workshop".into(), slide_number: true, ..Default::default() };
    let back = read(&crate::export(&p).unwrap());
    assert!(back.header_footer.footer && back.header_footer.slide_number);
    assert_eq!(back.header_footer.footer_text, "Workshop");
}

#[test]
fn transitions_with_a_powerpoint_97_effect_read_back_and_others_are_named() {
    let kinds = [
        ("fade", "smoothly"),
        ("fade", "throughBlack"),
        ("push", "u"),
        ("cover", "rd"),
        ("wipe", "ld"),
        ("split", "vertIn"),
        ("shape", "plus"),
        ("clock", "wedge"),
    ];
    let mut p = deck();
    let template = (*p.slides[1]).clone();
    p.slides.truncate(1);
    for (i, (kind, option)) in kinds.iter().enumerate() {
        let mut s = template.clone();
        s.id = SlideId(300 + i as u32);
        s.hidden = i == 0;
        s.transition = Some(craft_pptx::Transition {
            kind: (*kind).into(),
            option: (*option).into(),
            duration_ms: 750,
            advance_on_click: i % 2 == 0,
            advance_after_ms: (i % 2 == 1).then_some(3000 + i as u32),
            ..Default::default()
        });
        p.slides.push(Arc::new(s));
    }
    let (bytes, lost) = crate::export_report(&p).unwrap();
    assert!(lost.is_empty(), "{lost:?}");
    let back = read(&bytes);
    assert!(back.slides[0].transition.is_none());
    for (s, b) in p.slides.iter().zip(&back.slides).skip(1) {
        let (t, r) = (s.transition.as_ref().unwrap(), b.transition.as_ref().unwrap());
        assert_eq!((&r.kind, &r.option), (&t.kind, &t.option));
        assert_eq!((r.advance_on_click, r.advance_after_ms, r.duration_ms), (t.advance_on_click, t.advance_after_ms, t.duration_ms));
        assert_eq!(b.hidden, s.hidden);
    }

    let s = Arc::make_mut(&mut p.slides[1]);
    s.transition.as_mut().unwrap().kind = "vortex".into();
    let (bytes, lost) = crate::export_report(&p).unwrap();
    assert!(lost.iter().any(|l| l.contains("transitions")), "{lost:?}");
    assert!(read(&bytes).slides[1].transition.is_none(), "an effect it couldn't write is no transition");
}

#[test]
fn a_transition_option_or_length_the_file_cannot_hold_is_named() {
    assert!(crate::writable_transition("blinds", "vert") && !crate::writable_transition("blinds", "diagonal"));
    let mut p = deck();
    let s = Arc::make_mut(&mut p.slides[0]);
    s.transition = Some(craft_pptx::Transition { kind: "fade".into(), duration_ms: 1000, advance_on_click: true, ..Default::default() });
    let (bytes, lost) = crate::export_report(&p).unwrap();
    assert!(lost.iter().any(|l| l.contains("transition lengths")), "{lost:?}");
    assert!(read(&bytes).slides[0].transition.as_ref().is_some_and(|t| t.kind == "fade"));
}

fn table() -> craft_pptx::Table {
    let mut t = craft_pptx::Table::new(3, 3, 360.0, 40.0);
    t.style = "none".into();
    let blue = Line::solid(ColorRef::rgb(Rgba::rgb(0, 0, 200)), 2.0);
    for (r, row) in t.rows.iter_mut().enumerate() {
        for (c, cell) in row.cells.iter_mut().enumerate() {
            cell.text = TextBody::from_text(&format!("r{r}c{c}"));
            cell.borders = [Some(blue.clone()), Some(blue.clone()), Some(blue.clone()), Some(blue.clone())];
        }
    }
    t.rows[0].cells[0].fill = Some(Fill::solid(ColorRef::rgb(Rgba::rgb(250, 200, 0))));
    // The top row's last two cells merge, and the middle column's last two rows.
    assert!(t.merge(0, 1, 0, 2));
    assert!(t.merge(1, 1, 2, 1));
    t.rows[2].height = 70.0;
    t
}

#[test]
fn a_table_reads_back_as_a_table_with_its_cells_merges_and_borders() {
    let mut p = deck();
    let s = Arc::make_mut(&mut p.slides[1]);
    let mut sh = shape(1030, [100.0, 100.0, 360.0, 150.0]);
    sh.kind = ShapeKind::Table(table());
    s.shapes.push(sh);
    let (bytes, lost) = crate::export_report(&p).unwrap();
    assert!(lost.is_empty(), "{lost:?}");
    let back = read(&bytes);
    let sh = find(&back.slides[1], |sh| matches!(sh.kind, ShapeKind::Table(_)));
    let ShapeKind::Table(t) = &sh.kind else { panic!("not a table") };
    let want = table();
    assert_eq!((t.n_rows(), t.n_cols()), (want.n_rows(), want.n_cols()));
    for (r, (row, wrow)) in t.rows.iter().zip(&want.rows).enumerate() {
        assert!((row.height - wrow.height).abs() < 0.5, "row {r}: {} for {}", row.height, wrow.height);
        for (c, (cell, wcell)) in row.cells.iter().zip(&wrow.cells).enumerate() {
            assert_eq!(
                (cell.grid_span, cell.row_span, cell.h_merge, cell.v_merge),
                (wcell.grid_span, wcell.row_span, wcell.h_merge, wcell.v_merge),
                "({r},{c})"
            );
            if !cell.is_covered() {
                assert_eq!(cell.text.text(), wcell.text.text());
                assert!(
                    cell.borders.iter().all(|b| b.as_ref().and_then(|l| l.width).is_some_and(|w| (w - 2.0).abs() < 0.01)),
                    "({r},{c}) {:?}",
                    cell.borders
                );
            }
        }
    }
    assert_eq!(t.rows[0].cells[0].fill, Some(Fill::solid(ColorRef::rgb(Rgba::rgb(250, 200, 0)))));
    assert!(t.rows[1].cells[0].fill.is_none());
    let x = sh.xfrm.unwrap();
    assert!((x.x - 100.0).abs() < 0.2 && (x.w - 360.0).abs() < 0.5, "{x:?}");
}

#[test]
fn a_table_keeps_rows_a_merge_hides_and_names_columns_it_cannot() {
    let mut t = craft_pptx::Table::new(2, 2, 200.0, 40.0);
    t.style = "none".into();
    assert!(t.merge(0, 0, 1, 1), "the whole table merges");
    // A short hand-built row must not stop the export.
    let mut short = craft_pptx::Table::new(2, 2, 200.0, 40.0);
    short.style = "none".into();
    short.rows[1].cells.truncate(1);
    let mut p = deck();
    let s = Arc::make_mut(&mut p.slides[1]);
    for (i, t) in [t, short].into_iter().enumerate() {
        let mut sh = shape(1040 + i as u32, [100.0, 100.0 + 150.0 * i as f64, 200.0, 80.0]);
        sh.kind = ShapeKind::Table(t);
        s.shapes.push(sh);
    }
    let (bytes, lost) = crate::export_report(&p).unwrap();
    assert!(lost.iter().any(|l| l.contains("table columns")), "{lost:?}");
    let back = read(&bytes);
    let tables: Vec<_> = back.slides[1].shapes.iter().filter_map(|sh| if let ShapeKind::Table(t) = &sh.kind { Some(t) } else { None }).collect();
    assert_eq!(tables.len(), 2);
    assert!(tables[0].n_rows() == 2 && tables[0].rows[1].cells[0].v_merge, "{:?}", tables[0].rows);
    assert_eq!(tables[1].n_rows(), 2);
}

#[test]
fn cell_rectangles_on_top_of_each_other_stay_a_group() {
    let cell = |name: &str| Shape {
        name: name.into(),
        xfrm: Some(Xfrm::new(0.0, 0.0, 50.0, 20.0)),
        text: Some(TextBody::from_text(name)),
        ..Default::default()
    };
    assert!(crate::table::from_shapes(&[cell("a"), cell("b")], None).is_none());
    let mut side = cell("b");
    side.xfrm = Some(Xfrm::new(50.0, 0.0, 50.0, 20.0));
    assert!(crate::table::from_shapes(&[cell("a"), side], None).is_some_and(|t| t.n_cols() == 2));
    // A merge with the empty cells it covers still kept under it, as PowerPoint saves them.
    let mut tall = cell("tall");
    tall.xfrm = Some(Xfrm::new(0.0, 0.0, 50.0, 40.0));
    let mut under = cell("");
    under.xfrm = Some(Xfrm::new(0.0, 20.0, 50.0, 20.0));
    under.text = None;
    let mut right = [cell("b"), cell("c")];
    right[0].xfrm = Some(Xfrm::new(50.0, 0.0, 50.0, 20.0));
    right[1].xfrm = Some(Xfrm::new(50.0, 20.0, 50.0, 20.0));
    let t = crate::table::from_shapes(&[under, right[0].clone(), tall, right[1].clone()], None).expect("a table");
    assert!(t.n_rows() == 2 && t.rows[1].cells[0].v_merge, "{:?}", t.rows);
}

#[test]
fn document_properties_read_back() {
    let mut p = deck();
    p.props = craft_pptx::Properties {
        title: "Quarterly Review".into(),
        subject: "Sales".into(),
        author: "Zoë Writer".into(),
        keywords: "a, b".into(),
        comments: "Draft".into(),
        category: "Report".into(),
        company: "Example Ltd".into(),
        created: "2024-05-06T07:08:09Z".into(),
        modified: "2024-06-07T08:09:10Z".into(),
        last_modified_by: "Editor".into(),
        revision: 3,
    };
    assert_eq!(read(&crate::export(&p).unwrap()).props, p.props);
    // Text outside code page 1252 still reads back.
    p.props.title = "Отчёт 报告".into();
    assert_eq!(read(&crate::export(&p).unwrap()).props.title, p.props.title);
}

#[test]
fn the_document_lists_its_links_in_order_with_its_slide_counts() {
    let mut p = deck();
    let second = p.slides[1].id;
    Arc::make_mut(&mut p.slides[1]).hidden = true;
    let s = Arc::make_mut(&mut p.slides[0]);
    for (i, action) in
        [Action::Url { url: "https://example.com/".into() }, Action::Slide { slide: second }, Action::NextSlide].into_iter().enumerate()
    {
        let mut sh = shape(1030 + i as u32, [20.0 * i as f64, 20.0, 10.0, 10.0]);
        sh.click = Some(link(action));
        s.shapes.push(sh);
    }
    let bytes = crate::export(&p).unwrap();
    let file = craft_cfb::CompoundFile::open(&bytes).unwrap();
    let (links, slides, hidden, guid_first) =
        crate::props::doc_summary_for_tests(&file.read_path_capped(crate::props::DOC_SUMMARY_STREAM, 1 << 20).unwrap());
    // One entry per hyperlink the document holds, URL first as written; jumps have none.
    assert_eq!(links.len(), 2);
    assert_eq!(links[0].0, "https://example.com/");
    assert!(links[1].0.is_empty() && links[1].1.contains(",2,"), "{links:?}");
    assert_eq!(slides, Some(p.slides.len() as u32));
    assert_eq!(hidden, Some(1));
    // LibreOffice drops the list's last link unless a document identifier comes before it.
    assert!(guid_first);
}
