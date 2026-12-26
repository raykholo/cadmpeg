# cadmpeg-codec-iges

`cadmpeg-codec-iges` reads and writes IGES files (4.0, 5.0, 5.1, 5.2, and 5.3) through [`cadmpeg-ir`][ir].

Decodes Fixed ASCII, Compressed ASCII, and Binary representations into `CadIr`, validates the decoded model, accounts for every non-null Directory Entry in a transfer ledger, and writes verified Fixed ASCII output across versions 4.0 through 5.3.

<!-- generated: capability iges -->

Support: L9 ([ladder](https://github.com/cadmpeg/cadmpeg/blob/main/docs/format-support.md#iges)).

<!-- /generated: capability iges -->

## Install

```sh
cargo add cadmpeg-codec-iges cadmpeg-ir
```

## Decode

```rust,no_run
use std::fs::File;

use cadmpeg_codec_iges::IgesCodec;
use cadmpeg_ir::{Codec, DecodeOptions};

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let mut input = File::open("part.igs")?;
    let result = IgesCodec.decode(&mut input, &DecodeOptions::default())?;

    for loss in &result.report().losses {
        eprintln!("{:?}: {}", loss.severity, loss.message);
    }
    println!("{} bodies", result.ir().geometry.bodies.len());
    Ok(())
}
```

Inspect `result.report().losses` before consuming geometry. Set `DecodeOptions::demand` to `DecodeDemand::at(DecodeDepth::Container)` for card framing, Global metadata, and native retention without semantic geometry projection. `IgesCodec::inspect` returns section counts, Directory census, and reference findings.

## Format and transfer

A Fixed ASCII IGES file is an 80-column card stream with Start, Global, Directory Entry, Parameter Data, and Terminate sections. Compressed ASCII and Binary inputs are validated and normalized into the same entity pipeline. Earlier or unknown ASCII versions decode under the nearest recovery profile with `iges/source.dialect-unverified`.

Lengths convert from the Global unit system to millimetres. Directions, ratios, angles, knots, weights, and UV parameters keep their native scale. Global fields transfer as document attributes (`sender_product`, `native_file_name`, `native_system_id`, `preprocessor_version`, `model_scale`, `units_flag`, `native_units`, `author`, `organization`, `iges_version_flag`, and `drafting_standard`).

`native.iges` retains physical cards and typed or generic entity records. `SourceFidelity` keeps the complete source image with its SHA-256 digest, and `transfer_ledger` accounts for every non-null Directory Entry against the decoded model.

## Encode

```rust,no_run
use std::fs::File;

use cadmpeg_codec_iges::IgesCodec;
use cadmpeg_ir::codec::write::{target::TargetRequest, EncodeInput, Encoder};
use cadmpeg_ir::CadIr;

fn write_iges(ir: &CadIr, path: &str) -> Result<(), Box<dyn std::error::Error>> {
    let mut output = File::create(path)?;
    IgesCodec
        .plan(
            EncodeInput::new(ir, None).with_target(TargetRequest::Explicit("iges:5.3-fixed-ascii")),
        )?
        .write_to(&mut output)?;
    Ok(())
}
```

`IgesCodec` supports two write paths:

1. **Replay.** An unchanged decoded document with an intact source baseline replays byte for byte, including Compressed ASCII and Binary sources.
2. **Semantic synthesis.** Source-less or edited documents emit Fixed ASCII for target versions 4.0, 5.0, 5.1, 5.2, or 5.3 (default 5.3).

Supported output includes standalone points, finite lines, analytic conic arcs, NURBS curves, planes, NURBS surfaces, single-face trimmed sheets (Types 141/144), exact Revolution (Type 120) and Extrusion (Type 122) constructions where bounded, and manifold B-rep solids and multi-face sheet bodies (Types 186/502/504/508/510/514). Other solved procedural carriers regenerate as neutral geometry with `procedural_reduced`.

Topology ownership, edge domains, radial incidence, and card widths are validated before writing. Model arenas IGES has no representation for (features, parameters, sketches, attributes, appearances, product structure, meshes, SubD) are omitted and reported as `export:arena.omitted`. Edited documents whose native direction, display, or occurrence records cannot regenerate report `passthrough_record_omitted`.

### Annotation output

Semantic synthesis writes Type 212 Form 0 notes from planar presentations with a start point and text height. It keeps text, box width, height, rotation, slant, mirror, vertical orientation, and supported font codes. A named neutral font takes precedence over a retained font code. Printable ASCII uses the ASCII font table. Printable ISO 8859-1 uses font `3001` and its two-byte ASCII character encoding in 5.1 through 5.3. Text outside these encodings, including non-ASCII text for 4.0 or 5.0, charges `iges/writer.annotation-text-not-represented`; the writer emits no replacement text. A missing width uses the specified zero field default and charges `iges/writer.annotation-field-not-represented`.

Type 214 leaders keep their ordered tip and tail points, arrowhead form, and arrowhead height and width. Each leader needs at least one segment. Later targets enforce the form-specific size rules. Form 12 is unavailable in 4.0. Dimension witness paths use Type 106 Form 40: one foot, then segment endpoint pairs. Neutral anchors replace retained feet. Witness curves that disagree with retained paths refuse the dimension and charge a loss.

Types 202, 206, 216, 218, and 222 state angular, diameter, linear, ordinate, and radius dimensions. A dimension needs one semantic value, one note, one line display, and the components required by its IGES type. Components share a plane. The parent carries the transformation; component transformations are zero. Parents use entity-use flag `01`; components also use physically dependent status. The writer uses the semantic nominal in millimetres or degrees and the display's decimal places. It retains the text around the note's single numeric field. Edited values take precedence over retained values. Scaling overflow refuses the dimension and charges `iges/writer.dimension-omitted`.

In 5.1 through 5.3, Type 406 Form 28 states the primary unit and decimal places, Form 29 states signed deviations, and Form 31 states a basic dimension. The basic box uses the note's stated box width, height, origin, and rotation, and charges the missing CADIR basic-box corner member. Type 406 Form 15 states the dimension name. Targets 4.0 and 5.0 retain the number and display but charge the omitted tolerance and decimal property. Unsupported kinds and missing or contradictory components charge `iges/writer.dimension-omitted`. Unsupported fields charge `iges/writer.annotation-field-not-represented`.

| Record | Synthesis disposition |
| --- | --- |
| Planar notes and leaders | Written within the profile above |
| Dimension values, displays, and witness paths | Written within the profile above |
| Standalone line displays | Curves remain geometry; annotation form is reported as omitted |
| Labels, flag notes, balloons, and symbols | Note and leader presentations can be written; callout structure is omitted with a loss |
| Sheets and views | Omitted through the drawings arena report; sheet presentations charge an annotation loss |
| Datums and geometric tolerances | Drawn notes and geometry can be written; semantic meaning charges `iges/writer.pmi-meaning-not-represented` |
| Measured-target relations, fits, display assets, and other native options | Omitted with a field loss |

CADIR has no foot member for a standalone witness-line presentation; its curves retain the drawn segments. This profile therefore writes witness feet only from dimension displays. It keeps assemblies outside annotation synthesis. Native annotation fields outside the regenerated geometry keep a dropped native disposition. Drawn segments that no written parent references use independent geometry status. The reader and IR wire version are unchanged.

## Verification and stress corpus

Round-trip and FreeCAD interop checks live in the repository scripts:

- [`scripts/verify-iges-bounded.py`][verify-bounded] (`--roundtrip`): converts decoded inputs to IGES 5.3 and re-validates.
- [`scripts/verify-iges-freecad.py`][verify-freecad], [`scripts/prepare-iges-freecad-golden.py`][prepare-golden], and [`scripts/iges-freecad-expectations.json`][expectations]: independent FreeCAD import checks.

Generate the deterministic stress corpus (six files, 3 to 8 MB each; pass `--fast` for a ~0.5 MB smoke set):

```sh
cargo run -p cadmpeg-codec-iges --example iges_stress -- OUTPUT_DIRECTORY
```

## Documentation

- [API documentation][docs]
- [Format support profile][support]
- [Format specification][spec]
- [Open items][open-items]
- [Clean-room and legal policy][legal]
- [Repository][repo]

Requires Rust 1.89 or later. Licensed under Apache-2.0.

IGES and other product names are trademarks of their respective owners. cadmpeg uses them solely to identify target file formats and is unaffiliated with any CAD vendor. See the [clean-room and legal policy][legal].

[docs]: https://docs.rs/cadmpeg-codec-iges
[expectations]: https://github.com/cadmpeg/cadmpeg/blob/main/scripts/iges-freecad-expectations.json
[ir]: https://docs.rs/cadmpeg-ir
[legal]: https://github.com/cadmpeg/cadmpeg/blob/main/LEGAL.md
[open-items]: https://github.com/cadmpeg/cadmpeg/blob/main/docs/formats/iges-open-items.md
[prepare-golden]: https://github.com/cadmpeg/cadmpeg/blob/main/scripts/prepare-iges-freecad-golden.py
[repo]: https://github.com/cadmpeg/cadmpeg
[spec]: https://github.com/cadmpeg/cadmpeg/blob/main/docs/formats/iges.md
[support]: https://github.com/cadmpeg/cadmpeg/blob/main/docs/format-support.md#iges
[verify-bounded]: https://github.com/cadmpeg/cadmpeg/blob/main/scripts/verify-iges-bounded.py
[verify-freecad]: https://github.com/cadmpeg/cadmpeg/blob/main/scripts/verify-iges-freecad.py
