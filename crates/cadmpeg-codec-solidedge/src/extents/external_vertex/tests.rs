// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]

use std::io::Cursor;

use cadmpeg_ir::codec::{Codec, DecodeOptions, DecodeResult};
use cadmpeg_ir::design::construction::InputReference;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::names::NativeNameValue;
use cadmpeg_ir::design::ops::shared::{Limit, Span};
use cadmpeg_ir::design::ops::swept::Extrude;
use cadmpeg_ir::design::options::NativeOption;
use cadmpeg_ir::design::selection::{OccurrencePath, PickContext, Picked, Picks, StepRef};
use cadmpeg_ir::products::Storage;

use crate::test_support::external_vertex::{ExternalNames, REVERSE_SITE_FORM};
use crate::test_support::{extent_document, Member2d, ProfileFrame, Slot, Slots};
use crate::SolidEdgeCodec;

const XY: ProfileFrame = ProfileFrame {
    origin: [0.0, 0.0, 0.0],
    normal: [0.0, 0.0, 1.0],
    x_axis: [1.0, 0.0, 0.0],
};

/// Agreement of a millimetre value with the hand-computed one.
const EPS_VALUE: f64 = 1e-9;

const NAMES: ExternalNames = ExternalNames {
    assembly: "C:\\work\\top.asm\0older.asm\0",
    document: "C:\\work\\side plate.par",
    occurrences: ["side plate.par:2", "base.par:1"],
    present: [1, 1],
    rest: &[],
    site_form: REVERSE_SITE_FORM,
};

fn decode(names: ExternalNames) -> DecodeResult {
    let bytes = extent_document(
        "JMProtrusionFunction",
        &XY,
        &[Member2d::Circle([0.0, 0.0, 0.01])],
        Slots {
            kind: Slot::Double(72.0),
            side: Slot::Double(2.0),
            third: Slot::NamedKeyPoint([0.003, 0.004, 0.02], names),
            angle: Slot::Empty,
        },
    );
    SolidEdgeCodec
        .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
        .unwrap()
}

fn extrude(result: &DecodeResult) -> &Extrude {
    let FeatureOperation::Extrude(extrude) = &result.ir().design.features[0].definition.operation
    else {
        panic!("expected an extrude")
    };
    extrude
}

/// The vertex pick of the point limit, whose height is checked.
fn pick(result: &DecodeResult) -> &Picked {
    let Some(Span::Between { end, .. }) = &extrude(result).span else {
        panic!("expected a one-sided span")
    };
    let Limit::ToPoint(point) = end.as_ref() else {
        panic!("expected a point limit")
    };
    assert!((point.resolved.as_ref().unwrap().get().z - 20.0).abs() < EPS_VALUE);
    let Some(InputReference::Picks(selection)) = &point.inputs[0].reference else {
        panic!("expected picks")
    };
    let Picks::Named(picks) = &selection.picks else {
        panic!("expected a named pick")
    };
    &picks.as_slice()[0]
}

fn step(path: Option<&OccurrencePath>) -> &str {
    let [step] = path.unwrap().0.as_slice() else {
        panic!("expected one step")
    };
    let StepRef::Native(name) = &step.occurrence else {
        panic!("expected a native step")
    };
    let NativeNameValue::Text(text) = &name.value else {
        panic!("expected a text name")
    };
    text.as_str()
}

/// The message of the one key-point pick loss.
fn assumption(result: &DecodeResult) -> &str {
    let mut losses = result
        .report()
        .losses
        .iter()
        .filter(|loss| loss.code.local_code() == "feature.key-point-pick-assumed");
    let loss = losses.next().unwrap();
    assert!(losses.next().is_none());
    loss.message.as_str()
}

fn errors(result: &DecodeResult) -> Vec<String> {
    let mut ir = result.ir().clone();
    ir.source = None;
    cadmpeg_ir::validate::validate_neutral(&ir)
        .unwrap()
        .findings
        .into_iter()
        .filter(|finding| finding.severity >= cadmpeg_ir::report::Severity::Error)
        .map(|finding| finding.message)
        .collect()
}

#[test]
fn an_external_vertex_names_its_assembly_and_both_occurrences() {
    let result = decode(NAMES);
    let Some(PickContext::InContext {
        assembly,
        own,
        target,
    }) = &pick(&result).context
    else {
        panic!("expected a pick in the context of an assembly")
    };
    assert_eq!(step(target.as_ref()), "side plate.par:2");
    assert_eq!(step(own.as_ref()), "base.par:1");
    let definition = result
        .ir()
        .model
        .product_definitions
        .iter()
        .find(|row| row.id == assembly.definition)
        .unwrap();
    let Storage::External(document) = &definition.storage else {
        panic!("expected an external document")
    };
    assert_eq!(
        document.path.as_ref().unwrap().as_str(),
        "C:\\work\\top.asm"
    );
    let options = &extrude(&result).native_options;
    assert!(options.iter().any(|(key, value)| {
        key.as_str().ends_with("key_point_document")
            && matches!(value, NativeOption::Text(Dimension::Literal(path))
                if path.as_str() == "C:\\work\\side plate.par")
    }));
    let message = assumption(&result);
    assert!(message.contains("the other document is not read"));
    assert!(!message.contains("side plate"));
    assert_eq!(errors(&result), Vec::<String>::new());
}

#[test]
fn a_reference_whose_names_do_not_read_keeps_the_point_without_a_context() {
    let broken = [
        ExternalNames {
            site_form: 14,
            ..NAMES
        },
        ExternalNames {
            assembly: "C:\\work\\top.asm",
            ..NAMES
        },
        ExternalNames {
            assembly: "\0",
            ..NAMES
        },
        ExternalNames {
            document: "",
            ..NAMES
        },
        ExternalNames {
            document: "side\0plate.par",
            ..NAMES
        },
        ExternalNames {
            present: [2, 1],
            ..NAMES
        },
        ExternalNames {
            present: [1, 0],
            ..NAMES
        },
        ExternalNames {
            rest: &[0; 4],
            ..NAMES
        },
    ];
    for names in broken {
        let result = decode(names);
        assert_eq!(pick(&result).context, None);
        assert!(result
            .ir()
            .model
            .product_definitions
            .iter()
            .all(|row| !matches!(row.storage, Storage::External(_))));
        assert!(assumption(&result).contains("do not read"));
        assert_eq!(errors(&result), Vec::<String>::new());
    }
}
