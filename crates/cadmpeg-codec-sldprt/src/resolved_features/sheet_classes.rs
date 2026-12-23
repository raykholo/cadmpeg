// SPDX-License-Identifier: Apache-2.0
//! The native classes of the sheet-metal objects (`docs/formats/sldprt.md`
//! §2, sheet metal).

/// A sheet-metal template, which holds the part's sheet-metal defaults.
pub(crate) const TEMPLATE_CLASS: &str = "moTemplateSheetMetal_c";
/// The sheet-metal feature of a body, or the defaults of a part with no
/// template.
pub(crate) const BODY_CLASS: &str = "moSheetMetal_c";
/// A sheet-metal gauge table.
pub(crate) const GAUGE_TABLE_CLASS: &str = "moSMEnvTableFeat_c";
/// An edge flange.
pub(crate) const EDGE_FLANGE_CLASS: &str = "moEdgeFlange_c";
/// A bend: the child of an edge flange, a hem, a sketched bend or a body copy,
/// or a bend of a conversion.
pub(crate) const BEND_CLASS: &str = "moOneBend_c";
/// A bend that a base flange or a mitered flange makes at a corner of its
/// profile.
pub(crate) const SKETCH_BEND_CLASS: &str = "moSketchBend_c";
/// A bend that a flat pattern flattens.
pub(crate) const FLATTEN_CLASS: &str = "moUiBend_c";
/// The classes of a flat pattern: a body's and the template's.
pub(crate) const FLAT_PATTERN_CLASSES: [&str; 2] = ["moFlatPattern_c", "moTemplateFlatPattern_c"];
/// The folder of the transformed sketches of a flat pattern, an unfold, a fold
/// or a sketched bend.
pub(crate) const SKETCH_FOLDER_CLASS: &str = "moFoldUpDownSketchFolder_c";
