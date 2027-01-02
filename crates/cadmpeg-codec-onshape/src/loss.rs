// SPDX-License-Identifier: Apache-2.0
//! Onshape transfer loss vocabulary.
use cadmpeg_ir::report::loss::{LossKind, LossNote, LossTaxonomy};

cadmpeg_ir::loss_codes! {
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
pub(super) enum OnshapeLossCode {
    SheetMetalNative,
    SheetMetalControlsAssumed,
    HemPlacementAssumed,
    SheetMetalFlangePlacementAssumed,
    SheetMetalFlangeBoundsAssumed,
    ExtrudeBodyFaceUnsupported,
    ExtrudeFaceOrientationAssumed,
    ExtrudeFaceExtensionAssumed,
    ExtrudeSecondDirectionAssumed,
    ExtrudeFirstIntersectionAssumed,
    ExtrudeStartEdgeAssumed,
    SymmetricDepthAssumed,
    HistoryNotSupported,
    SketchFaceProducerUnresolved,
    HoleVersionUnsupported,
    ModifyFilletNative,
    MoveFaceNative,
    PatternNotSupported,
    PatternCenteredUnresolved,
    PatternDefaultMissing,
    PatternPathDirectionAssumed,
    SplitDeleteFaceNotSupported,
    SplitConsumedToolRetained,
    DraftFormUnsupported,
    RibFormUnsupported,
    EncloseCellsUnresolved,
    DeleteBodiesFormUnsupported,
    TransformFormUnsupported,
    MirrorFormUnsupported,
    MirrorPlaneUnresolved,
    ThickenFormUnsupported,
    PlaneNotSupported,
    PlaneAxisAssumed,
    PlaneFrameAssumed,
    PlaneFrameUnresolved,
    SketchPlaneAssumed,
    SketchSolutionUnread,
    SketchEllipseSenseAssumed,
    SketchTextAssumed,
    SketchTextBaselineUnlinked,
    RegionCrossingOrderAssumed,
    RegionArcSenseAssumed,
    RegionBoundaryInferred,
    RegionFaceEdgeAssumed,
    RegionArrangementAssumed,
    RegionConstructionAssumed,
    RegionMissingEntityAssumed,
    RegionSharedEdgeAssumed,
    RegionResultAssumed,
    RegionRingSideAssumed,
    RegionTiedLoopsAssumed,
    RegionAlternateUnread,
    RegionQueryEmpty,
    RegionIdsAbsentAssumed,
    VariableEvaluated,
    VariableAmbiguous,
    VariableTableMissing,
    VariableTableMismatch,
    SuppressionConfigurationAssumed,
    ParameterConfigurationAssumed,
    ScopeBodyAssumed,
    MadeBodyAssumed,
    UnionBodiesAssumed,
    PartNotMatched,
    ConstraintNotSupported,
    ThinNotSupported,
    SweepNotSupported,
    SweepScaleAssumed,
    SweepPathDirectionAssumed,
    DraftSideAssumed,
    LimitOffsetSideAssumed,
    ShellNotSupported,
    LoftNotSupported,
    HistoricalPartName,
    DerivedLinkSevered,
    FillBoundaryUnresolved,
    BoundaryNetworkUnsupported,
    RuledFrameUnsupported,
    DesignOperationNative,
    DesignOperationUnresolved,
    DesignParameterUnprojected,
    ChamferSideAssumed,
    HoleDefaultAssumed,
    ProducerAssumed,
    SweptEdgeAssumed,
    SweptFaceAssumed,
    FilletEndRadiusAssumed,
    FilletInterpolationAssumed,
    FilletCrossSectionAssumed,
    SplitSideAssumed,
    SplitToolStateAssumed,
    HelixFaceFrameAssumed,
    HelixStartFrameAssumed,
    HelixEndPointAssumed,
    ParameterExpressionText,
    EmptyMember,
    SketchGeometryNotSupported,
    SnapshotUnreadable,
    SnapshotInputStateAssumed,
    ScopeMalformed,
    RecordMalformed,
    EvaluationUnresolved,
    EvaluationVertexUnowned,
    EvaluationBoundaryPartial,
    EvaluationBoundaryVertexAssumed,
    EvaluationFaceSenseAssumed,
    EvaluationCoedgeSenseAssumed,
    EvaluationReferenceDirectionAssumed,
    EvaluationCylinderAxisAssumed,
    EvaluationConeAxisAssumed,
    EvaluationTorusAxisAssumed,
    EvaluationArcRangeUnstated,
    MemberUnreadable,
    EdgeGeometryUnsampled,
    CylinderAxisMissing,
    CylinderAxisAssumed,
    StepUnreadable,
    StepTextUnavailable,
    RollbackUnread,
    ExternalMemberMissing,
    ExternalReferenceMismatch,
    AssemblyReferenceUnresolved,
    AssemblyPartNameAssumed,
    AssemblyRecordUnsupported,
    AssemblyRecordRepeated,
    AssemblyInstancesMissing,
    MateUnsupported,
    MateLimitsUnresolved,
    AssemblyFeatureUnsupported,
    MateFrameAssumed,
    MateLimitsAssumed,
    MateFrameUnresolved,
    MateWorkLimited,
    MateDiagnosticsAggregated,
}
}
impl OnshapeLossCode {
    const fn code(self) -> &'static str {
        match self {
            Self::ExtrudeFaceExtensionAssumed => "extrude.face-extension-assumed",
            Self::ExtrudeSecondDirectionAssumed => "extrude.second-direction-assumed",
            Self::ExtrudeFirstIntersectionAssumed => "extrude.first-intersection-assumed",
            Self::SymmetricDepthAssumed => "history.symmetric-depth-assumed",
            Self::ExtrudeFaceOrientationAssumed => "extrude.face-orientation-assumed",
            Self::ExtrudeBodyFaceUnsupported => "extrude.body-face-unsupported",
            Self::ExtrudeStartEdgeAssumed => "extrude.start-edge-assumed",
            Self::SheetMetalNative => "sheet-metal.form-native",
            Self::SheetMetalControlsAssumed => "sheet-metal.controls-assumed",
            Self::HemPlacementAssumed => "sheet-metal.hem-placement-assumed",
            Self::SheetMetalFlangePlacementAssumed => "sheet-metal.flange-placement-assumed",
            Self::SheetMetalFlangeBoundsAssumed => "sheet-metal.flange-bounds-assumed",
            Self::DraftFormUnsupported => "draft.form-unsupported",
            Self::RibFormUnsupported => "rib.form-unsupported",
            Self::EncloseCellsUnresolved => "enclose.cells-unresolved",
            Self::DeleteBodiesFormUnsupported => "delete-bodies.form-unsupported",
            Self::TransformFormUnsupported => "transform.form-unsupported",
            Self::MirrorFormUnsupported => "mirror.form-unsupported",
            Self::MirrorPlaneUnresolved => "mirror.plane-unresolved",
            Self::ThickenFormUnsupported => "thicken.form-unsupported",
            Self::SketchTextBaselineUnlinked => "sketch.text-baseline-unlinked",
            Self::SketchTextAssumed => "sketch.text-assumed",
            Self::SketchPlaneAssumed => "sketch.plane-assumed",
            Self::SketchSolutionUnread => "sketch.solution-unread",
            Self::SketchEllipseSenseAssumed => "sketch.ellipse-sense-assumed",
            Self::RegionCrossingOrderAssumed => "sketch.region-crossing-order-assumed",
            Self::RegionArcSenseAssumed => "sketch.region-arc-sense-assumed",
            Self::RegionArrangementAssumed => "sketch.region-arrangement-assumed",
            Self::RegionConstructionAssumed => "sketch.region-construction-assumed",
            Self::RegionMissingEntityAssumed => "sketch.region-missing-entity-assumed",
            Self::RegionSharedEdgeAssumed => "sketch.region-shared-edge-assumed",
            Self::RegionResultAssumed => "sketch.region-result-assumed",
            Self::RegionRingSideAssumed => "sketch.region-ring-side-assumed",
            Self::RegionBoundaryInferred => "sketch.region-boundary-inferred",
            Self::RegionFaceEdgeAssumed => "sketch.region-face-edge-assumed",
            Self::RegionTiedLoopsAssumed => "sketch.region-tied-loops-assumed",
            Self::RegionAlternateUnread => "sketch.region-alternate-unread",
            Self::RegionQueryEmpty => "sketch.region-query-empty",
            Self::RegionIdsAbsentAssumed => "sketch.region-ids-absent-assumed",
            Self::PlaneNotSupported => "plane.not-supported",
            Self::PlaneAxisAssumed => "plane.in-plane-axis-assumed",
            Self::PlaneFrameAssumed => "plane.frame-assumed",
            Self::PlaneFrameUnresolved => "plane.frame-unresolved",
            Self::MoveFaceNative => "move-face.native",
            Self::ModifyFilletNative => "modify-fillet.native",
            Self::PatternDefaultMissing => "pattern.default-missing",
            Self::PatternPathDirectionAssumed => "pattern.path-direction-assumed",
            Self::PatternCenteredUnresolved => "pattern.centered-unresolved",
            Self::PatternNotSupported => "pattern.not-supported",
            Self::SplitConsumedToolRetained => "split.consumed-tool-retained",
            Self::SplitDeleteFaceNotSupported => "split-delete-face.not-supported",
            Self::SketchFaceProducerUnresolved => "history.sketch-face-producer-unresolved",
            Self::HistoryNotSupported => "history.not-supported",
            Self::HoleVersionUnsupported => "hole.version-unsupported",
            Self::VariableEvaluated => "history.variable-evaluated",
            Self::VariableAmbiguous => "history.variable-ambiguous",
            Self::VariableTableMissing => "history.variable-table-missing",
            Self::VariableTableMismatch => "history.variable-table-mismatch",
            Self::SuppressionConfigurationAssumed => "history.suppression-configuration-assumed",
            Self::ParameterConfigurationAssumed => "history.parameter-configuration-assumed",
            Self::ScopeBodyAssumed => "history.scope-body-assumed",
            Self::MadeBodyAssumed => "history.made-body-assumed",
            Self::UnionBodiesAssumed => "history.union-bodies-assumed",
            Self::PartNotMatched => "history.part-not-matched",
            Self::ConstraintNotSupported => "sketch.constraint-not-supported",
            Self::SweepNotSupported => "sweep.not-supported",
            Self::SweepScaleAssumed => "sweep.scale-interpolation-assumed",
            Self::SweepPathDirectionAssumed => "sweep.path-direction-assumed",
            Self::DraftSideAssumed => "history.draft-side-assumed",
            Self::LimitOffsetSideAssumed => "history.limit-offset-side-assumed",
            Self::ShellNotSupported => "shell.not-supported",
            Self::LoftNotSupported => "loft.not-supported",
            Self::ThinNotSupported => "extrude.thin-not-supported",
            Self::DerivedLinkSevered => "history.derived-link-severed",
            Self::HistoricalPartName => "history.intermediate-part-name-untransferred",
            Self::FillBoundaryUnresolved => "surface.fill-boundary-unresolved",
            Self::BoundaryNetworkUnsupported => "surface.boundary-network-unsupported",
            Self::RuledFrameUnsupported => "surface.ruled-frame-unsupported",
            Self::DesignOperationNative => "history.design-operation-native",
            Self::DesignOperationUnresolved => "history.design-operation-unresolved",
            Self::DesignParameterUnprojected => "history.parameter-not-projected",
            Self::ChamferSideAssumed => "history.chamfer-side-assumed",
            Self::HoleDefaultAssumed => "history.hole-default-assumed",
            Self::ProducerAssumed => "history.producer-assumed",
            Self::SweptEdgeAssumed => "history.swept-edge-assumed",
            Self::SweptFaceAssumed => "history.swept-face-assumed",
            Self::FilletInterpolationAssumed => "history.fillet-interpolation-assumed",
            Self::FilletEndRadiusAssumed => "history.fillet-end-radius-assumed",
            Self::FilletCrossSectionAssumed => "history.fillet-cross-section-assumed",
            Self::SplitSideAssumed => "history.split-side-assumed",
            Self::SplitToolStateAssumed => "history.split-tool-state-assumed",
            Self::HelixFaceFrameAssumed => "history.helix-face-frame-assumed",
            Self::HelixStartFrameAssumed => "history.helix-start-frame-assumed",
            Self::HelixEndPointAssumed => "history.helix-end-point-assumed",
            Self::ParameterExpressionText => "parameter.expression-text",
            Self::EmptyMember => "container.empty-member",
            Self::SketchGeometryNotSupported => "sketch.geometry-not-supported",
            Self::SnapshotUnreadable => "snapshot.unreadable",
            Self::SnapshotInputStateAssumed => "snapshot.input-state-assumed",
            Self::ScopeMalformed => "history.scope-malformed",
            Self::EvaluationVertexUnowned => "history.evaluation-vertex-unowned",
            Self::EvaluationUnresolved => "history.evaluation-unresolved",
            Self::EvaluationBoundaryPartial => "history.evaluation-boundary-partial",
            Self::EvaluationBoundaryVertexAssumed => "history.evaluation-boundary-vertex-assumed",
            Self::EvaluationCoedgeSenseAssumed => "history.evaluation-coedge-sense-assumed",
            Self::EvaluationFaceSenseAssumed => "history.evaluation-face-sense-assumed",
            Self::EvaluationReferenceDirectionAssumed => {
                "history.evaluation-reference-direction-assumed"
            }
            Self::EvaluationCylinderAxisAssumed => "history.evaluation-cylinder-axis-assumed",
            Self::EvaluationConeAxisAssumed => "history.evaluation-cone-axis-assumed",
            Self::EvaluationTorusAxisAssumed => "history.evaluation-torus-axis-assumed",
            Self::EvaluationArcRangeUnstated => "history.evaluation-arc-range-unstated",
            Self::RecordMalformed => "record.malformed",
            Self::MemberUnreadable => "member.unreadable",
            Self::CylinderAxisAssumed => "topology.cylinder-axis-assumed",
            Self::CylinderAxisMissing => "topology.cylinder-axis-missing",
            Self::EdgeGeometryUnsampled => "topology.edge-geometry-unsampled",
            Self::StepUnreadable => "step.unreadable",
            Self::StepTextUnavailable => "step.source-text-unavailable",
            Self::RollbackUnread => "history.rollback-unread",
            Self::ExternalMemberMissing => "external.member-missing",
            Self::ExternalReferenceMismatch => "external.reference-mismatch",
            Self::AssemblyReferenceUnresolved => "assembly.reference-unresolved",
            Self::AssemblyPartNameAssumed => "assembly.part-name-assumed",
            Self::AssemblyRecordUnsupported => "assembly.record-unsupported",
            Self::AssemblyRecordRepeated => "assembly.record-repeated",
            Self::AssemblyInstancesMissing => "assembly.instances-missing",
            Self::MateUnsupported => "assembly.mate-unsupported",
            Self::MateLimitsUnresolved => "assembly.mate-limits-unresolved",
            Self::AssemblyFeatureUnsupported => "assembly.feature-unsupported",
            Self::MateLimitsAssumed => "assembly.mate-limits-assumed",
            Self::MateFrameAssumed => "assembly.mate-frame-assumed",
            Self::MateFrameUnresolved => "assembly.mate-frame-unresolved",
            Self::MateWorkLimited => "assembly.mate-work-limited",
            Self::MateDiagnosticsAggregated => "assembly.mate-diagnostics-aggregated",
        }
    }
    pub(super) fn matches(self, note: &LossNote) -> bool {
        note.code.namespace() == "onshape" && note.code.local_code() == self.code()
    }
    pub(super) fn note(self, message: impl Into<String>) -> LossNote {
        LossNote::new(
            LossKind::namespaced(
                cadmpeg_ir::loss_namespace!("onshape"),
                self.code(),
                match self {
                    Self::StepUnreadable => LossTaxonomy::GeometryNotTransferred,
                    Self::ExternalMemberMissing
                    | Self::ExternalReferenceMismatch
                    | Self::AssemblyReferenceUnresolved
                    | Self::AssemblyInstancesMissing => LossTaxonomy::AssemblyComponentsExternal,
                    Self::AssemblyRecordRepeated => LossTaxonomy::ObjectRecordsUntransferred,
                    Self::AssemblyRecordUnsupported => {
                        LossTaxonomy::AssemblyPlacementsNotTransferred
                    }
                    Self::EmptyMember
                    | Self::MemberUnreadable
                    | Self::HistoricalPartName
                    | Self::StepTextUnavailable => LossTaxonomy::MetadataNotTransferred,
                    _ => LossTaxonomy::FeatureHistoryRetained,
                },
            ),
            message,
        )
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn external_loss_codes_are_pinned() {
        assert_eq!(
            OnshapeLossCode::AssemblyPartNameAssumed.code(),
            "assembly.part-name-assumed"
        );
        assert_eq!(
            OnshapeLossCode::SketchFaceProducerUnresolved.code(),
            "history.sketch-face-producer-unresolved"
        );
        assert_eq!(
            OnshapeLossCode::EvaluationUnresolved.code(),
            "history.evaluation-unresolved"
        );
        assert_eq!(
            OnshapeLossCode::EvaluationBoundaryPartial.code(),
            "history.evaluation-boundary-partial"
        );
        assert_eq!(
            OnshapeLossCode::EvaluationFaceSenseAssumed.code(),
            "history.evaluation-face-sense-assumed"
        );
        assert_eq!(
            OnshapeLossCode::EvaluationReferenceDirectionAssumed.code(),
            "history.evaluation-reference-direction-assumed"
        );
        assert_eq!(
            OnshapeLossCode::EvaluationCylinderAxisAssumed.code(),
            "history.evaluation-cylinder-axis-assumed"
        );
        assert_eq!(
            OnshapeLossCode::EvaluationConeAxisAssumed.code(),
            "history.evaluation-cone-axis-assumed"
        );
        assert_eq!(
            OnshapeLossCode::EvaluationTorusAxisAssumed.code(),
            "history.evaluation-torus-axis-assumed"
        );
        assert_eq!(
            OnshapeLossCode::EvaluationArcRangeUnstated.code(),
            "history.evaluation-arc-range-unstated"
        );
        assert_eq!(
            OnshapeLossCode::ExtrudeFaceOrientationAssumed.code(),
            "extrude.face-orientation-assumed"
        );
        assert_eq!(
            OnshapeLossCode::ExtrudeFaceExtensionAssumed.code(),
            "extrude.face-extension-assumed"
        );
        assert_eq!(
            OnshapeLossCode::ExtrudeFirstIntersectionAssumed.code(),
            "extrude.first-intersection-assumed"
        );
        assert_eq!(
            OnshapeLossCode::ExtrudeStartEdgeAssumed.code(),
            "extrude.start-edge-assumed"
        );
        assert_eq!(
            OnshapeLossCode::ExtrudeBodyFaceUnsupported.code(),
            "extrude.body-face-unsupported"
        );
        assert_eq!(
            OnshapeLossCode::ExternalMemberMissing.code(),
            "external.member-missing"
        );
        assert_eq!(
            OnshapeLossCode::ExternalReferenceMismatch.code(),
            "external.reference-mismatch"
        );
        assert_eq!(
            OnshapeLossCode::RegionAlternateUnread.code(),
            "sketch.region-alternate-unread"
        );
        assert_eq!(
            OnshapeLossCode::RegionQueryEmpty.code(),
            "sketch.region-query-empty"
        );
        assert_eq!(
            OnshapeLossCode::HelixFaceFrameAssumed.code(),
            "history.helix-face-frame-assumed"
        );
        assert_eq!(
            OnshapeLossCode::HelixStartFrameAssumed.code(),
            "history.helix-start-frame-assumed"
        );
        assert_eq!(
            OnshapeLossCode::HelixEndPointAssumed.code(),
            "history.helix-end-point-assumed"
        );
    }
}
