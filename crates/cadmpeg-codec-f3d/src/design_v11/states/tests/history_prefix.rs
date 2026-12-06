/// A member scope reads the histories of the member's own document, not of
/// the document whose xref table holds the member's `File` definition.
#[test]
fn a_member_scope_reads_the_histories_of_its_own_document() {
    assert_eq!(super::super::history_prefix("f3d:model:component#root"), "");
    assert_eq!(
        super::super::history_prefix("f3d:xref:product-definition#part.f3d"),
        "part.f3d@"
    );
    assert_eq!(
        super::super::history_prefix("f3d:outer.f3d@xref:product-definition#inner.f3d"),
        "inner.f3d@"
    );
    assert_eq!(
        super::super::history_prefix("f3d:outer.f3d@model:component#part"),
        "outer.f3d@"
    );
}
