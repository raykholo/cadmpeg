// SPDX-License-Identifier: Apache-2.0

use cadmpeg_core::decode::{CompanionError, Companions};

use super::Directory;

#[test]
fn paths_resolve_against_the_file_that_names_them() {
    let directory = tempfile::tempdir().expect("directory");
    let nested = directory.path().join("parts");
    std::fs::create_dir(&nested).expect("nested directory");
    std::fs::write(directory.path().join("root.usda"), b"root").expect("root");
    std::fs::write(nested.join("bolt.usda"), b"bolt").expect("bolt");
    std::fs::write(directory.path().join("shared.usda"), b"shared").expect("shared");
    let source = Directory::beside(&directory.path().join("root.usda"));
    let bolt = source
        .open(None, "./parts/bolt.usda", 64)
        .expect("relative to the input");
    assert_eq!(bolt.bytes, b"bolt");
    let shared = source
        .open(Some(&bolt.id), "../shared.usda", 64)
        .expect("relative to the naming file");
    assert_eq!(shared.bytes, b"shared");
    let again = source
        .open(None, "shared.usda", 64)
        .expect("a second path to the same file");
    assert_eq!(again.id, shared.id);
}

#[test]
fn a_missing_or_oversized_file_is_unavailable() {
    let directory = tempfile::tempdir().expect("directory");
    std::fs::write(directory.path().join("root.usda"), b"root").expect("root");
    let source = Directory::beside(&directory.path().join("root.usda"));
    assert!(matches!(
        source.open(None, "absent.usda", 64),
        Err(CompanionError::NotFound)
    ));
    assert!(matches!(
        source.open(None, "root.usda", 3),
        Err(CompanionError::Unread(_))
    ));
}

#[test]
fn a_reason_names_no_folder_of_the_user() {
    let directory = tempfile::tempdir().expect("directory");
    let nested = directory.path().join("parts");
    std::fs::create_dir(&nested).expect("nested directory");
    std::fs::write(directory.path().join("root.usda"), b"root").expect("root");
    let source = Directory::beside(&directory.path().join("root.usda"));
    let reasons = [
        source.open(None, "absent.usda", 64).map(|_| ()),
        source.locate(None, "absent.usda").map(|_| ()),
        source.open(None, "root.usda", 3).map(|_| ()),
        source.open(None, "parts", 64).map(|_| ()),
    ];
    let folder = directory
        .path()
        .file_name()
        .expect("folder name")
        .to_string_lossy()
        .into_owned();
    for reason in reasons {
        let reason = reason.expect_err("the file is not available").to_string();
        assert!(!reason.is_empty());
        assert!(!reason.contains(&folder), "{reason}");
    }
}

#[test]
fn a_located_file_has_the_identity_that_opening_it_gives() {
    let directory = tempfile::tempdir().expect("directory");
    std::fs::write(directory.path().join("root.usda"), b"root").expect("root");
    std::fs::write(directory.path().join("texture.png"), b"png").expect("texture");
    let source = Directory::beside(&directory.path().join("root.usda"));
    let located = source.locate(None, "./texture.png").expect("located");
    let opened = source.open(None, "texture.png", 64).expect("opened");
    assert_eq!(located, opened.id);
    assert!(source.locate(None, "absent.png").is_err());
}

#[test]
fn a_percent_encoded_path_names_the_decoded_file() {
    let directory = tempfile::tempdir().expect("directory");
    let library = directory.path().join("Material Library");
    std::fs::create_dir(&library).expect("library");
    std::fs::write(directory.path().join("root.usda"), b"root").expect("root");
    std::fs::write(library.join("physics.usda"), b"physics").expect("layer");
    let source = Directory::beside(&directory.path().join("root.usda"));
    let layer = source
        .open(None, "./Material%20Library/physics.usda", 64)
        .expect("the decoded path");
    assert_eq!(layer.bytes, b"physics");
    assert!(source
        .open(None, "./Material%2Library/physics.usda", 64)
        .is_err());
}

#[test]
fn path_escapes_are_refused_without_leaking_host_folders() {
    let outer = tempfile::tempdir().expect("outer");
    let model_dir = outer.path().join("model_jail");
    std::fs::create_dir(&model_dir).expect("model dir");
    let sub = model_dir.join("meshes");
    std::fs::create_dir(&sub).expect("sub dir");
    std::fs::write(outer.path().join("secret.stl"), b"secret").expect("secret");
    std::fs::write(model_dir.join("root.urdf"), b"<robot/>").expect("root");
    std::fs::write(sub.join("inside.stl"), b"inside").expect("inside");

    let source = Directory::beside(&model_dir.join("root.urdf"));
    assert_eq!(
        source.open(None, "meshes/inside.stl", 64).unwrap().bytes,
        b"inside"
    );

    let outer_name = outer
        .path()
        .file_name()
        .expect("outer name")
        .to_string_lossy()
        .into_owned();
    let abs_secret = outer.path().join("secret.stl");
    let abs_secret_str = abs_secret.to_string_lossy().into_owned();
    for bad in [
        "../secret.stl",
        "meshes/../../secret.stl",
        "%2e%2e%2fsecret.stl",
        "meshes/inside.stl\0extra",
        "C:\\Windows\\win.ini",
        "/etc/passwd",
        abs_secret_str.as_str(),
        "file:///etc/passwd",
        "http://example.com/a.stl",
    ] {
        let Err(err) = source.open(None, bad, 64) else {
            panic!("must refuse {bad:?}");
        };
        assert!(
            matches!(err, CompanionError::Unread(_)),
            "{bad:?} gave {err:?}"
        );
        let msg = err.to_string();
        assert!(!msg.contains(&outer_name), "{bad:?} leaked folder: {msg}");
    }

    #[cfg(unix)]
    {
        use std::os::unix::fs::symlink;
        symlink(outer.path().join("secret.stl"), sub.join("link_escape.stl")).expect("symlink");
        symlink(
            outer.path().join("missing_outside.stl"),
            sub.join("dangling_escape.stl"),
        )
        .expect("dangling symlink");
        for bad in ["meshes/link_escape.stl", "meshes/dangling_escape.stl"] {
            let Err(err) = source.open(None, bad, 64) else {
                panic!("must refuse symlink {bad:?}");
            };
            assert!(
                matches!(err, CompanionError::Unread(_)),
                "{bad:?} gave {err:?}"
            );
            let msg = err.to_string();
            assert!(!msg.contains(&outer_name), "{bad:?} leaked folder: {msg}");
        }
    }
}

#[test]
fn ros_package_uris_resolve_and_stay_jailed() {
    let outer = tempfile::tempdir().expect("outer");
    let model_dir = outer.path().join("model");
    let pkg_dir = outer.path().join("my_pkg");
    std::fs::create_dir(&model_dir).expect("model dir");
    std::fs::create_dir_all(pkg_dir.join("meshes")).expect("pkg meshes");
    std::fs::write(outer.path().join("secret.stl"), b"secret").expect("secret");
    std::fs::write(model_dir.join("robot.urdf"), b"<robot/>").expect("robot");
    std::fs::write(pkg_dir.join("meshes/arm.stl"), b"arm_stl").expect("arm");

    let mappings = vec![super::PackageMapping {
        name: "my_pkg".to_owned(),
        dir: pkg_dir.clone(),
    }];
    let source = Directory::beside_with_packages(&model_dir.join("robot.urdf"), &mappings);

    let opened = source
        .open(None, "package://my_pkg/meshes/arm.stl", 64)
        .expect("resolve package URI");
    assert_eq!(opened.bytes, b"arm_stl");

    let missing_pkg = source
        .open(None, "package://other_pkg/meshes/arm.stl", 64)
        .expect_err("unmapped package");
    assert!(matches!(missing_pkg, CompanionError::Unread(_)));
    assert!(missing_pkg.to_string().contains("other_pkg"));

    for bad in [
        "package://my_pkg/../secret.stl",
        "package://my_pkg/meshes/../../secret.stl",
        "package://my_pkg//etc/passwd",
        "package://my_pkg",
        "package:///meshes/arm.stl",
    ] {
        let Err(err) = source.open(None, bad, 64) else {
            panic!("must refuse {bad:?}");
        };
        assert!(
            matches!(err, CompanionError::Unread(_)),
            "{bad:?} gave {err:?}"
        );
    }

    #[cfg(unix)]
    {
        use std::os::unix::fs::symlink;
        symlink(
            outer.path().join("secret.stl"),
            pkg_dir.join("meshes/escape.stl"),
        )
        .expect("pkg symlink");
        let err = source
            .open(None, "package://my_pkg/meshes/escape.stl", 64)
            .expect_err("must refuse symlink escape in package");
        assert!(matches!(err, CompanionError::Unread(_)));
    }
}
