// SPDX-License-Identifier: Apache-2.0
//! The files beside a decoded input that it names by path.
//!
//! Lookups are strictly jailed inside the model's directory or a caller-stated
//! ROS `package://NAME/...` folder: absolute paths, drive prefixes, NUL bytes,
//! `..` traversal past the root, and symlinks resolving outside the root are
//! refused without leaking host directory names.

#![cfg_attr(not(test), deny(clippy::arithmetic_side_effects))]

use std::collections::BTreeMap;
use std::ffi::OsString;
use std::fs::File;
use std::io::Read;
use std::path::{Component, Path, PathBuf};

use cadmpeg_core::decode::{Companion, CompanionError, Companions};
use cadmpeg_core::text::percent_decoded;

/// One caller-supplied mapping from a ROS package name (`package://NAME/...`)
/// to a local directory.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct PackageMapping {
    pub(crate) name: String,
    pub(crate) dir: PathBuf,
}

#[derive(Debug, Clone)]
enum PackageRoot {
    Canonical(PathBuf),
    Invalid,
}

#[derive(Debug, Clone)]
pub(crate) struct Directory {
    input: PathBuf,
    root_dir: Option<PathBuf>,
    packages: BTreeMap<String, PackageRoot>,
}

impl Directory {
    #[cfg(test)]
    pub(crate) fn beside(input: &Path) -> Self {
        Self::beside_with_packages(input, &[])
    }

    pub(crate) fn beside_with_packages(input: &Path, mappings: &[PackageMapping]) -> Self {
        let canonical_input = input.canonicalize().unwrap_or_else(|_| input.to_owned());
        let root_dir = canonical_input
            .parent()
            .filter(|parent| !parent.as_os_str().is_empty())
            .map(Path::to_path_buf)
            .or_else(|| std::env::current_dir().ok())
            .and_then(|dir| dir.canonicalize().ok());
        let mut packages = BTreeMap::new();
        for mapping in mappings {
            let root = match mapping.dir.canonicalize() {
                Ok(dir) if dir.is_dir() => PackageRoot::Canonical(dir),
                _ => PackageRoot::Invalid,
            };
            packages.insert(mapping.name.clone(), root);
        }
        Self {
            input: canonical_input,
            root_dir,
            packages,
        }
    }

    fn resolve(&self, anchor: Option<&str>, path: &str) -> Result<PathBuf, CompanionError> {
        if path.contains('\0') {
            return Err(CompanionError::Unread(
                "path contains a NUL byte".to_owned(),
            ));
        }
        if let Some(rest) = path.strip_prefix("package://") {
            let Some((pkg_name, rel)) = rest.split_once('/') else {
                return Err(CompanionError::Unread("invalid package:// URI".to_owned()));
            };
            if pkg_name.is_empty() || pkg_name == "." || pkg_name == ".." || pkg_name.contains('\\')
            {
                return Err(CompanionError::Unread("invalid package:// URI".to_owned()));
            }
            let pkg_root = match self.packages.get(pkg_name) {
                Some(PackageRoot::Canonical(dir)) => dir.as_path(),
                Some(PackageRoot::Invalid) => {
                    return Err(CompanionError::Unread(format!(
                        "package folder for ROS package `{pkg_name}` is not a readable directory"
                    )));
                }
                None => {
                    return Err(CompanionError::Unread(format!(
                        "no package folder was given for ROS package `{pkg_name}`"
                    )));
                }
            };
            return resolve_jailed(pkg_root, pkg_root, rel, "package folder");
        }

        let root_dir = self
            .root_dir
            .as_deref()
            .ok_or_else(|| CompanionError::Unread("model folder is not available".to_owned()))?;
        match anchor {
            None => resolve_jailed(root_dir, root_dir, path, "allowed folder"),
            Some(anchor_str) => {
                if anchor_str.contains('\0') {
                    return Err(CompanionError::Unread(
                        "anchor contains a NUL byte".to_owned(),
                    ));
                }
                let anchor_canon = Path::new(anchor_str).canonicalize().map_err(|_| {
                    CompanionError::Unread("anchor file is not available".to_owned())
                })?;
                let jail = self.containing_root(&anchor_canon).ok_or_else(|| {
                    CompanionError::Unread("anchor escapes the allowed folder".to_owned())
                })?;
                let parent = anchor_canon
                    .parent()
                    .filter(|p| p.starts_with(jail))
                    .unwrap_or(jail)
                    .to_path_buf();
                resolve_jailed(jail, &parent, path, "allowed folder")
            }
        }
    }

    fn containing_root(&self, candidate: &Path) -> Option<&Path> {
        if let Some(root) = self.root_dir.as_deref() {
            if candidate.starts_with(root) {
                return Some(root);
            }
        }
        for root in self.packages.values() {
            if let PackageRoot::Canonical(dir) = root {
                if candidate.starts_with(dir) {
                    return Some(dir.as_path());
                }
            }
        }
        None
    }
}

fn has_drive_prefix(segment: &str) -> bool {
    let bytes = segment.as_bytes();
    bytes.len() >= 2 && bytes[0].is_ascii_alphabetic() && bytes[1] == b':'
}

fn has_uri_scheme(path: &str) -> bool {
    path.split_once("://")
        .is_some_and(|(scheme, _)| !scheme.is_empty() && !scheme.contains(['/', '\\']))
}

fn resolve_jailed(
    jail_root: &Path,
    base_dir: &Path,
    raw_path: &str,
    jail_label: &str,
) -> Result<PathBuf, CompanionError> {
    match resolve_once(jail_root, base_dir, raw_path, jail_label) {
        Ok(resolved) => Ok(resolved),
        Err(CompanionError::NotFound) => {
            let Some(decoded) = percent_decoded(raw_path).filter(|decoded| decoded != raw_path)
            else {
                return Err(CompanionError::NotFound);
            };
            resolve_once(jail_root, base_dir, &decoded, jail_label)
        }
        Err(other) => Err(other),
    }
}

fn lexical_join_jailed(
    jail_root: &Path,
    base_dir: &Path,
    raw: &str,
    jail_label: &str,
) -> Result<(Vec<OsString>, PathBuf), CompanionError> {
    if raw.is_empty() {
        return Err(CompanionError::Unread("empty companion path".to_owned()));
    }
    if raw.contains('\0') {
        return Err(CompanionError::Unread(
            "path contains a NUL byte".to_owned(),
        ));
    }
    if has_uri_scheme(raw) {
        return Err(CompanionError::Unread(format!(
            "URI escapes the {jail_label}"
        )));
    }
    if raw.starts_with('/')
        || raw.starts_with('\\')
        || has_drive_prefix(raw)
        || Path::new(raw).is_absolute()
    {
        return Err(CompanionError::Unread(format!(
            "absolute path escapes the {jail_label}"
        )));
    }
    let rel_base = base_dir
        .strip_prefix(jail_root)
        .map_err(|_| CompanionError::Unread(format!("path escapes the {jail_label}")))?;
    let mut stack: Vec<OsString> = Vec::new();
    for comp in rel_base.components() {
        match comp {
            Component::Normal(seg) => stack.push(seg.to_os_string()),
            Component::CurDir => {}
            Component::ParentDir | Component::RootDir | Component::Prefix(_) => {
                return Err(CompanionError::Unread(format!(
                    "path escapes the {jail_label}"
                )));
            }
        }
    }
    for seg in raw.split(['/', '\\']) {
        match seg {
            "" | "." => {}
            ".." => {
                if stack.pop().is_none() {
                    return Err(CompanionError::Unread(format!(
                        "path escapes the {jail_label}"
                    )));
                }
            }
            part => {
                if has_drive_prefix(part) {
                    return Err(CompanionError::Unread(format!(
                        "path escapes the {jail_label}"
                    )));
                }
                stack.push(OsString::from(part));
            }
        }
    }
    let mut candidate = jail_root.to_path_buf();
    for seg in &stack {
        candidate.push(seg);
    }
    Ok((stack, candidate))
}

fn check_dangling_symlink_escape(
    jail_root: &Path,
    segments: &[OsString],
    jail_label: &str,
) -> Result<(), CompanionError> {
    let mut prefix = jail_root.to_path_buf();
    for seg in segments {
        prefix.push(seg);
        let Ok(meta) = std::fs::symlink_metadata(&prefix) else {
            break;
        };
        if meta.file_type().is_symlink() {
            if let Ok(canon) = prefix.canonicalize() {
                if !canon.starts_with(jail_root) {
                    return Err(CompanionError::Unread(format!(
                        "path escapes the {jail_label}"
                    )));
                }
            } else if let Ok(target) = std::fs::read_link(&prefix) {
                let target_str = target.to_string_lossy();
                let parent = prefix.parent().unwrap_or(jail_root);
                if target.is_absolute() {
                    if !target.starts_with(jail_root) {
                        return Err(CompanionError::Unread(format!(
                            "path escapes the {jail_label}"
                        )));
                    }
                } else {
                    lexical_join_jailed(jail_root, parent, &target_str, jail_label)?;
                }
            }
        } else if let Ok(canon) = prefix.canonicalize() {
            if !canon.starts_with(jail_root) {
                return Err(CompanionError::Unread(format!(
                    "path escapes the {jail_label}"
                )));
            }
        }
    }
    Ok(())
}

fn resolve_once(
    jail_root: &Path,
    base_dir: &Path,
    raw: &str,
    jail_label: &str,
) -> Result<PathBuf, CompanionError> {
    let (segments, candidate) = lexical_join_jailed(jail_root, base_dir, raw, jail_label)?;
    match candidate.canonicalize() {
        Ok(resolved) => {
            if !resolved.starts_with(jail_root) {
                return Err(CompanionError::Unread(format!(
                    "path escapes the {jail_label}"
                )));
            }
            Ok(resolved)
        }
        Err(error) if error.kind() == std::io::ErrorKind::NotFound => {
            check_dangling_symlink_escape(jail_root, &segments, jail_label)?;
            Err(CompanionError::NotFound)
        }
        Err(error) => Err(CompanionError::from(error)),
    }
}

impl Companions for Directory {
    fn root_id(&self) -> Option<String> {
        Some(self.input.to_string_lossy().into_owned())
    }

    fn locate(&self, anchor: Option<&str>, path: &str) -> Result<String, CompanionError> {
        Ok(self.resolve(anchor, path)?.to_string_lossy().into_owned())
    }

    fn open(
        &self,
        anchor: Option<&str>,
        path: &str,
        max_bytes: u64,
    ) -> Result<Companion, CompanionError> {
        let resolved = self.resolve(anchor, path)?;
        let file = File::open(&resolved)?;
        if !file.metadata()?.is_file() {
            return Err(CompanionError::Unread("not a regular file".to_owned()));
        }
        let mut bytes = Vec::new();
        let take_limit = max_bytes.checked_add(1_u64).ok_or_else(|| {
            CompanionError::Unread(format!(
                "exceeds the remaining input budget of {max_bytes} bytes"
            ))
        })?;
        file.take(take_limit).read_to_end(&mut bytes)?;
        if cadmpeg_core::decode::u64_from_index(bytes.len()) > max_bytes {
            return Err(CompanionError::Unread(format!(
                "exceeds the remaining input budget of {max_bytes} bytes"
            )));
        }
        Ok(Companion {
            id: resolved.to_string_lossy().into_owned(),
            bytes,
        })
    }
}

#[cfg(test)]
mod tests;
