//! Shared intake catalog and reader dispatch. Extensions are case insensitive.
use serde::Serialize;

#[derive(Serialize)]
pub struct Format {
    pub program: &'static str,
    pub extensions: &'static [&'static str],
    pub aliases: &'static [&'static str],
    pub readers: &'static [&'static str],
}

pub const FORMATS: &[Format] = &[
    Format {
        program: "Fusion",
        extensions: &["f3d", "f3z"],
        aliases: &[],
        readers: &["f3d", "f3z"],
    },
    Format {
        program: "Inventor",
        extensions: &["ipt", "iam"],
        aliases: &[],
        readers: &["ipt", "iam"],
    },
    Format {
        program: "SolidWorks",
        extensions: &["sldprt", "sldasm"],
        aliases: &[],
        readers: &["sldprt"],
    },
    Format {
        program: "FreeCAD",
        extensions: &["FCStd"],
        aliases: &[],
        readers: &["fcstd"],
    },
    Format {
        program: "Creo",
        extensions: &["prt", "asm"],
        aliases: &[],
        readers: &["prt"],
    },
    Format {
        program: "CATIA",
        extensions: &["CATPart", "CATProduct"],
        aliases: &[],
        readers: &["catpart"],
    },
    Format {
        program: "NX",
        extensions: &["prt"],
        aliases: &[],
        readers: &["prt"],
    },
    Format {
        program: "Solid Edge",
        extensions: &["par", "psm", "asm"],
        aliases: &[],
        readers: &[],
    },
    Format {
        program: "Alibre",
        extensions: &["AD_PRT", "AD_SMP", "AD_ASM"],
        aliases: &[],
        readers: &[],
    },
    // A zip Dutchman makes from an Onshape Part Studio. The recipe check measures its STEP
    // export (`check::bundle_step`); the own-files intake has no reader for it.
    Format {
        program: "Onshape",
        extensions: &["onshape-bundle"],
        aliases: &[],
        readers: &[],
    },
    Format {
        program: "Rhino",
        extensions: &["3dm"],
        aliases: &[],
        readers: &["3dm"],
    },
    Format {
        program: "ACIS",
        extensions: &["sat", "sab"],
        aliases: &["smt", "smb"],
        readers: &["sat", "sab", "smt", "smb"],
    },
    Format {
        program: "STEP",
        extensions: &["step", "stp"],
        aliases: &[],
        readers: &["step", "stp"],
    },
    Format {
        program: "IGES",
        extensions: &["igs", "iges"],
        aliases: &[],
        readers: &["igs", "iges"],
    },
    Format {
        program: "Mesh",
        extensions: &["gltf", "glb", "stl", "3mf", "obj"],
        aliases: &[],
        readers: &[],
    },
    Format {
        program: "Creo View",
        extensions: &[],
        aliases: &["pvz"],
        readers: &["pvz"],
    },
];

/// Settings-only formats: Inventor project XML describes paths and project options,
/// never part or assembly geometry.
pub const NO_MODEL_EXTENSIONS: &[(&str, &str)] = &[(
    "ipj",
    "An Inventor project file (.ipj) holds settings, not a model. Send it together with the assembly (.iam) and its parts (.ipt), as a bundle or as files added to that assembly's upload.",
)];

pub fn no_model_advice(ext: &str) -> Option<&'static str> {
    NO_MODEL_EXTENSIONS
        .iter()
        .find(|(known, _)| known.eq_ignore_ascii_case(ext))
        .map(|(_, advice)| *advice)
}

pub fn format(ext: &str) -> Option<&'static Format> {
    FORMATS.iter().find(|f| {
        f.extensions
            .iter()
            .chain(f.aliases)
            .any(|e| e.eq_ignore_ascii_case(ext))
    })
}

/// Whether a native extension identifies a CAD design rather than a report or mesh.
pub fn is_design(ext: &str) -> bool {
    FORMATS.iter().any(|f| {
        matches!(
            f.program,
            "Fusion"
                | "Inventor"
                | "SolidWorks"
                | "Creo"
                | "CATIA"
                | "NX"
                | "Solid Edge"
                | "Alibre"
                | "FreeCAD"
                | "Onshape"
                | "Rhino"
                | "ACIS"
                | "STEP"
        ) && f
            .extensions
            .iter()
            .chain(f.aliases)
            .any(|e| e.eq_ignore_ascii_case(ext))
    })
}

/// The program a file type comes from, whether or not a reader can open it ("Creo or NX" for .prt).
pub fn program_for(ext: &str) -> Option<String> {
    let names: Vec<&str> = FORMATS
        .iter()
        .filter(|f| {
            f.extensions
                .iter()
                .chain(f.aliases)
                .any(|e| e.eq_ignore_ascii_case(ext))
        })
        .map(|f| f.program)
        .collect();
    (!names.is_empty()).then(|| names.join(" or "))
}

pub fn has_reader(ext: &str) -> bool {
    FORMATS
        .iter()
        .any(|f| f.readers.iter().any(|e| e.eq_ignore_ascii_case(ext)))
}

pub fn known_line() -> String {
    let names = FORMATS
        .iter()
        .filter(|f| !f.extensions.is_empty())
        .map(|f| {
            if matches!(f.program, "STEP" | "IGES") {
                f.program.to_string()
            } else {
                let extensions = f
                    .extensions
                    .iter()
                    .map(|e| format!(".{e}"))
                    .collect::<Vec<_>>()
                    .join(", ");
                format!("{} ({extensions})", f.program)
            }
        })
        .collect::<Vec<_>>()
        .join(", ");
    format!("Known: {names}, or a .zip. Anything else is welcome too.")
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn design_extensions() {
        for ext in [
            "f3d",
            "f3z",
            "ipt",
            "iam",
            "sldprt",
            "sldasm",
            "FCStd",
            "prt",
            "asm",
            "CATPart",
            "CATProduct",
            "par",
            "psm",
            "AD_PRT",
            "AD_SMP",
            "AD_ASM",
            "onshape-bundle",
            "3dm",
            "sat",
            "sab",
            "smt",
            "smb",
            "step",
            "stp",
        ] {
            assert!(is_design(ext), "{ext}");
        }
        for ext in [
            "jpg", "png", "txt", "json", "md", "log", "xlsx", "stl", "obj", "3mf", "gltf", "glb",
            "zip", "unknown", "", "pvz", "igs", "iges",
        ] {
            assert!(!is_design(ext), "{ext}");
        }
        for (name, expected) in [
            ("K12g.convert.json", false),
            ("x.jpg", false),
            ("x.png", false),
            ("x.md", false),
            ("x.log", false),
            ("x.xlsx", false),
            ("x.f3d", true),
            ("x.SLDPRT", true),
            ("x.step", true),
        ] {
            assert_eq!(
                // formats.rs is also built into fixture-check, which has no pairs module.
                is_design(name.rsplit('.').next().unwrap_or_default()),
                expected,
                "{name}"
            );
        }
    }

    #[test]
    fn known_line_and_reader_catalogue() {
        assert_eq!(known_line(), "Known: Fusion (.f3d, .f3z), Inventor (.ipt, .iam), SolidWorks (.sldprt, .sldasm), FreeCAD (.FCStd), Creo (.prt, .asm), CATIA (.CATPart, .CATProduct), NX (.prt), Solid Edge (.par, .psm, .asm), Alibre (.AD_PRT, .AD_SMP, .AD_ASM), Onshape (.onshape-bundle), Rhino (.3dm), ACIS (.sat, .sab), STEP, IGES, Mesh (.gltf, .glb, .stl, .3mf, .obj), or a .zip. Anything else is welcome too.");
        assert_eq!(program_for("F3Z").as_deref(), Some("Fusion"));
        assert_eq!(program_for("prt").as_deref(), Some("Creo or NX"));
        assert_eq!(program_for("design2027"), None);
        for f in FORMATS {
            for ext in f.extensions.iter().chain(f.aliases) {
                assert!(format(ext).is_some());
            }
            for ext in f.readers {
                assert!(has_reader(ext));
            }
        }
        assert!(!has_reader("newformat"));
        assert!(has_reader("FCStd"));
        assert!(has_reader("pvz"));
    }
}
