// SPDX-License-Identifier: Apache-2.0
use std::collections::BTreeSet;
use std::f64::consts::FRAC_PI_2;

use cadmpeg_mechanism::robot::{
    Contact, Drive, Follower, Form, Freedom, Held, Hold, Inertial, Joint, Link, Mesh, Motion, On,
    Pose, Robot, Shape, Speed, Velocity,
};

use super::hull::{convex_hull_within, MAX_STL_TRIANGLES};
use super::{even_chunks, files, plan_meshes, stl, WriteOptions, Writer};
use crate::loss::UrdfLossCode;

fn at(x: f64) -> Pose {
    Pose {
        position: [x, 0.0, 0.0],
        ..Pose::default()
    }
}

/// A quarter turn about z at `x`.
fn turned(x: f64) -> Pose {
    let half = std::f64::consts::FRAC_1_SQRT_2;
    Pose {
        rotation: [half, 0.0, 0.0, half],
        ..at(x)
    }
}

fn freedom(name: &str) -> Freedom {
    Freedom {
        name: name.to_owned(),
        motion: Motion::Turn,
        axis: [0.0, 0.0, 1.0],
        limits: [None; 2],
        at: 0.0,
        point: [0.0; 3],
        along: [0.0, 0.0, 1.0],
        drives: Vec::new(),
        speed: Speed::default(),
    }
}

fn hold(parent: Option<usize>, frames: [Pose; 2], freedoms: Vec<Freedom>) -> Hold {
    let name = freedoms.first().map_or("fixed", |first| &first.name);
    Hold {
        parent,
        place: Pose::default(),
        joint: Joint {
            name: name.to_owned(),
            frames,
            freedoms,
        },
    }
}

fn link(name: &str, held: Held) -> Link {
    Link {
        name: name.to_owned(),
        held,
        inertial: Inertial {
            mass: 6.0,
            center: at(0.5),
            moments: [3.0, 4.0, 5.0],
        },
        shapes: Vec::new(),
        velocity: Velocity::default(),
    }
}

/// `base`, and `arm` that `freedoms` hold 2 m from it.
fn pair(base: Held, freedoms: Vec<Freedom>) -> Robot {
    Robot {
        name: "pair".to_owned(),
        links: vec![
            link("base", base),
            link(
                "arm",
                Held::By(hold(Some(0), [at(2.0), at(0.25)], freedoms)),
            ),
        ],
        gravity: 9.81,
        ..Robot::default()
    }
}

/// The text of a model, its loss notes, and their local codes.
fn write_with_options(
    robot: &Robot,
    options: WriteOptions<'_>,
) -> (
    String,
    Vec<cadmpeg_ir::report::loss::LossNote>,
    BTreeSet<String>,
) {
    let meshes = plan_meshes(robot, None);
    let mut writer = Writer::with_options(robot, &meshes, options);
    writer.write();
    let losses = writer.losses();
    let codes = losses
        .iter()
        .map(|loss| loss.code.local_code().to_owned())
        .collect();
    (writer.out, losses, codes)
}

/// The text of a model and the codes of its losses.
fn write(robot: &Robot) -> (String, BTreeSet<String>) {
    let (out, _, codes) = write_with_options(robot, WriteOptions::default());
    (out, codes)
}

fn codes<const N: usize>(codes: [&str; N]) -> BTreeSet<String> {
    codes.map(str::to_owned).into()
}

/// The element `tag` of the model with this name.
fn named<'a>(model: &'a roxmltree::Document<'_>, tag: &str, name: &str) -> roxmltree::Node<'a, 'a> {
    let mut elements = model.root_element().children();
    elements
        .find(|node| node.has_tag_name(tag) && node.attribute("name") == Some(name))
        .unwrap_or_else(|| panic!("no {tag} {name}"))
}

/// The one element at `path` in `node`.
fn inside<'a>(node: roxmltree::Node<'a, 'a>, path: &str) -> roxmltree::Node<'a, 'a> {
    path.split('/').fold(node, |node, tag| {
        let mut found = node.children().filter(|node| node.has_tag_name(tag));
        let first = found.next().unwrap_or_else(|| panic!("no {tag}"));
        assert!(found.next().is_none(), "more than one {tag}");
        first
    })
}

fn numbers(node: roxmltree::Node<'_, '_>, name: &str) -> Vec<f64> {
    let values = node.attribute(name).unwrap_or_default();
    let values = values.split_ascii_whitespace();
    values.map(|value| value.parse().unwrap()).collect()
}

/// The type, the parent, and the child of a joint.
fn ends<'a>(joint: roxmltree::Node<'a, 'a>) -> [&'a str; 3] {
    let link = |tag| inside(joint, tag).attribute("link").unwrap();
    [
        joint.attribute("type").unwrap(),
        link("parent"),
        link("child"),
    ]
}

fn elements<'a>(model: &'a roxmltree::Document<'_>, tag: &str) -> Vec<&'a str> {
    let children = model.root_element().children();
    let elements = children.filter(|node| node.has_tag_name(tag));
    elements.filter_map(|node| node.attribute("name")).collect()
}

#[test]
fn the_base_of_a_free_tree_is_the_root_in_world_coordinates() {
    let (text, losses) = write(&pair(Held::Free(turned(3.0)), vec![freedom("hinge")]));
    let model = roxmltree::Document::parse(&text).unwrap();
    assert_eq!(elements(&model, "link"), ["base", "arm"]);
    assert_eq!(elements(&model, "joint"), ["hinge"]);
    // The center at 0.5 along x of a link that is turned to y.
    let center = inside(named(&model, "link", "base"), "inertial/origin");
    for (value, stated) in numbers(center, "xyz").into_iter().zip([3.0, 0.5, 0.0]) {
        assert!((value - stated).abs() < 1e-12, "{value} {stated}");
    }
    assert!((numbers(center, "rpy")[2] - FRAC_PI_2).abs() < 1e-12);
    let hinge = named(&model, "joint", "hinge");
    assert_eq!(ends(hinge), ["continuous", "base", "arm"]);
    let place = numbers(inside(hinge, "origin"), "xyz");
    assert!((place[0] - 3.0).abs() < 1e-12 && (place[1] - 2.0).abs() < 1e-12);
    // The frame of the arm is that of the joint, 0.25 along it.
    let arm = inside(named(&model, "link", "arm"), "inertial/origin");
    assert_eq!(numbers(arm, "xyz"), [0.25, 0.0, 0.0]);
    assert_eq!(losses, codes(["link.free-omitted"]));
}

#[test]
fn a_model_with_fixed_geometry_or_more_trees_has_a_world_link() {
    let mut robot = pair(Held::Free(at(3.0)), vec![freedom("hinge")]);
    robot.links.push(link("loose", Held::Free(at(5.0))));
    robot.links.push(link(
        "wall",
        Held::By(hold(None, [at(7.0), at(0.0)], Vec::new())),
    ));
    let (text, losses) = write(&robot);
    // A joint states that each of these is free.
    assert_eq!(losses, codes([]));
    let model = roxmltree::Document::parse(&text).unwrap();
    assert_eq!(
        elements(&model, "link"),
        ["world", "base", "arm", "loose", "wall"]
    );
    for (joint, stated, x) in [
        ("base_free", ["floating", "world", "base"], 3.0),
        ("loose_free", ["floating", "world", "loose"], 5.0),
        ("fixed", ["fixed", "world", "wall"], 7.0),
    ] {
        let joint = named(&model, "joint", joint);
        assert_eq!(ends(joint), stated);
        assert_eq!(numbers(inside(joint, "origin"), "xyz"), [x, 0.0, 0.0]);
    }

    let mut robot = pair(Held::Free(at(3.0)), vec![freedom("hinge")]);
    robot.fixed.push(Shape {
        form: Form::Ball(0.1),
        place: at(1.0),
        color: None,
        shown: true,
        contact: None,
    });
    let (text, _) = write(&robot);
    let model = roxmltree::Document::parse(&text).unwrap();
    let ball = inside(named(&model, "link", "world"), "visual/origin");
    assert_eq!(numbers(ball, "xyz"), [1.0, 0.0, 0.0]);
}

#[test]
fn a_joint_with_two_freedoms_has_a_light_link_between_them() {
    let slide = Freedom {
        motion: Motion::Slide,
        limits: [Some(-0.1), None],
        ..freedom("slide")
    };
    let turn = Freedom {
        axis: [1.0, 0.0, 0.0],
        limits: [Some(-1.0), Some(2.0)],
        ..freedom("turn")
    };
    let (text, _) = write(&pair(Held::Free(Pose::default()), vec![slide, turn]));
    let model = roxmltree::Document::parse(&text).unwrap();
    let slide = named(&model, "joint", "slide");
    let turn = named(&model, "joint", "turn");
    let [_, _, between] = ends(slide);
    assert_eq!(ends(slide), ["prismatic", "base", between]);
    assert_eq!(ends(turn), ["revolute", between, "arm"]);
    assert_eq!(numbers(inside(slide, "origin"), "xyz"), [2.0, 0.0, 0.0]);
    assert!(!turn.children().any(|node| node.has_tag_name("origin")));
    assert_eq!(numbers(inside(turn, "axis"), "xyz"), [1.0, 0.0, 0.0]);
    assert_eq!(numbers(inside(slide, "limit"), "lower"), [-0.1]);
    assert!(numbers(inside(slide, "limit"), "upper")[0] > 1e5);
    assert_eq!(numbers(inside(turn, "limit"), "lower"), [-1.0]);
    assert_eq!(numbers(inside(turn, "limit"), "upper"), [2.0]);
    let inertial = inside(named(&model, "link", between), "inertial");
    assert_eq!(numbers(inside(inertial, "mass"), "value"), [0.006]);
    assert_eq!(numbers(inside(inertial, "inertia"), "ixx"), [0.005]);
}

#[test]
fn a_locked_freedom_keeps_a_range() {
    let locked = Freedom {
        limits: [Some(0.5); 2],
        ..freedom("locked")
    };
    let (text, _) = write(&pair(Held::Free(Pose::default()), vec![locked]));
    let model = roxmltree::Document::parse(&text).unwrap();
    let limit = inside(named(&model, "joint", "locked"), "limit");
    let [least, most] = ["lower", "upper"].map(|side| numbers(limit, side)[0]);
    assert!(least < most && most - least < 1e-5, "{least} {most}");
}

#[test]
fn a_ball_is_three_turns_about_the_axes() {
    let ball = Freedom {
        motion: Motion::Ball,
        ..freedom("ball")
    };
    let (text, _) = write(&pair(Held::Free(Pose::default()), vec![ball]));
    let model = roxmltree::Document::parse(&text).unwrap();
    let mut above = "base".to_owned();
    for (letter, axis) in [
        ("x", [1.0, 0.0, 0.0]),
        ("y", [0.0, 1.0, 0.0]),
        ("z", [0.0, 0.0, 1.0]),
    ] {
        let joint = named(&model, "joint", &format!("ball_{letter}"));
        let [kind, parent, child] = ends(joint);
        assert_eq!([kind, parent], ["continuous", above.as_str()]);
        assert_eq!(numbers(inside(joint, "axis"), "xyz"), axis);
        child.clone_into(&mut above);
    }
    assert_eq!(above, "arm");
}

#[test]
fn drives_state_an_effort_and_a_damping_or_are_reported() {
    let drive = Drive {
        position: 0.0,
        velocity: 0.0,
        stiffness: 0.0,
        damping: 3.0,
        limit: Some(40.0),
    };
    let driven = |drives| {
        let hinge = Freedom {
            drives,
            ..freedom("hinge")
        };
        write(&pair(Held::Free(Pose::default()), vec![hinge]))
    };
    let damper = Drive {
        limit: None,
        ..drive
    };
    let (text, losses) = driven(vec![damper]);
    let model = roxmltree::Document::parse(&text).unwrap();
    let hinge = named(&model, "joint", "hinge");
    assert_eq!(numbers(inside(hinge, "dynamics"), "damping"), [3.0]);
    assert!(
        !model
            .root_element()
            .children()
            .any(|node| node.has_tag_name("ros2_control")),
        "pure passive damper must not emit <ros2_control>"
    );
    assert_eq!(losses, codes(["link.free-omitted"]));
    let motor = Drive {
        velocity: 5.0,
        ..drive
    };
    let (motor_text, motor_losses) = driven(vec![motor]);
    assert!(!motor_text.contains("dynamics"));
    assert!(motor_text.contains("effort=\"40\""));
    assert_eq!(
        motor_losses,
        codes(["joint.drive-omitted", "link.free-omitted"])
    );
    let motor_model = roxmltree::Document::parse(&motor_text).unwrap();
    let motor_ctrl = inside(motor_model.root_element(), "ros2_control/joint");
    assert_eq!(motor_ctrl.attribute("name"), Some("hinge"));
    assert_eq!(
        inside(motor_ctrl, "command_interface").attribute("name"),
        Some("velocity")
    );
    // A damper with a greatest force is a clutch and gets no command interface.
    let (clutch_text, clutch_losses) = driven(vec![drive]);
    assert!(!clutch_text.contains("dynamics"));
    assert!(clutch_text.contains("effort=\"40\""));
    assert!(!clutch_text.contains("<ros2_control"));
    assert_eq!(
        clutch_losses,
        codes(["joint.drive-omitted", "link.free-omitted"])
    );
}

#[test]
fn a_follower_mimics_its_leader() {
    let mut robot = pair(Held::Free(Pose::default()), vec![freedom("leader")]);
    let second = hold(Some(1), [at(1.0), at(0.0)], vec![freedom("second")]);
    robot.links.push(link("hand", Held::By(second)));
    let follower = Follower {
        follower: (On::Link(2), 0),
        leader: (On::Link(1), 0),
        rate: -0.5,
        offset: 0.75,
    };
    robot.followers.push(follower);
    let (text, losses) = write(&robot);
    let model = roxmltree::Document::parse(&text).unwrap();
    let mimic = inside(named(&model, "joint", "second"), "mimic");
    assert_eq!(mimic.attribute("joint"), Some("leader"));
    assert_eq!(numbers(mimic, "multiplier"), [-0.5]);
    assert_eq!(numbers(mimic, "offset"), [0.75]);
    assert_eq!(losses, codes(["link.free-omitted"]));

    let closing = hold(Some(0), [at(1.0), at(0.0)], vec![freedom("closing")]);
    robot.loops.push((2, closing));
    robot.followers = vec![Follower {
        leader: (On::Loop(0), 0),
        ..follower
    }];
    let (text, losses) = write(&robot);
    assert!(!text.contains("mimic"));
    assert_eq!(
        losses,
        codes([
            "coupling.omitted",
            "joint.loop-omitted",
            "link.free-omitted"
        ])
    );
}

#[test]
fn a_freedom_mimics_another_freedom_of_the_same_joint() {
    let rate = 0.005 / std::f64::consts::TAU;
    let slide = Freedom {
        motion: Motion::Slide,
        at: 0.003,
        ..freedom("lead_slide")
    };
    let turn = Freedom {
        at: 0.4,
        ..freedom("lead_turn")
    };
    let offset = slide.at - rate * turn.at;
    let mut robot = pair(Held::Free(Pose::default()), vec![slide, turn]);
    robot.followers.push(Follower {
        follower: (On::Link(1), 0),
        leader: (On::Link(1), 1),
        rate,
        offset,
    });
    let (text, losses) = write(&robot);
    let model = roxmltree::Document::parse(&text).unwrap();
    let mimic = inside(named(&model, "joint", "lead_slide"), "mimic");
    assert_eq!(mimic.attribute("joint"), Some("lead_turn"));
    assert!((numbers(mimic, "multiplier")[0] - rate).abs() < 1e-12);
    assert!((numbers(mimic, "offset")[0] - offset).abs() < 1e-12);
    assert!(!losses.contains("coupling.omitted"), "{losses:?}");
}

#[test]
fn what_urdf_does_not_state_is_reported() {
    let moved = Freedom {
        at: 0.25,
        ..freedom("hinge")
    };
    let mut robot = pair(Held::Free(Pose::default()), vec![moved]);
    robot.gravity = 1.62;
    robot.links[0].shapes.push(Shape {
        form: Form::Ball(0.1),
        place: Pose::default(),
        color: None,
        shown: false,
        contact: Some(Contact {
            friction: Some(0.3),
        }),
    });
    let (text, losses) = write(&robot);
    let model = roxmltree::Document::parse(&text).unwrap();
    let ctrl_joint = inside(model.root_element(), "ros2_control/joint");
    assert_eq!(ctrl_joint.attribute("name"), Some("hinge"));
    let init = inside(state_interface(ctrl_joint, "position"), "param");
    assert_eq!(init.attribute("name"), Some("initial_value"));
    assert_eq!(init.text(), Some("0.25"));
    assert_eq!(
        losses,
        codes([
            "contact.friction-omitted",
            "link.free-omitted",
            "scene.gravity-omitted"
        ])
    );

    // Loop-closing joints are still omitted, so their start position is lost.
    let mut closing_freedom = freedom("closing");
    closing_freedom.at = 0.5;
    robot
        .loops
        .push((1, hold(Some(0), [at(1.0), at(0.0)], vec![closing_freedom])));
    let (_, loop_losses) = write(&robot);
    assert_eq!(
        loop_losses,
        codes([
            "contact.friction-omitted",
            "joint.loop-omitted",
            "joint.start-omitted",
            "link.free-omitted",
            "scene.gravity-omitted"
        ])
    );
}

#[test]
fn a_shape_is_seen_and_collides_as_the_document_states() {
    let mut robot = pair(Held::Free(Pose::default()), vec![freedom("hinge")]);
    let shape = Shape {
        form: Form::Capsule {
            radius: 0.1,
            length: 0.6,
        },
        place: at(0.5),
        color: Some([1.0, 0.5, 0.0, 1.0]),
        shown: true,
        contact: None,
    };
    let hidden = Shape {
        form: Form::Cuboid([1.0, 2.0, 3.0]),
        shown: false,
        contact: Some(Contact::default()),
        ..shape.clone()
    };
    robot.links[1].shapes = vec![shape, hidden];
    let (text, _) = write(&robot);
    let model = roxmltree::Document::parse(&text).unwrap();
    let arm = named(&model, "link", "arm");
    let seen = arm.children().filter(|node| node.has_tag_name("visual"));
    let mut seen: Vec<_> = seen
        .map(|visual| {
            assert_eq!(
                numbers(inside(visual, "material/color"), "rgba"),
                [1.0, 0.5, 0.0, 1.0]
            );
            let place = numbers(inside(visual, "origin"), "xyz");
            // The frame of the arm is 0.25 along it.
            assert_eq!(place[..2], [0.25, 0.0]);
            let form = inside(visual, "geometry").first_element_child().unwrap();
            assert_eq!(numbers(form, "radius"), [0.1]);
            (form.tag_name().name(), place[2])
        })
        .collect();
    seen.sort_by(|first, second| first.1.total_cmp(&second.1));
    assert_eq!(seen, [("sphere", -0.3), ("cylinder", 0.0), ("sphere", 0.3)]);
    let cuboid = inside(inside(arm, "collision"), "geometry/box");
    assert_eq!(numbers(cuboid, "size"), [1.0, 2.0, 3.0]);
}

fn mesh(name: &str) -> Mesh {
    Mesh {
        name: name.to_owned(),
        vertices: vec![[0.0, 0.0, 1.0], [2.0, 0.0, 1.0], [0.0, 3.0, 1.0]],
        triangles: vec![[0, 1, 2]],
    }
}

#[test]
fn each_mesh_has_a_file_of_its_own_on_any_file_system() {
    let long = "x".repeat(300);
    let mut names = vec!["Cup", "cup"];
    names.resize(200, &long);
    let robot = Robot {
        name: "Arm".to_owned(),
        meshes: names.into_iter().map(mesh).collect(),
        ..Robot::default()
    };
    let folder = |stem| files(&robot, Some(stem))[0].clone();
    assert_eq!(folder("left é-arm.v2"), "left é-arm.v2_meshes/cup.stl");
    assert_eq!(folder("a\u{1}b"), "a_b_meshes/cup.stl");
    assert!(folder(&"é".repeat(127)).len() < 255);
    let files = files(&robot, None);
    assert_eq!(files[..2], ["Arm_meshes/cup.stl", "Arm_meshes/cup_2.stl"]);
    assert!(files.iter().all(|file| file.len() < 255));
    assert_eq!(files.iter().collect::<BTreeSet<_>>().len(), files.len());
}

#[test]
fn a_mesh_file_states_each_triangle_with_its_normal() {
    let bytes = stl(&mesh("one")).unwrap();
    assert_eq!(bytes.len(), 84 + 50);
    assert_eq!(bytes[80..84], 1_u32.to_le_bytes());
    let values: Vec<_> = bytes[84..132]
        .chunks_exact(4)
        .map(|value| f32::from_le_bytes(value.try_into().unwrap()))
        .collect();
    let corners = [0.0, 0.0, 1.0, 2.0, 0.0, 1.0, 0.0, 3.0, 1.0];
    assert_eq!(values[..3], [0.0, 0.0, 1.0]);
    assert_eq!(values[3..], corners);
}

fn stl_triangle_count(bytes: &[u8]) -> u32 {
    let count = u32::from_le_bytes(bytes[80..84].try_into().unwrap());
    assert_eq!(bytes.len(), 84 + usize::try_from(count).unwrap() * 50);
    count
}

fn subdivided_box(name: &str, divs: usize, transform: impl Fn([f64; 3]) -> [f64; 3]) -> Mesh {
    let mut vertices = Vec::new();
    let mut triangles = Vec::new();
    let faces = [
        ([0.0, 0.0, 1.0], [1.0, 0.0, 0.0], [0.0, 1.0, 0.0]),
        ([0.0, 0.0, -1.0], [0.0, 1.0, 0.0], [1.0, 0.0, 0.0]),
        ([1.0, 0.0, 0.0], [0.0, 1.0, 0.0], [0.0, 0.0, 1.0]),
        ([-1.0, 0.0, 0.0], [0.0, 0.0, 1.0], [0.0, 1.0, 0.0]),
        ([0.0, 1.0, 0.0], [0.0, 0.0, 1.0], [1.0, 0.0, 0.0]),
        ([0.0, -1.0, 0.0], [1.0, 0.0, 0.0], [0.0, 0.0, 1.0]),
    ];
    let step = 1.0 / cadmpeg_core::convert::f64_from_index(divs).unwrap();
    for (normal, u_axis, v_axis) in faces {
        let base = u32::try_from(vertices.len()).unwrap();
        let stride = u32::try_from(divs + 1).unwrap();
        for iy in 0..=divs {
            let v = -0.5 + cadmpeg_core::convert::f64_from_index(iy).unwrap() * step;
            for ix in 0..=divs {
                let u = -0.5 + cadmpeg_core::convert::f64_from_index(ix).unwrap() * step;
                let p = [
                    0.5 * normal[0] + u * u_axis[0] + v * v_axis[0],
                    0.5 * normal[1] + u * u_axis[1] + v * v_axis[1],
                    0.5 * normal[2] + u * u_axis[2] + v * v_axis[2],
                ];
                let q = transform(p);
                vertices.push(q.map(|c| cadmpeg_core::convert::f32_from_f64(c).unwrap()));
            }
        }
        for iy in 0..divs {
            for ix in 0..divs {
                let iy = u32::try_from(iy).unwrap();
                let ix = u32::try_from(ix).unwrap();
                let a = base + iy * stride + ix;
                let b = a + 1;
                let c = a + stride;
                let d = c + 1;
                triangles.push([a, b, d]);
                triangles.push([a, d, c]);
            }
        }
    }
    Mesh {
        name: name.to_owned(),
        vertices,
        triangles,
    }
}

fn uv_sphere(name: &str, n: usize) -> Mesh {
    let mut vertices = Vec::with_capacity((n + 1) * n);
    let mut triangles = Vec::with_capacity(2 * n * (n - 1));
    let nf = cadmpeg_core::convert::f64_from_index(n).unwrap();
    for i in 0..=n {
        let a = std::f64::consts::PI * cadmpeg_core::convert::f64_from_index(i).unwrap() / nf;
        let (sa, ca) = a.sin_cos();
        for j in 0..n {
            let b =
                2.0 * std::f64::consts::PI * cadmpeg_core::convert::f64_from_index(j).unwrap() / nf;
            let (sb, cb) = b.sin_cos();
            let p = [sa * cb, sa * sb, ca];
            vertices.push(p.map(|c| cadmpeg_core::convert::f32_from_f64(c).unwrap()));
        }
    }
    let nu = u32::try_from(n).unwrap();
    for i in 0..n {
        let iu = u32::try_from(i).unwrap();
        for j in 0..n {
            let ju = u32::try_from(j).unwrap();
            let p = iu * nu + ju;
            let q = iu * nu + (ju + 1) % nu;
            if i > 0 {
                triangles.push([p, p + nu, q]);
            }
            if i + 1 < n {
                triangles.push([q, p + nu, q + nu]);
            }
        }
    }
    Mesh {
        name: name.to_owned(),
        vertices,
        triangles,
    }
}

fn assert_convex_hull_encloses(hull: &Mesh, original: &Mesh, tol: f64) {
    assert!(hull.triangles.len() >= 4);
    let mut signed_volume = 0.0;
    for &[ia, ib, ic] in &hull.triangles {
        let v0 = hull.vertices[usize::try_from(ia).unwrap()].map(f64::from);
        let v1 = hull.vertices[usize::try_from(ib).unwrap()].map(f64::from);
        let v2 = hull.vertices[usize::try_from(ic).unwrap()].map(f64::from);
        let ab = [v1[0] - v0[0], v1[1] - v0[1], v1[2] - v0[2]];
        let ac = [v2[0] - v0[0], v2[1] - v0[1], v2[2] - v0[2]];
        let normal = [
            ab[1] * ac[2] - ab[2] * ac[1],
            ab[2] * ac[0] - ab[0] * ac[2],
            ab[0] * ac[1] - ab[1] * ac[0],
        ];
        let len = (normal[0] * normal[0] + normal[1] * normal[1] + normal[2] * normal[2]).sqrt();
        assert!(len > 0.0, "degenerate hull triangle");
        let unit = [normal[0] / len, normal[1] / len, normal[2] / len];
        let offset = unit[0] * v0[0] + unit[1] * v0[1] + unit[2] * v0[2];
        for vertex in &original.vertices {
            let point = vertex.map(f64::from);
            let dist = unit[0] * point[0] + unit[1] * point[1] + unit[2] * point[2] - offset;
            assert!(dist <= tol, "vertex outside hull by {dist}");
        }
        signed_volume += (v0[0] * (v1[1] * v2[2] - v1[2] * v2[1])
            + v0[1] * (v1[2] * v2[0] - v1[0] * v2[2])
            + v0[2] * (v1[0] * v2[1] - v1[1] * v2[0]))
            / 6.0;
    }
    assert!(signed_volume > 0.0, "hull must be outward oriented");
}

#[test]
fn even_chunks_splits_above_limit_without_tiny_remainders() {
    let exact = even_chunks(200_000, MAX_STL_TRIANGLES);
    assert_eq!(exact.len(), 1);
    assert_eq!(exact[0], 0..200_000);
    assert_eq!(
        even_chunks(200_001, MAX_STL_TRIANGLES),
        [0..100_001, 100_001..200_001]
    );
    assert_eq!(
        even_chunks(217_140, MAX_STL_TRIANGLES),
        [0..108_570, 108_570..217_140]
    );
    assert_eq!(
        even_chunks(400_001, MAX_STL_TRIANGLES),
        [0..133_334, 133_334..266_668, 266_668..400_001]
    );
}

#[test]
fn convex_hull_reduces_subdivided_rotated_and_concave_meshes() {
    // 130x130 grid per face -> 202,800 triangles, exact hull is 12 triangles.
    let dense_box = subdivided_box("dense", 130, |p| p);
    assert_eq!(dense_box.triangles.len(), 202_800);
    let box_hull = convex_hull_within(&dense_box, MAX_STL_TRIANGLES).expect("box hull");
    assert_eq!(box_hull.triangles.len(), 12);
    assert_convex_hull_encloses(&box_hull, &dense_box, 1e-5);

    // Rotated and translated far from origin so f32 plane quantization is exercised.
    let (s, c) = (0.6_f64, 0.8_f64);
    let rotated = subdivided_box("rot", 30, |[x, y, z]| {
        let rx = c * x - s * y;
        let ry = s * x + c * y;
        let rz = c * z - s * ry;
        let ry2 = s * z + c * ry;
        [rx + 1000.0, ry2 - 500.0, rz + 250.0]
    });
    let rot_hull = convex_hull_within(&rotated, MAX_STL_TRIANGLES).expect("rotated hull");
    assert!(rot_hull.triangles.len() < 1_000);
    assert_convex_hull_encloses(&rot_hull, &rotated, 1e-3);

    // Concave mesh: cube with an interior pocket vertex.
    let mut concave = subdivided_box("concave", 2, |p| p);
    let inner_idx = u32::try_from(concave.vertices.len()).unwrap();
    concave.vertices.push([0.0, 0.0, 0.0]);
    concave.triangles.push([0, 1, inner_idx]);
    let concave_hull = convex_hull_within(&concave, MAX_STL_TRIANGLES).expect("concave hull");
    assert_eq!(concave_hull.triangles.len(), 12);
    assert_convex_hull_encloses(&concave_hull, &concave, 1e-5);

    // Moderate UV sphere produces a valid closed convex hull.
    let sphere = uv_sphere("sphere", 20);
    let sphere_hull = convex_hull_within(&sphere, MAX_STL_TRIANGLES).expect("sphere hull");
    assert_eq!(sphere_hull.triangles.len(), sphere.triangles.len());
    assert_convex_hull_encloses(&sphere_hull, &sphere, 1e-5);

    // Flat mesh has no 3D convex hull.
    assert!(convex_hull_within(&mesh("flat"), MAX_STL_TRIANGLES).is_none());
}

#[test]
fn mesh_at_stl_limit_keeps_single_file_and_no_extra_loss() {
    let mut exact = subdivided_box("exact", 130, |p| p);
    exact.triangles.truncate(MAX_STL_TRIANGLES);
    assert_eq!(exact.triangles.len(), MAX_STL_TRIANGLES);

    let mut robot = Robot {
        name: "limit".to_owned(),
        links: vec![link(
            "body",
            Held::By(hold(None, [Pose::default(); 2], vec![])),
        )],
        meshes: vec![exact],
        gravity: 9.81,
        ..Robot::default()
    };
    robot.links[0].shapes.push(Shape {
        form: Form::Mesh(0),
        place: Pose::default(),
        color: None,
        shown: true,
        contact: Some(Contact::default()),
    });

    let plan = plan_meshes(&robot, Some("limit"));
    assert_eq!(plan.companions.len(), 1);
    assert_eq!(plan.companions[0].0, "limit_meshes/exact.stl");
    assert_eq!(
        stl_triangle_count(&plan.companions[0].1.to_stl().unwrap()),
        200_000
    );
    assert!(plan.oversized.is_empty());

    let mut writer = Writer::new(&robot, &plan);
    writer.write();
    assert!(writer.losses().is_empty());
    let model = roxmltree::Document::parse(&writer.out).unwrap();
    let body = named(&model, "link", "body");
    assert_eq!(
        inside(body, "visual/geometry/mesh").attribute("filename"),
        Some("limit_meshes/exact.stl")
    );
    assert_eq!(
        inside(body, "collision/geometry/mesh").attribute("filename"),
        Some("limit_meshes/exact.stl")
    );
}

#[test]
fn oversized_visual_splits_and_collision_uses_convex_hull() {
    let dense = subdivided_box("block", 130, |p| p);
    assert_eq!(dense.triangles.len(), 202_800);

    let mut robot = Robot {
        name: "arm".to_owned(),
        links: vec![link(
            "body",
            Held::By(hold(None, [Pose::default(); 2], vec![])),
        )],
        meshes: vec![dense],
        gravity: 9.81,
        ..Robot::default()
    };
    robot.links[0].shapes.push(Shape {
        form: Form::Mesh(0),
        place: at(0.5),
        color: Some([0.2, 0.4, 0.6, 1.0]),
        shown: true,
        contact: Some(Contact::default()),
    });

    let plan = plan_meshes(&robot, Some("arm"));
    assert!(plan.oversized.is_empty());
    assert_eq!(plan.companions.len(), 3);

    let counts: Vec<(String, u32)> = plan
        .companions
        .iter()
        .map(|(file, payload)| (file.clone(), stl_triangle_count(&payload.to_stl().unwrap())))
        .collect();
    assert_eq!(
        counts,
        vec![
            ("arm_meshes/block_part1.stl".to_owned(), 101_400),
            ("arm_meshes/block_part2.stl".to_owned(), 101_400),
            ("arm_meshes/block_hull.stl".to_owned(), 12),
        ]
    );

    let mut writer = Writer::new(&robot, &plan);
    writer.write();
    assert!(writer.losses().is_empty());
    let model = roxmltree::Document::parse(&writer.out).unwrap();
    let body = named(&model, "link", "body");
    let visuals: Vec<_> = body
        .children()
        .filter(|node| node.has_tag_name("visual"))
        .collect();
    assert_eq!(visuals.len(), 2);
    for (visual, expected_file) in visuals
        .into_iter()
        .zip(["arm_meshes/block_part1.stl", "arm_meshes/block_part2.stl"])
    {
        assert_eq!(numbers(inside(visual, "origin"), "xyz"), [0.5, 0.0, 0.0]);
        assert_eq!(
            numbers(inside(visual, "material/color"), "rgba"),
            [0.2, 0.4, 0.6, 1.0]
        );
        assert_eq!(
            inside(visual, "geometry/mesh").attribute("filename"),
            Some(expected_file)
        );
    }
    let collision = inside(body, "collision");
    assert_eq!(numbers(inside(collision, "origin"), "xyz"), [0.5, 0.0, 0.0]);
    assert_eq!(
        inside(collision, "geometry/mesh").attribute("filename"),
        Some("arm_meshes/block_hull.stl")
    );
}

#[test]
fn oversized_visual_only_sphere_splits_without_loss() {
    let sphere = uv_sphere("ball", 330);
    assert_eq!(sphere.triangles.len(), 217_140);

    let mut robot = Robot {
        name: "sphere".to_owned(),
        links: vec![link(
            "body",
            Held::By(hold(None, [Pose::default(); 2], vec![])),
        )],
        meshes: vec![sphere],
        gravity: 9.81,
        ..Robot::default()
    };
    robot.links[0].shapes.push(Shape {
        form: Form::Mesh(0),
        place: Pose::default(),
        color: None,
        shown: true,
        contact: None,
    });

    let plan = plan_meshes(&robot, Some("sphere"));
    assert!(plan.oversized.is_empty());
    assert_eq!(plan.companions.len(), 2);
    for (file, payload) in &plan.companions {
        assert!(file.starts_with("sphere_meshes/ball_part"));
        assert_eq!(stl_triangle_count(&payload.to_stl().unwrap()), 108_570);
    }

    let mut writer = Writer::new(&robot, &plan);
    writer.write();
    assert!(writer.losses().is_empty());
}

#[test]
fn oversized_unreducible_collision_sphere_splits_visual_and_emits_loss() {
    let sphere = uv_sphere("ball", 330);
    assert_eq!(sphere.triangles.len(), 217_140);

    let mut robot = Robot {
        name: "sphere".to_owned(),
        links: vec![link(
            "body",
            Held::By(hold(None, [Pose::default(); 2], vec![])),
        )],
        meshes: vec![sphere],
        gravity: 9.81,
        ..Robot::default()
    };
    robot.links[0].shapes.push(Shape {
        form: Form::Mesh(0),
        place: Pose::default(),
        color: None,
        shown: true,
        contact: Some(Contact::default()),
    });

    let plan = plan_meshes(&robot, Some("sphere"));
    assert_eq!(plan.companions.len(), 3);
    assert_eq!(plan.companions[0].0, "sphere_meshes/ball_part1.stl");
    assert_eq!(
        stl_triangle_count(&plan.companions[0].1.to_stl().unwrap()),
        108_570
    );
    assert_eq!(plan.companions[1].0, "sphere_meshes/ball_part2.stl");
    assert_eq!(
        stl_triangle_count(&plan.companions[1].1.to_stl().unwrap()),
        108_570
    );
    assert_eq!(plan.companions[2].0, "sphere_meshes/ball.stl");
    assert_eq!(
        stl_triangle_count(&plan.companions[2].1.to_stl().unwrap()),
        217_140
    );

    let mut writer = Writer::new(&robot, &plan);
    writer.write();
    let losses = writer.losses();
    let expected = UrdfLossCode::MeshTooManyTriangles.note("").code;
    let found = losses
        .iter()
        .find(|loss| loss.code == expected)
        .expect("expected mesh.too-many-triangles loss");
    assert!(found.message.contains("ball"));
    assert!(found.message.contains("sphere_meshes/ball.stl"));
    assert!(found.message.contains("217140"));
    assert!(found.message.contains("200000"));
}

#[test]
fn derived_visual_and_hull_filenames_avoid_collisions_with_other_meshes() {
    let dense = subdivided_box("ball", 130, |p| p);
    let mut robot = Robot {
        name: "arm".to_owned(),
        links: vec![link(
            "body",
            Held::By(hold(None, [Pose::default(); 2], vec![])),
        )],
        meshes: vec![dense, mesh("ball_part1"), mesh("ball_hull")],
        gravity: 9.81,
        ..Robot::default()
    };
    for index in 0..3 {
        robot.links[0].shapes.push(Shape {
            form: Form::Mesh(index),
            place: Pose::default(),
            color: None,
            shown: true,
            contact: Some(Contact::default()),
        });
    }

    let plan = plan_meshes(&robot, Some("arm"));
    let names: Vec<String> = plan
        .companions
        .iter()
        .map(|(file, _)| file.clone())
        .collect();
    assert_eq!(names.len(), 5);
    assert!(names.contains(&"arm_meshes/ball_part1.stl".to_owned()));
    assert!(names.contains(&"arm_meshes/ball_hull.stl".to_owned()));
    let lower: BTreeSet<String> = names
        .iter()
        .map(String::as_str)
        .map(str::to_ascii_lowercase)
        .collect();
    assert_eq!(lower.len(), names.len());
    assert!(names.iter().all(|name| name.len() < 255));
}

fn ros2_control_joints<'a>(
    model: &'a roxmltree::Document<'_>,
) -> Option<(roxmltree::Node<'a, 'a>, Vec<roxmltree::Node<'a, 'a>>)> {
    let ctrl = model
        .root_element()
        .children()
        .find(|node| node.has_tag_name("ros2_control"))?;
    let joints = ctrl
        .children()
        .filter(|node| node.has_tag_name("joint"))
        .collect();
    Some((ctrl, joints))
}

fn state_interface<'a>(joint: roxmltree::Node<'a, 'a>, name: &str) -> roxmltree::Node<'a, 'a> {
    joint
        .children()
        .find(|node| node.has_tag_name("state_interface") && node.attribute("name") == Some(name))
        .unwrap_or_else(|| panic!("no state_interface {name}"))
}

#[test]
fn plain_mechanism_without_drives_or_start_positions_omits_ros2_control() {
    let robot = pair(Held::Free(Pose::default()), vec![freedom("hinge")]);
    let (text, losses) = write(&robot);
    assert!(!text.contains("ros2_control"));
    assert_eq!(losses, codes(["link.free-omitted"]));

    // Coordinates within AT_ZERO also omit <ros2_control>.
    let near_zero = Freedom {
        at: 1e-9,
        ..freedom("hinge")
    };
    let (near_text, near_losses) = write(&pair(Held::Free(Pose::default()), vec![near_zero]));
    assert_eq!(near_text, text);
    assert_eq!(near_losses, losses);
}

#[test]
fn four_bar_reproducer_writes_ros2_control_and_honest_losses() {
    let motor = Freedom {
        axis: [0.0, 1.0, 0.0],
        at: 0.3,
        drives: vec![Drive {
            position: 0.0,
            velocity: 0.0,
            stiffness: 50.0,
            damping: 2.0,
            limit: None,
        }],
        ..freedom("motor")
    };
    let j2 = Freedom {
        axis: [0.0, 1.0, 0.0],
        ..freedom("j2")
    };
    let connect = Freedom {
        motion: Motion::Ball,
        ..freedom("connect")
    };
    let j3 = Freedom {
        axis: [0.0, 1.0, 0.0],
        ..freedom("j3")
    };
    let robot = Robot {
        name: "four_bar".to_owned(),
        links: vec![
            link(
                "crank",
                Held::By(hold(None, [Pose::default(); 2], vec![motor])),
            ),
            link(
                "coupler",
                Held::By(hold(Some(0), [at(0.1), Pose::default()], vec![j2])),
            ),
            link(
                "rocker",
                Held::By(hold(Some(1), [at(0.1), Pose::default()], vec![connect])),
            ),
        ],
        loops: vec![(2, hold(None, [at(0.2), Pose::default()], vec![j3]))],
        gravity: 9.81,
        ..Robot::default()
    };

    let (text, loss_notes, loss_codes) = write_with_options(&robot, WriteOptions::default());
    let model = roxmltree::Document::parse(&text).unwrap();
    let (ctrl, joints) = ros2_control_joints(&model).expect("expected <ros2_control>");
    assert_eq!(ctrl.attribute("name"), Some("four_bar"));
    assert_eq!(ctrl.attribute("type"), Some("system"));
    assert_eq!(
        inside(ctrl, "hardware/plugin").text(),
        Some("mock_components/GenericSystem")
    );
    assert_eq!(joints.len(), 1);

    let motor_ctrl = joints[0];
    assert_eq!(motor_ctrl.attribute("name"), Some("motor"));
    let cmd = inside(motor_ctrl, "command_interface");
    assert_eq!(cmd.attribute("name"), Some("position"));
    assert!(
        !cmd.children().any(|node| node.is_element()),
        "unlimited continuous joint must emit self-closing command_interface"
    );

    let states: Vec<_> = motor_ctrl
        .children()
        .filter(|node| node.has_tag_name("state_interface"))
        .collect();
    assert_eq!(states.len(), 2);
    assert_eq!(states[0].attribute("name"), Some("position"));
    let init = inside(states[0], "param");
    assert_eq!(init.attribute("name"), Some("initial_value"));
    assert_eq!(init.text(), Some("0.3"));
    assert_eq!(states[1].attribute("name"), Some("velocity"));
    assert!(!states[1].children().any(|node| node.is_element()));

    assert!(
        !loss_codes.contains("joint.start-omitted"),
        "{loss_codes:?}"
    );
    assert!(loss_codes.contains("joint.loop-omitted"), "{loss_codes:?}");
    assert!(loss_codes.contains("joint.drive-omitted"), "{loss_codes:?}");

    let loop_note = loss_notes
        .iter()
        .find(|loss| loss.code.local_code() == "joint.loop-omitted")
        .unwrap();
    assert!(loop_note.message.contains("j3"));

    let drive_note = loss_notes
        .iter()
        .find(|loss| loss.code.local_code() == "joint.drive-omitted")
        .unwrap();
    assert!(drive_note.message.contains("motor"));
    assert!(drive_note.message.contains("ros2_control"));
    assert!(!drive_note.message.contains("freely"));
}

#[test]
fn ros2_control_position_limits_velocity_and_deduplication() {
    let limited = Freedom {
        limits: [Some(-1.25), Some(2.5)],
        drives: vec![
            Drive {
                position: 0.5,
                velocity: 0.0,
                stiffness: 40.0,
                damping: 1.0,
                limit: Some(15.0),
            },
            // Second position drive must deduplicate to one command_interface.
            Drive {
                position: 0.0,
                velocity: 0.0,
                stiffness: 10.0,
                damping: 0.0,
                limit: None,
            },
        ],
        ..freedom("shoulder")
    };
    let one_sided = Freedom {
        motion: Motion::Slide,
        limits: [Some(-0.2), None],
        drives: vec![Drive {
            position: 0.1,
            velocity: 2.0,
            stiffness: 20.0,
            damping: 4.0,
            limit: None,
        }],
        ..freedom("lift")
    };
    let wheel = Freedom {
        drives: vec![
            Drive {
                position: 0.0,
                velocity: 3.0,
                stiffness: 0.0,
                damping: 2.0,
                limit: None,
            },
            Drive {
                position: 0.0,
                velocity: 6.0,
                stiffness: 0.0,
                damping: 1.0,
                limit: None,
            },
        ],
        ..freedom("wheel")
    };
    let robot = Robot {
        name: "bot".to_owned(),
        links: vec![
            link("base", Held::By(hold(None, [Pose::default(); 2], vec![]))),
            link(
                "arm",
                Held::By(hold(Some(0), [at(1.0), Pose::default()], vec![limited])),
            ),
            link(
                "rail",
                Held::By(hold(Some(1), [at(0.5), Pose::default()], vec![one_sided])),
            ),
            link(
                "tire",
                Held::By(hold(Some(2), [at(0.2), Pose::default()], vec![wheel])),
            ),
        ],
        gravity: 9.81,
        ..Robot::default()
    };

    let (text, losses) = write(&robot);
    assert!(!losses.contains("joint.start-omitted"));
    let model = roxmltree::Document::parse(&text).unwrap();
    let (_, joints) = ros2_control_joints(&model).expect("expected <ros2_control>");
    assert_eq!(joints.len(), 3);

    // 1. shoulder: single deduplicated position command_interface with min & max.
    assert_eq!(joints[0].attribute("name"), Some("shoulder"));
    let shoulder_cmds: Vec<_> = joints[0]
        .children()
        .filter(|node| node.has_tag_name("command_interface"))
        .collect();
    assert_eq!(shoulder_cmds.len(), 1);
    assert_eq!(shoulder_cmds[0].attribute("name"), Some("position"));
    let params: Vec<_> = shoulder_cmds[0]
        .children()
        .filter(|node| node.has_tag_name("param"))
        .map(|node| (node.attribute("name"), node.text()))
        .collect();
    assert_eq!(
        params,
        vec![(Some("min"), Some("-1.25")), (Some("max"), Some("2.5"))]
    );
    let shoulder_states: Vec<_> = joints[0]
        .children()
        .filter(|node| node.has_tag_name("state_interface"))
        .collect();
    assert_eq!(shoulder_states.len(), 2);
    assert!(!shoulder_states[0].children().any(|node| node.is_element()));

    // 2. lift: one-sided position limit + velocity command interface.
    assert_eq!(joints[1].attribute("name"), Some("lift"));
    let lift_cmds: Vec<_> = joints[1]
        .children()
        .filter(|node| node.has_tag_name("command_interface"))
        .collect();
    assert_eq!(lift_cmds.len(), 2);
    assert_eq!(lift_cmds[0].attribute("name"), Some("position"));
    let lift_params: Vec<_> = lift_cmds[0]
        .children()
        .filter(|node| node.has_tag_name("param"))
        .map(|node| (node.attribute("name"), node.text()))
        .collect();
    assert_eq!(lift_params, vec![(Some("min"), Some("-0.2"))]);
    assert_eq!(lift_cmds[1].attribute("name"), Some("velocity"));

    // 3. wheel: single deduplicated velocity command_interface.
    assert_eq!(joints[2].attribute("name"), Some("wheel"));
    let wheel_cmds: Vec<_> = joints[2]
        .children()
        .filter(|node| node.has_tag_name("command_interface"))
        .collect();
    assert_eq!(wheel_cmds.len(), 1);
    assert_eq!(wheel_cmds[0].attribute("name"), Some("velocity"));
}

#[test]
fn driven_mimic_joint_has_no_command_interface_and_reports_drive_omitted() {
    let drive = Drive {
        position: 0.0,
        velocity: 0.0,
        stiffness: 30.0,
        damping: 1.0,
        limit: None,
    };

    // Case 1: mimic joint at zero with a drive -> no <ros2_control> entry at all.
    let mut robot = pair(Held::Free(Pose::default()), vec![freedom("leader")]);
    let mut follower_zero = freedom("follower");
    follower_zero.drives.push(drive);
    robot.links.push(link(
        "hand",
        Held::By(hold(
            Some(1),
            [at(1.0), Pose::default()],
            vec![follower_zero],
        )),
    ));
    robot.followers.push(Follower {
        follower: (On::Link(2), 0),
        leader: (On::Link(1), 0),
        rate: -1.0,
        offset: 0.0,
    });
    let (text, notes, loss_codes) = write_with_options(&robot, WriteOptions::default());
    assert!(!text.contains("ros2_control"));
    assert_eq!(
        loss_codes,
        codes(["joint.drive-omitted", "link.free-omitted"])
    );
    let drive_note = notes
        .iter()
        .find(|loss| loss.code.local_code() == "joint.drive-omitted")
        .unwrap();
    assert!(drive_note.message.contains("follower"));
    assert!(drive_note.message.contains("mimic"));

    // Case 2: mimic joint with non-zero start position AND a drive ->
    // gets state_interface with initial_value, ZERO command_interface,
    // reports joint.drive-omitted, does NOT report joint.start-omitted.
    let Held::By(ref mut hand_hold) = robot.links[2].held else {
        panic!("expected hand hold");
    };
    hand_hold.joint.freedoms[0].at = 0.4;
    let (text2, _, loss_codes2) = write_with_options(&robot, WriteOptions::default());
    let model2 = roxmltree::Document::parse(&text2).unwrap();
    let (_, joints2) = ros2_control_joints(&model2).expect("expected <ros2_control>");
    assert_eq!(joints2.len(), 1);
    assert_eq!(joints2[0].attribute("name"), Some("follower"));
    assert!(
        !joints2[0]
            .children()
            .any(|node| node.has_tag_name("command_interface")),
        "mimic joint must never have a command_interface"
    );
    let init = inside(state_interface(joints2[0], "position"), "param");
    assert_eq!(init.attribute("name"), Some("initial_value"));
    assert_eq!(init.text(), Some("0.4"));
    assert!(!loss_codes2.contains("joint.start-omitted"));
    assert!(loss_codes2.contains("joint.drive-omitted"));
}

#[test]
fn start_position_only_joints_emit_state_interfaces_for_revolute_and_prismatic() {
    let revolute = Freedom {
        limits: [Some(-1.0), Some(1.0)],
        at: -0.35,
        ..freedom("elbow")
    };
    let prismatic = Freedom {
        motion: Motion::Slide,
        at: 0.125,
        ..freedom("slider")
    };
    let robot = Robot {
        name: "pose_only".to_owned(),
        links: vec![
            link("base", Held::By(hold(None, [Pose::default(); 2], vec![]))),
            link(
                "arm",
                Held::By(hold(Some(0), [at(0.5), Pose::default()], vec![revolute])),
            ),
            link(
                "tip",
                Held::By(hold(Some(1), [at(0.5), Pose::default()], vec![prismatic])),
            ),
        ],
        gravity: 9.81,
        ..Robot::default()
    };

    let (text, losses) = write(&robot);
    assert!(losses.is_empty(), "{losses:?}");
    let model = roxmltree::Document::parse(&text).unwrap();
    let (_, joints) = ros2_control_joints(&model).expect("expected <ros2_control>");
    assert_eq!(joints.len(), 2);

    for (joint, expected_name, expected_init) in [
        (joints[0], "elbow", "-0.35"),
        (joints[1], "slider", "0.125"),
    ] {
        assert_eq!(joint.attribute("name"), Some(expected_name));
        assert!(!joint
            .children()
            .any(|node| node.has_tag_name("command_interface")));
        let states: Vec<_> = joint
            .children()
            .filter(|node| node.has_tag_name("state_interface"))
            .collect();
        assert_eq!(states.len(), 2);
        assert_eq!(states[0].attribute("name"), Some("position"));
        assert_eq!(inside(states[0], "param").text(), Some(expected_init));
        assert_eq!(states[1].attribute("name"), Some("velocity"));
    }
}

#[test]
fn ros2_control_supports_custom_hardware_plugin_and_escapes_xml() {
    let mut joint = freedom("arm&\"joint\"<1>");
    joint.at = 0.5;
    let mut robot = pair(Held::Free(Pose::default()), vec![joint]);
    robot.name = "bot&\"<test>'".to_owned();

    let (text, _, _) = write_with_options(
        &robot,
        WriteOptions {
            hardware_plugin: "gz_ros2_control/GazeboSimSystem<&>",
        },
    );
    let model = roxmltree::Document::parse(&text).expect("must be well-formed XML");
    let (ctrl, joints) = ros2_control_joints(&model).expect("expected <ros2_control>");
    assert_eq!(ctrl.attribute("name"), Some("bot&\"<test>'"));
    assert_eq!(
        inside(ctrl, "hardware/plugin").text(),
        Some("gz_ros2_control/GazeboSimSystem<&>")
    );
    assert_eq!(joints[0].attribute("name"), Some("arm&\"joint\"<1>"));

    // Blank hardware plugin falls back to the default mock plugin.
    let (fallback_text, _, _) = write_with_options(
        &robot,
        WriteOptions {
            hardware_plugin: "   ",
        },
    );
    let fallback_model = roxmltree::Document::parse(&fallback_text).unwrap();
    let (fallback_ctrl, _) = ros2_control_joints(&fallback_model).unwrap();
    assert_eq!(
        inside(fallback_ctrl, "hardware/plugin").text(),
        Some("mock_components/GenericSystem")
    );
}

#[test]
fn loop_joint_with_drive_and_start_position_omits_ros2_control_and_reports_losses() {
    let mut closing = freedom("loop_motor");
    closing.at = 0.6;
    closing.drives.push(Drive {
        position: 0.0,
        velocity: 0.0,
        stiffness: 25.0,
        damping: 1.0,
        limit: None,
    });
    let mut robot = pair(Held::Free(Pose::default()), vec![freedom("hinge")]);
    robot
        .loops
        .push((1, hold(Some(0), [at(1.0), Pose::default()], vec![closing])));

    let (text, _, loss_codes) = write_with_options(&robot, WriteOptions::default());
    assert!(!text.contains("ros2_control"));
    assert_eq!(
        loss_codes,
        codes([
            "joint.drive-omitted",
            "joint.loop-omitted",
            "joint.start-omitted",
            "link.free-omitted",
        ])
    );
}
