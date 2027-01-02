// SPDX-License-Identifier: Apache-2.0
//! ROS 2 `<ros2_control>` export for driven URDF joints and non-zero start
//! positions.

use std::fmt::Write as _;

use cadmpeg_core::xml::{push_xml, XmlPlace};
use cadmpeg_mechanism::robot::{Drive, Freedom};

/// Default `<ros2_control>` hardware plugin, matching ROS 2's
/// `mock_components` mock hardware so exported URDF files load into a
/// controller manager without hand edits.
pub(super) const DEFAULT_HARDWARE_PLUGIN: &str = "mock_components/GenericSystem";

/// Fallback `<ros2_control name="...">` when the robot name is empty.
const DEFAULT_SYSTEM_NAME: &str = "robot";

/// Adds formatted text; writing to a `String` does not fail.
macro_rules! put {
    ($out:expr, $($arg:tt)*) => {
        if write!($out, $($arg)*).is_err() {
            debug_assert!(false, "a string takes text");
        }
    };
}

/// Command interface declared for a driven non-mimic joint in `<ros2_control>`.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(super) enum CommandInterface {
    /// Position command interface with optional finite `[min, max]` limits.
    Position { min: Option<f64>, max: Option<f64> },
    /// Velocity command interface.
    Velocity,
}

/// One emitted tree joint recorded for `<ros2_control>`.
#[derive(Debug, Clone)]
pub(super) struct ControlJoint<'r> {
    pub(super) name: &'r str,
    pub(super) commands: Vec<CommandInterface>,
    pub(super) initial_position: Option<f64>,
}

/// Drive classification for one emitted tree joint.
#[derive(Debug, Clone)]
pub(super) struct DrivePlan {
    /// Total passive viscous damping written to `<dynamics damping="..."/>`.
    pub(super) passive_damping: f64,
    /// Deduplicated `<ros2_control>` command interfaces (always empty for mimic
    /// joints).
    pub(super) commands: Vec<CommandInterface>,
    /// True when a mimic joint carried a non-damper drive, which
    /// `<ros2_control>` forbids.
    pub(super) mimic_drive_omitted: bool,
    /// True when a non-mimic joint carried a non-damper drive that could not
    /// be expressed as a `<ros2_control>` command interface (such as a
    /// force-limited passive damper / clutch).
    pub(super) drive_omitted: bool,
    /// True when `<ros2_control>` declared command interface(s) for the joint
    /// while omitting drive stiffness, damping, or target setpoints that
    /// belong in controller configuration.
    pub(super) gains_omitted: bool,
}

/// Pure passive viscous damping with no force limit, which URDF `<dynamics>`
/// states directly.
pub(super) fn is_urdf_damper(drive: &Drive) -> bool {
    drive.stiffness == 0.0 && drive.velocity == 0.0 && drive.limit.is_none()
}

/// Whether `freedom` carries any drive with non-zero gain or force limit.
pub(super) fn has_any_drive(freedom: &Freedom) -> bool {
    freedom
        .drives
        .iter()
        .any(|drive| drive.stiffness > 0.0 || drive.damping > 0.0 || drive.limit.is_some())
}

/// Classifies every [`Drive`] on an emitted tree joint into URDF `<dynamics>`,
/// `<ros2_control>` command interfaces, and honest loss flags.
pub(super) fn plan_drives(freedom: &Freedom, is_mimic: bool) -> DrivePlan {
    let mut passive_damping = 0.0;
    let mut has_non_damper = false;
    let mut has_position = false;
    let mut has_velocity = false;
    let mut has_gains_or_target = false;

    for drive in &freedom.drives {
        if is_urdf_damper(drive) {
            passive_damping += drive.damping;
            continue;
        }
        has_non_damper = true;
        if drive.stiffness > 0.0 {
            has_position = true;
            has_gains_or_target = true;
        }
        if drive.damping > 0.0 && drive.velocity != 0.0 {
            has_velocity = true;
            has_gains_or_target = true;
        }
        if drive.damping > 0.0 || drive.position != 0.0 || drive.velocity != 0.0 {
            has_gains_or_target = true;
        }
    }

    if !has_non_damper {
        return DrivePlan {
            passive_damping,
            commands: Vec::new(),
            mimic_drive_omitted: false,
            drive_omitted: false,
            gains_omitted: false,
        };
    }

    if is_mimic {
        // A joint with `<mimic>` must have no command interface in
        // `<ros2_control>`.
        return DrivePlan {
            passive_damping,
            commands: Vec::new(),
            mimic_drive_omitted: true,
            drive_omitted: false,
            gains_omitted: false,
        };
    }

    let mut commands = Vec::new();
    if has_position {
        let [min, max] = finite_limits(freedom.limits);
        commands.push(CommandInterface::Position { min, max });
    }
    if has_velocity {
        commands.push(CommandInterface::Velocity);
    }

    let gains_omitted = !commands.is_empty() && has_gains_or_target;
    let drive_omitted = commands.is_empty();

    DrivePlan {
        passive_damping,
        commands,
        mimic_drive_omitted: false,
        drive_omitted,
        gains_omitted,
    }
}

fn finite_limits(limits: [Option<f64>; 2]) -> [Option<f64>; 2] {
    let [min, max] = limits.map(|bound| bound.filter(|value| value.is_finite()).map(|v| v + 0.0));
    if let (Some(lo), Some(hi)) = (min, max) {
        if lo > hi {
            return [None, None];
        }
    }
    [min, max]
}

/// Appends a `<ros2_control>` block to `out` when `joints` is non-empty.
///
/// Emits nothing when `joints` is empty so models with no active drives and no
/// non-zero start positions stay byte-identical.
pub(super) fn write_block(
    out: &mut String,
    robot_name: &str,
    hardware_plugin: &str,
    joints: &[ControlJoint<'_>],
) -> bool {
    if joints.is_empty() {
        return false;
    }

    let mut dropped = false;
    let system_name = if robot_name.trim().is_empty() {
        DEFAULT_SYSTEM_NAME
    } else {
        robot_name
    };
    let plugin = if hardware_plugin.trim().is_empty() {
        DEFAULT_HARDWARE_PLUGIN
    } else {
        hardware_plugin
    };

    out.push_str("  <ros2_control name=\"");
    dropped |= push_xml(out, system_name, XmlPlace::Attribute);
    out.push_str("\" type=\"system\">\n    <hardware>\n      <plugin>");
    dropped |= push_xml(out, plugin, XmlPlace::Content);
    out.push_str("</plugin>\n    </hardware>\n");

    for joint in joints {
        out.push_str("    <joint name=\"");
        dropped |= push_xml(out, joint.name, XmlPlace::Attribute);
        out.push_str("\">\n");
        for command in &joint.commands {
            write_command_interface(out, *command);
        }
        write_state_interfaces(out, joint.initial_position);
        out.push_str("    </joint>\n");
    }

    out.push_str("  </ros2_control>\n");
    dropped
}

fn write_command_interface(out: &mut String, command: CommandInterface) {
    match command {
        CommandInterface::Position {
            min: None,
            max: None,
        } => {
            out.push_str("      <command_interface name=\"position\"/>\n");
        }
        CommandInterface::Position { min, max } => {
            out.push_str("      <command_interface name=\"position\">\n");
            if let Some(lo) = min {
                put!(out, "        <param name=\"min\">{}</param>\n", lo + 0.0);
            }
            if let Some(hi) = max {
                put!(out, "        <param name=\"max\">{}</param>\n", hi + 0.0);
            }
            out.push_str("      </command_interface>\n");
        }
        CommandInterface::Velocity => {
            out.push_str("      <command_interface name=\"velocity\"/>\n");
        }
    }
}

fn write_state_interfaces(out: &mut String, initial_position: Option<f64>) {
    match initial_position {
        Some(value) => {
            out.push_str("      <state_interface name=\"position\">\n");
            put!(
                out,
                "        <param name=\"initial_value\">{}</param>\n",
                value + 0.0
            );
            out.push_str("      </state_interface>\n");
        }
        None => {
            out.push_str("      <state_interface name=\"position\"/>\n");
        }
    }
    out.push_str("      <state_interface name=\"velocity\"/>\n");
}
