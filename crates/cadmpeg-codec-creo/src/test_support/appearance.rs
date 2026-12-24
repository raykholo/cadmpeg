// SPDX-License-Identifier: Apache-2.0
//! Synthetic color and element-color tables of `NeuPrtSld`.

/// The channel tokens of the color (0.85, 0.55, 0.55).
pub(crate) const RED: &[u8] = b"\x29\xeb\x33\x29\xe1\x99\xe4";
/// The channel tokens of the color (0, 0.25, 1).
pub(crate) const BLUE: &[u8] = b"\x18\x0d\x0f";
/// The channel tokens of a black that constants state.
pub(crate) const CONSTANT_BLACK: &[u8] = b"\x18\xe5";

/// A `color_tab` array of opaque rows with the channel tokens `colors`.
pub(crate) fn color_table(colors: &[&[u8]]) -> Vec<u8> {
    let mut table = b"\xe0\x00color_tab\0\xf8".to_vec();
    table.push(u8::try_from(colors.len()).expect("few rows"));
    table.extend_from_slice(b"\xf7\x0a\xfb");
    for (index, color) in colors.iter().enumerate() {
        match index {
            0 => {
                table.extend_from_slice(b"\xe2\xe0\x02color_rgb\0\xf8\x03");
                table.extend_from_slice(color);
                table.extend_from_slice(b"\xe0\x02ambient\0\x29\xe1\x99");
                table.extend_from_slice(b"\xe0\x02diffuse\0\x29\xeb\x33");
                table.extend_from_slice(b"\xe0\x02specular\0\x29\xd3\x33");
                table.extend_from_slice(b"\xe0\x02spec_coef\0\x29\xd6\x66");
                table.extend_from_slice(b"\xe0\x02transmission\0\x18");
                table.extend_from_slice(b"\xe0\x02highlight\0\xf8\x03\x0f\xe5");
                table.extend_from_slice(b"\xe0\x02reflection\0\x29\xa9\x99");
                table.extend_from_slice(b"\xe0\x00bump\0\xe1\xe0\x00decal\0\xe1");
                table.extend_from_slice(b"\xe0\x00texture\0\xe1");
            }
            _ => {
                if index == 1 {
                    table.extend_from_slice(b"\xf1\xf7\x0a");
                }
                table.push(0xe2);
                table.extend_from_slice(color);
                table.extend_from_slice(b"\x29\xe1\x99\x29\xeb\x33\x29\xd3\x33\x29\xd6\x66");
                table.extend_from_slice(b"\x18\x0f\xe5\x29\xa9\x99\xe1\xe1\xe1");
            }
        }
    }
    table
}

/// An `element_colors` array of elements and their two index tokens.
pub(crate) fn element_colors(elements: &[(u16, &[u8; 2])]) -> Vec<u8> {
    let mut table = b"\xe0\x00element_colors\0\xf2\xf8".to_vec();
    table.push(u8::try_from(elements.len()).expect("few rows"));
    table.extend_from_slice(b"\xf7\x16\xfb");
    for (index, (element, colors)) in elements.iter().enumerate() {
        let id = if *element < 0x80 {
            vec![u8::try_from(*element).expect("one byte")]
        } else {
            assert!(*element <= 0x3fff);
            (*element | 0x8000).to_be_bytes().to_vec()
        };
        if index == 0 {
            table.extend_from_slice(b"\xe2\xe0\x01element_id\0");
            table.extend_from_slice(&id);
            table.extend_from_slice(b"\xe0\x01color_inds\0\xf8\x02");
            table.extend_from_slice(*colors);
            table.extend_from_slice(b"\xe0\x00surf_pl\0\xf8\x02\xf7\x19\xfb\xe2");
            table.extend_from_slice(b"\xe0\x00surfprop_ptr\0\xe1\xf1\xf7\x19\xe2\xe1");
        } else {
            table.extend_from_slice(b"\xf3\xf7\x16\xe2");
            table.extend_from_slice(&id);
            table.extend_from_slice(*colors);
            table.extend_from_slice(b"\xf8\x02\xf7\x19\xfb\xe2\xf7\x1a\xe1\xf1\xf7\x19\xe2\xe1");
        }
    }
    table
}
