// SPDX-License-Identifier: Apache-2.0

use crate::design::decode::operands::face_operand_frames::with_recipes_between;
use crate::ids::native_stream;
use crate::records::recipes::{ConstructionRecipe, ConstructionRecipeKind};

/// `count` recipes of two streams, not in the order of their offsets, of which
/// some start at one offset.
fn recipes(count: u32) -> Vec<ConstructionRecipe> {
    (0..count)
        .map(|index| ConstructionRecipe {
            id: format!(
                "f3d:Design{}/BulkStream.dat:construction-recipe#{index}",
                index % 2
            ),
            byte_offset: u64::from(index * 7 % 11) * 10,
            kind: if index % 3 == 0 {
                ConstructionRecipeKind::Edge
            } else {
                ConstructionRecipeKind::Vertex
            },
            design: None,
            recipe_index: index,
            record_index: None,
        })
        .collect()
}

#[test]
fn the_recipes_between_two_offsets_equal_a_scan_of_all_recipes() {
    for count in [0, 9, 60] {
        let recipes = recipes(count);
        for stream in ["f3d:Design0/BulkStream.dat", "f3d:Design1/BulkStream.dat"] {
            for (after, before) in [(0, 1_000), (20, 60), (25, 61), (50, 50), (60, 20)] {
                let mut scanned = recipes
                    .iter()
                    .filter(|recipe| {
                        recipe.byte_offset > after
                            && recipe.byte_offset < before
                            && native_stream(&recipe.id) == Some(stream)
                    })
                    .map(|recipe| (recipe.byte_offset, recipe.recipe_index))
                    .collect::<Vec<_>>();
                scanned.sort_unstable();
                let read = with_recipes_between(&recipes, stream, (after, before), |between| {
                    Some(
                        between
                            .map(|recipe| (recipe.byte_offset, recipe.recipe_index))
                            .collect::<Vec<_>>(),
                    )
                });
                assert_eq!(read.unwrap_or_default(), scanned);
            }
        }
    }
}
