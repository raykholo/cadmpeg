### XX-TBD. Linear pattern seed-only and skipped instances

**Question.** Which fields of `moLPattern_c` identify seed-only propagation and skipped instance indices?

**Known.** A linear pattern stores a seed list, two count display objects, two spacing display objects, and direction references with axis tails. The direction suffix contains Boolean-shaped words and zero runs. These words do not establish the seed-only control or the skipped-instance roster.

**Need.** Save a two-direction linear pattern with each seed-only control changed independently. Save the same pattern with one skipped instance in each direction and with two skipped instances. Compare the pattern records while holding the seeds, directions, counts, and spacing constant.
