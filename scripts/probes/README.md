# SolidWorks shell-edge probe

`sldprt_shell_edges.py` extends the decoded shell-use census with source
ownership witnesses. It prints aggregate counts only. It accepts a CAD file
folder through `--inputs`, a compiled CLI through `--binary`, and a writable
scratch folder through `--scratch`. Each CLI call has a 120-second limit.
At most four files run at the same time.

The optional `--graph-helper` selects the `cadmpeg-parasolid` example
`shell_edge_graph`. Build that example from the same revision as the CLI.
It reads an inflated primary XT stream from stdin. Its JSON contains source
identities and must stay inside the measurement job. The Python probe consumes
that JSON in memory. Do not publish helper output from restricted inputs.

The probe reports decoded face, edge, and coedge totals for all readable parts
and for affected parts. Use the same command with each revision to compare
counts. It reads the nested loss-code value. No affected part, a failed report,
or a probe exception makes the run fail.

Source classification requires one complete primary graph from the retained
active partition. Raw streams and the single-member compound wrapper are
supported. Other wrappers, ambiguous graph selection, and missing helper
output remain unread. An absent source witness does not prove that the BODY
or partner FIN is absent. The projected body kind is counted separately from
the stored BODY type. A closed endpoint pair does not prove degeneration.
A null source curve is a separate witness. Duplicate endpoint pairs are
candidates only; they do not establish curve coincidence or a partner edge.

Partner categories distinguish null or unresolved FINs, FINs on another EDGE,
FINs with no LOOP, unresolved faces, faces absent from projection, faces with
multiple projections, other shells or regions, and a missing use in the same
shell. These are witnesses, not permission to repair topology. Delta replay,
split-face identity mapping, geometric degeneration, and coincident curves
need further evidence before a reader change. No partner is synthesized.

Run the synthetic probe checks with:

```sh
PYTHONDONTWRITEBYTECODE=1 python3 -m unittest discover -s scripts/probes -p 'test_sldprt_shell_edges.py'
```
