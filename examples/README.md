# Examples

Only small, synthetic and redistributable examples.

- `modules/EX_DecayExample.bas` — fits the decay model, applies the `REG-1` overlay, scores the test window and runs the censoring sensitivity through `IRRBB_Decay` only, on the synthetic series of the template's `DecayExample` sheet (#36): the `DEC-E2E-01` series with the censored last balances of `DEC-CENS-01`. The **Run decay example** button of the development workbook runs it (`RunDecayExample`). It reaches the sheet only through the `DecayExample_*` names of the [workbook contract](../docs/WORKBOOK_CONTRACT.md#names), marks the run `RUNNING` and withdraws the previous results before it starts, writes values only, and ends `COMPLETE - DECAY EXAMPLE RUN` or `FAILED` with the primary and cleanup error. Its outputs equal the expected values of `DEC-E2E-01` and `DEC-CENS-01`; change a setting and they no longer will.

Each future example will identify its model version, input conventions, expected outputs and how to reproduce them using supported APIs.
