# Office regression scenarios

[cases.csv](cases.csv) lists 312 workflows in 39 groups. Each ID is stable across
test renames. The Chinese action and expected result describe the full acceptance
check. The `Smoke` column marks the 20 workflows to check first.

| Check | How to verify |
| --- | --- |
| Tagged | Run the Catch2 tag in each listed source's test binary, then check any remaining steps in the workflow. |
| Related | Run the named existing test for the shared behavior. Exercise the rest of the workflow separately. |
| Manual | Follow the action and record the result in the target environment. |

The catalog tracks scenarios. Several IDs can share a test, and one ID can involve
multiple binaries. A passing assertion only covers the behavior it exercises.
For example, `O04-08` checks the generated PPTX theme in code. Opening and
inspecting all three formats in an independent application is a separate check.

## Running tests

Follow the [build instructions](../../README.md#build--test) from the repository root.
Source paths in the catalog are relative to `tests/`.

| Source | Catch2 executable |
| --- | --- |
| `compat/` | `huxerui_office_compat_tests` |
| `events_test.cpp`, `clear_office_test.cpp`, `scenarios/file_actions.cpp` | `huxerui_office_event_tests` |
| Other test sources | `huxerui_office_tests` |

```sh
build/huxerui_office_tests "[X03-05]"
build/huxerui_office_event_tests "[A09-02]"
build/huxerui_office_compat_tests "[O04-01]"
ctest --test-dir build --output-on-failure
```

Use `[scenario]` to run all tagged cases in one binary. The full CTest run
also includes the related cases. The event target requires `HuxerUI::testing`.
Provider tests inside `#ifdef OFFICE_TEST_FILE_PROVIDER` use the source SDK's
`src/io/file_internal.h` to create writable and failing file references.
These tests are omitted when that header is unavailable.

## Manual checks

Use disposable copies in separate directories for overwrite, recovery and
interruption tests. Record the ID, revision, OS, application version and
observed result. For layout comparisons keep paper size, scale and fonts
constant. For performance comparisons record the workload, timings and peak
memory on the same machine. Use installed packages for file associations and
real platform services for picker, IME and print-dialog behavior.
