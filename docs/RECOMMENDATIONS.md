# VBA performance recommendations

A running record of performance advice checked against measurements, and of
what each result changes in the skill and the checker. Update it whenever a new
measurement or a review of a real code base confirms, refutes or adds a
recommendation.

Each entry has a status:

- **Measured**: timed on real Excel; the numbers and the run are below.
- **Correctness**: a trap that changes results or leaves Excel in a wrong
  state; there is nothing to time.
- **Estimate**: not measured yet; treat the figure as an order of magnitude.
- **Discarded**: checked and not worth recommending.

## Measurement runs

| Run | Host | Method | Raw output |
| --- | --- | --- | --- |
| 2026-11-29 | Excel 365 (16.0 build 20723), 64-bit, Windows desktop | `M_BookBench`: 1 warm-up and 5 timed runs per variant, order alternated, median; every variant checked to return the same result; no other Excel, no runner job, CPU 2% | [2026-11-29-results.txt](benchmarks/2026-11-29-results.txt) |

To repeat a run: import [`benchmarks/M_BookBench.bas`](benchmarks/M_BookBench.bas)
into an empty macro-enabled workbook, close every other Excel window, run
`BENCH_RunAll` and save the sheet it writes as a new results file. The figures
hold for that host and data size; record a new run rather than editing an old
one.

## What costs time

Ranked by cost over 100,000 calls or loop passes, from the 2026-11-29 run.

| # | Pattern | Cost per call or pass | Ratio | Over 100,000 | Status | Fix |
| --- | --- | --- | --- | --- | --- | --- |
| R1 | Large array passed `ByVal ... As Variant` (10,000 x 20) | 3.4 ms | 26,000x `ByRef` | **about 340 s** | Measured | Pass `ByRef` when the callee only reads it |
| R2 | `DoEvents` on every loop pass | 46 us | 1,700x no `DoEvents` | **about 4.6 s** | Measured | `If i Mod 1000 = 0 Then DoEvents`, or every 0.1 s by `Timer`: cost close to zero |
| R3 | `WorksheetFunction.Min` on three scalars in a loop | 2.2 us | 32x two `If` | about 0.2 s | Measured | Compare in VBA |
| R4 | Long `String` (100,000 chars) passed `ByVal` | 4.9 us | 100x `ByRef` | about 0.5 s | Measured | Pass `ByRef` when the callee only reads it |
| R5 | `ParamArray` helper (max of three) | 415 ns | 6x inline `If`; a typed two-argument function is 2.2x | about 0.04 s | Measured | Inline `If`, or a typed function with a fixed argument list |
| R6 | `Switch(...)` instead of `If`/`ElseIf` | 380 ns | 5.5x | about 0.04 s | Measured | `If`/`ElseIf` or `Select Case` |
| R7 | `For Each p In Array(...)` inside a large loop | 77 ns per element | 5x a typed array built once | about 0.08 s for 10 elements | Measured | Build a typed array once, loop with `For i` |
| R8 | Value read through `Property Get`, or a `Sub` call per pass | 45 ns | 5x a local variable | about 0.005 s | Measured | Matters only past millions of passes: copy to a local before the loop |

Not worth changing for speed (same run):

| Pattern | Result | Status |
| --- | --- | --- |
| `Static` or module-level variable against a local | 1.2x, about 3 ns | Measured |
| `GoSub` against a `Sub` call | `GoSub` is faster (15 ns against 55 ns), but harder to read: do not use it | Measured |
| `Integer` against `Long` counter | `Integer` 10% faster; use `Long` anyway, `Integer` overflows at 32,767 | Measured |
| `Variant` against typed counter and sum | `Variant` was not slower in a simple numeric loop; the test was unbalanced (the typed version converted `Long` to `Double` each pass), to be repeated | Measured, inconclusive |

The pattern behind the results: VBA time goes into copying large data, yielding
to Windows and calling into Excel. Variants, `Static`, call overhead and
`ParamArray` cost nanoseconds; they matter only in loops of millions.

## Correctness traps when optimizing

| Trap | Why it matters | Status |
| --- | --- | --- |
| `End` | Stops at once, skipping error handlers and cleanup: `Calculation`, `ScreenUpdating` and `EnableEvents` stay as the macro left them | Correctness |
| Typing an `Optional` parameter (`Optional x As Long = -1` instead of `Variant`) | `IsMissing(x)` is then always `False`, and a caller passing the default value can no longer be told apart | Correctness |
| `And` / `Or` do not short-circuit | `If i <= UBound(a) And a(i) > 0` still evaluates `a(i)` and raises "subscript out of range"; use nested `If` | Correctness |
| `IIf`, `Choose`, `Switch` evaluate every argument | Every branch runs, side effects and errors included (`Switch(y = 0, 0, True, x / y)` divides by zero) | Correctness |
| `Dim` inside a loop | Does not reset the variable on each pass; removing an explicit `x = 0` in the loop changes the result | Correctness |
| Copying a `Static` or field to a local for a hot loop | Write it back after the loop and on the error path, or the update is lost | Correctness |
| `And` / `Or` / `Xor` on non-integers | Operands are rounded to `Long` first: `-0.4 Or 1` is not negative; values beyond about 2.1e9 overflow | Correctness |
| `Debug.Assert False` left in code | VBA always runs in the IDE: it stops the user's macro | Correctness |

## Discarded advice

From a review of VB6-era tips (Francesco Balena, *I trucchi di Visual Basic 6*,
chapter 1). They are either negligible in VBA, do not apply to VBA, or carry a
risk larger than the gain.

| Advice | Reason |
| --- | --- |
| Typed literal constants (`1#`, `Const ONE As Double = 1`) | Not measured; expected within noise in p-code |
| Removing explicit initialisation of locals | Nanoseconds per call; conflicts with the house style's INITIALIZE section |
| Removing the `ExitProc` label and `Resume ExitProc` | The exit block is where Excel state is restored |
| Calling a function as a `Sub` to ignore its result | Saves one assignment |
| `#Const DebugMode` for interpreted against compiled | VBA has no compiled mode; the useful switches are `#If VBA7` / `#If Win64` |
| `Choose` to fill an array | Runs once; `Split` is clearer if compactness matters (zero-based) |
| Bitwise sign tests (`(x Xor y) >= 0`) | Nanoseconds; wrong on non-integers (see above) |
| Comparing UDTs through `CopyMemory` into strings | Slower for small UDTs; padding bytes and `-0` give false "different"; a wrong byte count crashes Excel |

## Field evidence

| Date | Scope | Result |
| --- | --- | --- |
| 2026-11-29 | R1 in 18 public VBA repositories, text scan | 148 `ByVal` Variant parameters indexed as arrays; one real cost: K-CVA `CORE_BACVA.FindID` receives a whole table `ByVal` and is called inside loops. Most hits are 2-3 element tuples or rows read once. A lookup helper of the same kind in K-SACCR (`CheckEconomicTrades`) is already `ByRef`. |

## Changes to the skill and the checker

| Change | From | Where |
| --- | --- | --- |
| `PERF025`: `ByVal` Variant indexed as an array; HIGH when called in a loop and walked or indexed in 2-D, LOW otherwise | R1, field evidence | #11 |
| Lower the severity of in-loop findings in small fixed loops, unless nested in a large loop | R7 | #11 |
| `Application.Run` target must be a `Public Sub` | | #13 |
| `PERF009` to HIGH; no finding for `DoEvents` under a multi-line `If ... Mod` block or `If GetInputState() Then`; mention the `Timer` variant in the hint | R2 | v1.1.0, no issue yet |
| `PERF007` to cover `WorksheetFunction.*` in a loop (MEDIUM) | R3 | v1.1.0, no issue yet |
| `PERF018` to cover `Choose` and `Switch` | R6, traps | v1.1.0, no issue yet |
| New rule: `End` in a procedure that turns Excel state off | traps | v1.1.0, no issue yet |
| New rule: module without `Option Explicit`; `PERF014` to cover untyped parameters and `Function` results, and to honour `DefXxx` | | v1.1.0, no issue yet |
| `patterns.md` B6: the measured figures for R1, R4, R5, R8 | R1-R8 | #11 for R1; the rest in v1.1.0 |
| `SKILL.md` step 5: the `Optional` and `And`/`Or` traps | traps | v1.1.0, no issue yet |

## History

- 2026-11-29: first version, from the review of chapter 1 of the VB6 tips
  book, the 2026-11-29 run and the `ByVal` scan of 18 public repositories.
