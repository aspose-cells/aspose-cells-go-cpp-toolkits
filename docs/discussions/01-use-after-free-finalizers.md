# Debugging a use-after-free caused by GC finalizers in a CGo binding

**Suggested title:** Debugging a use-after-free caused by GC finalizers in a
CGo binding
**Suggested category:** Show and tell

---

## The symptom

We maintain a Go toolkit over a proprietary C++ spreadsheet engine, reached
through a CGo binding. Every generated wrapper in the binding installs
`runtime.SetFinalizer(obj, DeleteX)` — and `DeleteX` calls straight into the
engine.

What that produced in our test suite:

- two goroutines loading workbooks concurrently **wedged the engine outright**
  (four goroutines loading in a loop hung on every run);
- a load that overlapped a finalizer freeing an unrelated object **died with an
  access violation inside the load path** — 4 of 15 full test runs;
- and the class of failure that cost us the most time: **intermittent, silent
  data corruption** instead of a crash.

## The mechanism

Every binding call that returns a handle — a worksheet, a cell, a chart, a
style — hands back a small Go struct wrapping an `unsafe.Pointer`, with a
finalizer attached. When the Go value becomes unreachable, the finalizer
goroutine runs `Delete_Worksheet` / `Delete_Cell` / … — and those are **not
no-ops, they destructively free the native object**.

That is correct only if the Go wrapper is the *only* owner. In a toolkit it is
not: the wrapper is a temporary view of an object the *workbook* owns. A fast
path like

```go
cells, _ := ws.GetCells()   // wrapper dropped after the call
cell, _ := cells.Get_Int_Int(0, 0)
```

leaves the `Cells` wrapper unreachable. The next GC cycle frees native memory
the engine still points at. Every subsequent engine call walks a freed object.

We measured the rate with a probe that creates and drops handles in a loop:

| handle dropped in a loop | result |
| --- | --- |
| `Delete_Worksheet` | faults the engine within 20,000 iterations |
| `Delete_Cell` | faults within 20,000 iterations |
| `Delete_Charts` | faults within 20,000 iterations |
| same probe, finalizers disarmed | 5 of 5 passes clean (was 1 of 5) |

## The fixes, in the order we adopted them

1. **Disarm engine-owned handles.** Every derived handle now passes through one
   wrapper that clears the finalizer before it is handed out:

   ```go
   // internal/aspose/engine
   func Derive[T any](obj T, err error) (T, error) {
       if err == nil { disarmValue(obj) }
       return obj, err
   }
   ```

   `DerivePtr` is the reflection-free variant for hot loops. This one change
   turned the probe from "1 pass in 5" into "5 in 5".

2. **Own workbooks explicitly, exactly once.** A workbook the toolkit creates
   or opens is disarmed at creation and freed by `CloseWorkbook`, never by the
   GC. Double release was its own bug: 2 of 30 full runs crashed in a `Save`
   two test files downstream, because the second `DeleteWorkbook` hands the
   allocator a null pointer and the damage surfaces much later. The rule in the
   doc comment: *losing a workbook costs only memory — when in doubt, leak
   rather than guess at a second release.*

3. **Free what we create, deterministically, under our lock.** Option objects
   (`XmlLoadOptions`, `JsonLayoutOptions`, `ImageOrPrintOptions`, per-cell
   `Object` boxes) are created by the toolkit, so their finalizers are *safe*
   in principle — but they run on the finalizer goroutine, without our engine
   lock, at an arbitrary time. They are now deleted with `defer DeleteX()`
   immediately after use, while the lock is held.

4. **Two traps worth naming.** A `Disarm` without a matching `Delete` is a
   guaranteed leak — `XmlLoadOptions` leaked on every XML load for exactly this
   reason. And `ToLoadOptions()` returns an *alias* (`parentClass.ptr =
   instance.ptr`): passing it to `DeleteLoadOptions` frees the same native
   options twice. Both are documented in the source now.

## The corruption left over

After all of the above, a rarer symptom remained: the engine's load path
occasionally returns **corrupted strings** — a worksheet name on roughly 2% of
loads, cell values far more often on tiny workbooks (around 1 in 3 read-backs),
**under a valid license as well as in evaluation mode** (we reproduced it at
1 in 40 loads with a licensed engine and a 40-line public-API program).

Clean loads are fully deterministic; the corruption is random per load. That
signature — *random garbage where a deterministic value belongs* — is what a
second concurrent native access looks like from the outside. We cannot prove
the finalizer path is the culprit (the C++ wrapper is closed source), but the
lesson generalises: **when a CGo program shows intermittent corruption rather
than crashes, suspect concurrent native entry from the finalizer goroutine.**

Our mitigations are consumer-side: index-based lookups (never read a name you
don't need), retry-until-stable reads in our example verifier, and the
read-then-retry guidance in the README.

## Checklist for your own binding

- [ ] Audit every `SetFinalizer(DeleteX)`: is the wrapper ever a *view* of
      engine-owned memory? If yes, disarm it at the boundary.
- [ ] Never let the GC be the only owner of anything native you hand out.
- [ ] Make your own options/objects deleted explicitly, while you hold your
      lock — not by the finalizer goroutine.
- [ ] Treat `Disarm` without `Delete` as a leak; treat aliases sharing a raw
      pointer as double-free hazards.
- [ ] When release order matters (shutdown, exactly-once), prefer explicit
      `Close`/`Cleanup` APIs; finalizers are a backstop, not an owner.
