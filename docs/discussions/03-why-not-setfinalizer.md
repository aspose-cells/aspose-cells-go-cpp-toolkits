# Why a Go binding cannot rely directly on runtime.SetFinalizer

**Suggested title:** Why a Go binding cannot rely directly on
`runtime.SetFinalizer`
**Suggested category:** Show and tell

---

## What the Go runtime actually promises about finalizers

- They run on **one dedicated goroutine**, one at a time, in an order you do
  not control.
- Their **timing is unspecified**: a finalizer may run long after the object is
  unreachable, or never — including "never before `main` returns".
- An object with a finalizer survives **at least two GC cycles**, and can be
  *resurrected* by storing it in a global.

For a pure-Go resource that is a sloppy-but-survivable deal. For a CGo binding
it is a correctness minefield, because the "resource" being freed is a
non-thread-safe C++ object that other live handles still point at.

## Why it breaks in a binding, concretely

**1. The destructor is destructive, not just a `close`.**
In the binding over our engine, `Delete_Worksheet`, `Delete_Cell`,
`Delete_Charts` *destroy the native object*. A Go wrapper that is merely a
temporary *view* of engine-owned memory, dropped by the GC, becomes
use-after-free for the engine. Our probe: drop such handles in a loop and three
of these `Delete_*` functions fault the engine within 20,000 iterations.
Disarming the same handles: 5 of 5 passes clean vs. 1 of 5 before.

**2. The finalizer goroutine enters the engine without your lock.**
Our engine is serialized by a process-wide lock (see the companion post). The
binding's finalizers know nothing about it: they call into C++ from a goroutine
you cannot coordinate with, at points you cannot predict — mid-load, mid-save.
The measured result was a load overlapping a finalizer delete dying with an
access violation inside the load path in 4 of 15 full test runs.

**3. "Exactly once" is not a finalizer concept.**
`DeleteWorkbook` on an already-freed handle doesn't fail loudly; it hands the
allocator a null pointer and the damage surfaces later, in an unrelated `Save`
two test files downstream (we measured 2 of 30 runs). If your shutdown path
must be precise, you need an explicit `Close`, and you need callers to use it.

**4. Release order at process exit.**
The engine must be released before the process exits (`core.Cleanup()` since
our engine v26.10.0 — the C runtime teardown afterwards crashes with
`0xc0000005 PC=0x0`). Pending finalizers at that point are a hazard, not a
safety net: the interpreter is going away underneath them.

**5. The GC cannot see C++ memory pressure.**
A finalizer runs when *Go* thinks memory is tight. C++ allocations are
invisible to the Go heap, so "the GC will clean up" is a memory-accounting
fiction for native resources.

## What the binding gives you is also noisy and invisible

The generated `Delete_*` functions `println` on every free, and the timing of
those lines is the only visibility you get into finalizer activity. There is no
hook to make them take your lock, no way to bound their memory, and no API to
opt out — apart from `runtime.SetFinalizer(obj, nil)`.

## The rules we ended up with

| resource class | ownership | release |
| --- | --- | --- |
| handles derived from a workbook (worksheets, cells, styles, charts) | the workbook | **disarm at the boundary**, never delete |
| option objects the toolkit creates (load/save/json/image options, per-cell `Object` boxes) | the toolkit call | explicit `defer DeleteX()` under the engine lock |
| workbooks | the toolkit entry point | `CloseWorkbook` **exactly once**; when in doubt, leak rather than guess |
| the engine itself | the process | `core.Cleanup()` once before exit, in a `run() int` pattern so `os.Exit` doesn't skip it |

Two traps we hit along the way and now document in source:

- `Disarm` **without** `Delete` is a guaranteed leak — `XmlLoadOptions` leaked
  on every XML load until we deleted it deterministically;
- `ToLoadOptions()` returns an **alias sharing the same raw pointer**
  (`parentClass.ptr = instance.ptr`) — deleting the alias double-frees the
  options.

## The takeaway

> `runtime.SetFinalizer` is a debugging backstop, never an ownership model.

For a CGo binding, design in this order: **(1)** explicit lifetime APIs with
documented ownership; **(2)** deterministic frees at the point of use, under
whatever lock protects the native side; **(3)** disarming for handles the
binding must never free; **(4)** a finalizer — if you keep one — that is a safe
no-op after any of the above has run.

The residual symptom we still see — intermittent corrupted strings on the
engine's load path, random per load, present under a valid license — is exactly
the shape of failure this whole post is about: *non-determinism where the
engine is deterministic* is the fingerprint of concurrent native entry you did
not plan for. Audit for it.
