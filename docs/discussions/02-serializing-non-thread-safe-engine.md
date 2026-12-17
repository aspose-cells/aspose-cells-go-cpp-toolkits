# Serializing a non-thread-safe C++ engine inside Go

**Suggested title:** Serializing a non-thread-safe C++ engine inside Go
**Suggested category:** Show and tell

---

## The constraint is real, and we measured it

The Aspose.Cells engine behind our toolkit is not safe to enter from more than
one goroutine at a time, and it also keeps process-global state. This is not a
theoretical caution: four goroutines loading workbooks in a loop **wedged the
engine on every run**, and a load overlapping any concurrent native call
produced access violations.

Go, meanwhile, teaches you to fan out with goroutines. The toolkit's job is to
make that safe *without* pretending it is parallel.

## Why the obvious designs fail

- **A `sync.Mutex` per public entry point.** Our public API *composes*:
  `Convert` is a call into a `SaveOption.Apply`, which enters the engine;
  `Merge` does engine work and then hands the result to the same option; `Split`
  repeats that per worksheet. A plain mutex deadlocks on the first nested
  call, and locking only some entry points leaves the rest unserialized.
- **`sync.RWMutex`.** Reads of the engine are not safe either — `GetCells`,
  `GetStyle` etc. are engine calls that mutate internal caches.
- **`GOMAXPROCS(1)`.** cgo calls and the finalizer goroutine escape that — and
  it does not fix the finalizer problem anyway (see our companion post on
  `runtime.SetFinalizer`).
- **A channel-based single-owner actor.** Correct, but it forces every
  composite API to be re-expressed as a message protocol. Too invasive.

## What we built: a re-entrant process-wide lock

The lock follows its *owner goroutine*: the first acquisition blocks on a
`sync.Mutex`; nested acquisitions by the same goroutine just bump a depth
counter.

```go
type reentrantMutex struct {
    inner sync.Mutex
    state sync.Mutex // guards owner and depth
    owner uint64
    depth int
}
```

Two details matter:

1. **Goroutine identity.** Go has no portable goroutine-local storage. We parse
   the `goroutine N [` header of `runtime.Stack` — about one microsecond,
   against engine calls that cost milliseconds. The alternatives (threading a
   lock token through every public signature, or restructuring the API so
   nothing nests) were worse.

2. **Depth, not just ownership.** Release happens when the depth returns to
   zero, so nested entry points can unlock in any matching order and an
   unlocking goroutine that does not own the lock panics loudly instead of
   corrupting the state machine.

Every public entry point that can reach the engine takes the lock for its whole
duration — **including the sink write**. That is deliberate: writing the output
is part of the engine's work, and letting another goroutine in mid-write is the
same race one layer down.

## What the lock does not solve

- **It is per-process.** Nothing stops you from running two processes; that is
  the intended scale-out path: *throughput scales with processes, not
  goroutines.* The README says so explicitly, and the concurrency test asserts
  it (concurrent calls are safe and serialized — `go test -race` clean).
- **It does not serialize the finalizer goroutine.** The binding's finalizers
  do not take this lock; that class of bug is fixed by *disarming* handles, not
  by locking. Two mechanisms for two different problems.
- **Slow sinks block everyone.** Holding the lock across a network write turns
  one slow upload into a global stall. The guidance: buffer locally, upload
  after the call returns.
- **Re-entrancy has one sharp edge**: every `LockEngine` must be paired with
  `UnlockEngine` on the same goroutine (always via `defer`). A panic between
  them is safe (`defer` runs); a goroutine dying mid-lock is not — don't do
  engine work on goroutines you intend to abandon.

## The mental model

> The engine is a single-threaded C++ program that Go drives. The lock is not
> an optimisation — it is the definition of that single thread.

Once framed that way, the API rules become obvious: compose freely (the lock
is re-entrant), document "safe but not parallel", and push concurrency above
the process boundary.
