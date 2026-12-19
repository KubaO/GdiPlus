# Resuming the work

**The rework is done.** 1.0.2 is on TWINSERV (19 December 2026), tagged `1.0.2`, and the package's
section in the twinBASIC documentation documents it, under Contributed Packages. Every test case
passes on it.

What a session needs to change the package further. This file holds only what is ahead: the
decisions in force, the work left, how to test, and what to watch for. What was done is in git and
in `GdiPlus/CHANGELOG.md`. Bring the file up to date in the same commit as the work that changes it,
and delete an item when it is done instead of marking it done.

The tests and the documentation of the package are in the twinBASIC documentation repository
(`D:\OCP\wc\twinBASIC-documentation`): its `WIP.GdiPlus.md` says what the section decided and how it
is tested. Its `WIP.md`, `WIP.Authoring.md`, `WIP.Contributed.md` and
`docs/Documentation/Contributed-Packages.md` are the rules for the section.

## Where the work is

- **This repository:** commit on `main`, and push nothing. The owner pushes, and publishes on
  TWINSERV.
- **Edit the exported sources under `GdiPlus/Sources/`.** `GdiPlus.twinproj` and the samples'
  `.twinproj` files are binary and go stale as the sources change. Pack `GdiPlus.twinproj` from
  the sources with the documentation repository's `node scripts/impexp.mjs`, from a copy of
  `GdiPlus/` without its `Packages/` and `References/`, before a version is published. Change a
  sample by exporting it with `impexp`, editing it, and packing it again.
- **A change needs a new version**, by Semantic Versioning: `versionMajor`, `versionMinor` and
  `versionBuild` in `GdiPlus/Settings`, with `versionRevision` 0 (`CLAUDE.md`, Version History). Give it an
  entry in `GdiPlus/CHANGELOG.md`, and tag its commit.
- **The test cases and the section** are on the documentation repository's `staging`, in
  `test/package-tests/GdiPlus/` and `docs/Reference/Contributed/GdiPlus/`. Work there goes in a
  short-lived worktree of its own (its `WIP.md`, Repository Use).

## Decisions in force (owner, 2026-12-18)

1. Breaking changes are allowed where the product is better overall.
2. **Colours.** Every colour parameter takes `Color`, never a bare `Long`. Named colours are
   `Colors.<Name>`, a `[MustBeQualified]` property returning a `Color`. A VB colour goes through
   `ColorFromVB(ByVal value As OLE_COLOR) As Color`, which translates a system colour with
   `OleTranslateColor`, gives alpha 255, and raises error 5 for a value that is not a VB colour.
   `Color.ToVB() As OLE_COLOR` drops the alpha. An ARGB value goes through `ColorFromARGB`.
   The VB syntax of `VBGraphics` (`Line`, `Circle`, `PSet`) takes a VB colour, as in VB.
3. **Errors.** The default `GdipErrorHandlingStrategy` is `RaiseErrors`. Each method decides by
   the status of its own call, and `LastResult` only records it.
4. **Arrays.** A returned array starts at 0. An input array may start anywhere. `Option Base 1`
   goes, and so do the hand-made SAFEARRAY descriptors (`StaticSA`, `InitStaticTrailingSA`,
   `AllocateStaticTrailingSA`, `ReDimOversized`): data is copied into ordinary arrays.
5. **Names.** `Font` becomes `GdiPlusFont`, and `Image` becomes `GdiPlusImage`, so that neither
   hides `VB.Font` or `VB.Image`.
6. **Scope.** The samples, `README.md` and `Documentation/` change along with the API.
7. **`Transform` read from a `Matrix` through `ITransformable` is a copy**, as for every other class.
8. **`Graphics.New(options, h1, h2)` and `VBGraphics.New(options, h1, h2)` stay public**, beside the
   named factories that call them.
9. **`VBGraphics.DrawWidth` is in pixels**, whatever the scale, as in VB.
10. **GDI+ stops when the last `GdiPlusUser` and the last object of the package are gone**, so that an
    object may outlive the user. Each class has a field `_hold` for it (`GdipLibraryHold`).

## The work left

1. **The samples refer to GdiPlus 1.0.0.** They use nothing that changed since, so they work. Move
   their references to the newest version the next time the samples are changed.

**When a new version is published**, the documentation follows it by the steps of its
`docs/Documentation/Contributed-Packages.md`: the new version in the section and in the samples'
`Settings`, the callouts checked again, the API snapshot, then `package_tests.mjs GdiPlus --drover
--update` and the section's samples.

## How to test

Every run goes under Drover (the documentation repository's `WIP.md`, Lanes). From the
documentation repository:

- **Does the package compile:** pack the sources into a project under `%TEMP%` and compile it on
  both architectures. `node scripts/impexp.mjs import <temp>\GdiPlus.twinproj
  D:\OCP\wc\GdiPlus\GdiPlus --overwrite`, then `node scripts/tbbuild.mjs
  <temp>\GdiPlus.twinproj --arch win32 --drover`, and again with `--arch win64`. About ten
  seconds each.
- **The cases:** `node scripts/package_tests.mjs GdiPlus --drover --package-from
  D:\OCP\wc\GdiPlus\GdiPlus`, five to thirteen minutes. Look at the log after two minutes: if the test
  project does not compile, every unit says so with `{ERROR}` lines, and the run is stopped with
  `python -m drover stop J-<n> --now` (`PYTHONPATH=modules\Warden\python`, the main checkout's). Do not
  edit the sources or the cases while a run is going.
- **Reading a run.** `expect.json` records no known defect, so a run is right when every case
  passes. Its log ends in a list of every case that is not as `expect.json` says: each is something
  the change broke, or a new case that fails. The `verdicts.json` beside the run's `result.json` (the
  log's last lines name the folder) holds every case, under `packages[].cases[]`, with its `name`,
  `arch`, `verdict` and what it `got`.
- **A fix gets a case** that fails without it, in the documentation repository, before the version
  is tagged.
- **A few cases** take half a minute: stage the test project with the package embedded, as
  `stageTree` in `package_tests.mjs` does, and run `node scripts/tbrun.mjs <tree> --arch <a>
  --tests --only <Fixture.Case,...> --drover`. No tool does the staging alone yet.

## What to watch for

- **A case that makes a call fail on purpose creates a `Gr_IgnoringErrors` first**
  (`Dim quiet As Gr_IgnoringErrors = New Gr_IgnoringErrors`), which sets `IgnoreErrors` and puts
  the strategy back when the case ends. Under the default `RaiseErrors` a failed constructor
  raises, and the variable it was meant for stays `Nothing`. The `exe` project builds from its
  own files only, so its cases set the strategy and put it back themselves.
- **Every method that calls GDI+ passes the status through `SetStatus`**, also one that returns it:
  `Return SetStatus(gr.Flush(intention))`. Without it the failure ignores the error strategy and is
  not in `LastResult`. `Flush`, `EndContainer` and `ConvertToEmfPlus` were so until 1.0.2.
- **A method that reads a count before it acts decides by the count's own status.** Reading
  it through a property (`Dim count& = BlendCount`) leaves only `LastResult` to test; call the
  native getter and keep what it returns, as `GetBlend` and `GetInterpolationColors` now do.
- **A getter whose object GDI+ fills** makes the wrapper first and passes its handle:
  `Dim result As Matrix = New Matrix()`, then `GetNative(result)`. The object owns the handle, so
  nothing leaks when the call raises.
- **A pen or brush that must fail in a case** is given a matrix with no inverse:
  `pen.Transform = Matrix(1, 1, 1, 1, 0, 0)` is `InvalidParameter`. `MultiplyTransform Nothing` is
  not refused by GDI+: a pen and a texture brush answer `Ok`.
- **An object put into a member of a user-defined type needs `Set`**: without it the compiler
  fails to generate the code, and the case that calls it ends as *aborted*.
- **A `Declare` that takes a string as `ByVal ... As LongPtr`** must be passed `StrPtr(...)`. A
  `String` passed to it is a type mismatch at run time, error 13, and the compiler says nothing:
  every constructor of `Metafile` that takes a file name or a description failed so.
- **A derived class that declares a `Native` property beside its base class's** answers
  `Native.X` with error 438: `PrivateFontCollection` did. Give the derived one a name of its own.
- **A call through the `Native` property works on a copy of the handle.** It is right for a
  call that takes the handle, and wrong for one that creates it: `Native.Create()` and
  `Native.Native = ...` wrote into the copy, and left the object without a handle. Create into a
  local and store it, as the font collections now do.
- **A handle that GDI+ lends is not the caller's to delete.** C++ clones what
  `GdipGetFontCollectionFamilyList` returns before wrapping it, and so does the package now; check
  each getter that returns a list of objects the same way.
- **A module and a property of the same name** resolve to the module: the module `Native` hid the
  property `Native`. A module gets a name that nothing else has.
- **An error raised in `Class_Terminate` is lost**, so a broken call there goes unseen until
  the error before it is fixed. Fixing that 438 exposed `GdipDeletePrivateFontCollection`,
  which takes the address of the handle and was declared to take the handle.
- **The compiler reports a project's errors in rounds.** Fixing the errors of one run of the
  cases can bring more to light in the next; before a run, search the cases for every spelling
  the change removes, not only the ones the last run named.
- **`IsMissing` is always False for a typed optional parameter.** A helper that must tell an
  omitted argument from a given one takes an explicit flag, as `SetOffsetImpl` (`Matrix.twin`)
  does. The `Optional` outputs in `LineCap.twin` and `Implementation.twin` only write a temporary
  when omitted, which is harmless; a redesign of those helpers should still drop the pattern.
- **What VB draws is measured, not remembered**: VB6 is on the owner's machine, and a `PictureBox`
  with `AutoRedraw` answers `Point(x, y)`. The rows in `Gr_VBGraphicsTests` come from it. The
  documentation repository's `scripts/lib/vb6.mjs` builds a module with a form (`buildBatch` with
  `FORM1` in its `support`).
- **GDI+ draws nothing for a line that is too short**, in pixels or in the units in force.
- **An address given as `ByVal` to a by-reference parameter of a built-in type is converted to
  that type, not passed on.** `br.SetBlend(ByVal ArrayPtr(factors), ...)` with `blend As Single`
  was an access violation, and so was `GetMem8(source, ByVal VarPtr(x))` on win32. Pass the first
  element, `factors(LBound(factors))`. It works for a parameter of a user-defined type and
  `As Any`.
- **A count that GDI+ takes by value, declared without `ByVal`**, hands GDI+ an address: that was
  why no `GraphicsPath` could be made from points.
- **A structure of more than 4 bytes is taken by reference, never `ByVal`**: the points, sizes and
  rectangles above all, in public methods and native ones. A 32-bit build corrupts the stack when
  the argument for a `ByVal` one is an element of an array, or is itself a parameter taken by
  reference, and the caller crashes or never returns (the entry
  `udt-array-element-byval-argument-stack` of the documentation repository's
  `BUGS-TO-REPORT.md`). `Color` and the handle types fit in 4 bytes there, and stay `ByVal`; so
  does the GUID of `GdipCreateEffect`, which the C function takes by value.
- **An element of an array of a user-defined type** goes into a variable before a method of it is
  called: the call crashes (the entry `udt-array-element-method-call-crash`).
- **A method of a user-defined type cannot use a fixed-size local array**: `Dim elts(0 To 5)`
  there is TB5078 wherever `elts` is used. Put the code into a function of the module, as
  `GetOffsetImpl` is. A dynamic array works.
- **A function that assigns to another function's name** compiles and writes a temporary, so
  the function returns an empty value.
- **A function and a `Declare` of the same name** are overloads, and a call meant for the `Declare`
  can go to the function itself and overflow the stack, as `InitializePalette` did. Give the
  `Declare` its own name.
- **An interface without `IUnknown`** (`GdiplusAbort`) cannot be a twinBASIC object: GDI+ calls the
  first method of its table. `GdipAbortAdapter` (`Implementation.twin`) builds the C++ object.
- **A test case runs in the IDE's process**, where GDI+ is already started, with its background
  thread. What depends on how GDI+ was started goes in the `exe` project.
- **twinBASIC releases the base class first**: its `Class_Terminate` and its fields go before
  `Class_Terminate` of the derived class runs. And **the initializers of a base class's fields do not
  run when the base class has constructors**. So `_hold` is a field of every class, not of
  `GdiPlusBase`; a new class without one lets GDI+ stop under its object, which crashes.
- **A structure that GDI+ fills with pointers into its own block** is read into a byte buffer, and
  each item copies its values (`CopyToBytes`). A pointer kept into a buffer dangles as soon as the
  item is copied out of its array.
- **A structure of more than 8 bytes passed on through a `Property Let` inside a constructor**
  (`Parameters = params`) was an access violation: call the method that the property calls.
- **A factory function named as its class** that writes `Return X(...)` calls itself and
  overflows the stack; it must write `Return New X(...)`.
- **An output parameter declared `ByVal`** makes a getter return nothing without an error.
- **An array filled from `result(1)` after `Dim result(n)`** has an empty element at index 0:
  size it `(0 To n - 1)` and fill it from 0.
- **`gdiplus.dll`'s `GdipCreateStreamOnFile` is a stub** that returns `NotImplemented`. The
  package builds the stream on `SHCreateStreamOnFileEx` instead (`Metafile.twin`). Do not go
  back to the `Declare`.
