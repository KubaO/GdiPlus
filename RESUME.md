# Resuming the rework

What a session needs to carry the rework of the package on. This file holds only what is ahead:
the decisions in force, the work left, how to test, and what to watch for. What was done is in
git (`git log main..rework`). Bring the file up to date in the same commit as the work that
changes it, and delete an item when it is done instead of marking it done.

The tests and the documentation of the package are in the twinBASIC documentation repository
(`D:\OCP\wc\twinBASIC-documentation`): its `WIP.GdiPlus.md` gives the causes of the defects and
the rules for the test cases while the API changes.

## Where the work is

- **This repository:** branch `rework`, off `main`. Nothing is pushed: pushing is the owner's.
  The `printcore` branch is not part of this work.
- **Edit the exported sources under `GdiPlus/Sources/`.** `GdiPlus.twinproj` and the samples'
  `.twinproj` files are binary and go stale as the sources change. Pack `GdiPlus.twinproj` from
  the sources with the documentation repository's `node scripts/impexp.mjs` before a version is
  published. Change a sample by exporting it with `impexp`, editing it, and packing it again.
- **The test cases for the new API** are on the documentation repository's long-lived branch
  `gdiplus-rework`, in its worktree `.claude/worktrees/gdiplus-rework`; never in `staging`, whose
  test project judges the published 0.9.45.0. The branch is merged when a new version is
  published and the section moves to it.
- **The branch's section pages still document 0.9.45.0**, so its `check_package_tests.mjs` fails
  until the section is rewritten for the new version: `Enumerations/CColor.md` becomes a page for
  `Colors`; the `Long` colour forms, `RGB`, `BGR`, `LinearRGBs`, `CenterRGB` and
  `UseTransparentAlpha` leave the brush, `Pen`, `Graphics`, `ImageAttributes`, `Types/Color` and
  `VBGraphics` pages; `GdiplusStartupParams.md` gives Reserved1 and Reserved2 as 8 and 16; `Font.md` and
  `Image.md` document `GdiPlusFont` and `GdiPlusImage`, and every page that names the classes
  `Font` or `Image` follows; and
  the markers name the renamed and new cases. The branch's `RunAll.twin` lags the cases until
  the next run of `package_tests.mjs`, which rewrites it.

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

## The work left, in order

Each step rewrites its test cases on `gdiplus-rework` with the package change, and is run
against this tree before it is committed.

1. **Constructors**: a form that takes a handle becomes a named factory (`FromHBITMAP`,
   `FromHdc`), not an overload of `New`. Each factory function is one `Return New X(...)`, and
   none may call itself (`GdiPlusUser.TestControlNoICM` and `TestControlForceBilinear` do).
   Each must also match a constructor: `GdiPlusFont(family As FontFamily, ..., Optional
   fontCollection)` (`Font.twin`) calls `New GdiPlusFont` with five arguments, and no
   constructor takes a `FontFamily` and a collection.
   The module `Native` gets a name nothing else has, since it hides the `Native` property
   (`InstalledFontCollection.New` gets error 438). The overloads told apart only by a
   whole-number type go: `Bitmap(64, 64)` takes the HBITMAP form, `Metafile(filename)` is a type
   mismatch.
2. **Errors** (decision 3): `CloneImpl` and the other methods that test `LastResult` instead of
   their own status.
3. **Output objects**: each getter that GDI+ fills creates its target first. This covers every
   `Transform` getter, `Graphics.Clip`, `GraphicsPath.PathData`, `Pen.CustomEndCap` and
   `ArrowCap.Clone`.
4. **Arrays** (decision 4): the effects' parameters, `PathData`, `PathIterator`, the gradient
   blends (`SurroundColors`, the interpolation colours), `GdiPlusImage.Save` with encoder parameters,
   palettes, and the codec lists that never return. `StringFormat.GetTabStops` and the indexed
   `ASCII` property of the property items count from 1.
5. **`VBGraphics`**: VB's semantics for `Line ... BF`, `PSet`, `DrawWidth`, and `Circle` with a
   start and an end.
6. **The 32-bit access violations** (`DrawImage` with a `GpRectF`, `IsVisible` with a
   `GpPointF`, `PathData`'s getters): check the compiler's UDT leads in the documentation
   repository's `WIP.BugHunt.md` on the current BETA before writing a workaround.
7. **The samples, `README.md` and `Documentation/index.md`** follow the API, the colour API
   first: the samples `AnalogClock`, `AnalogClock Raw` and `ColorWheel` set `.RGB`, and
   `Documentation/index.md` uses `CColor` or the `Long` colour forms in four places. The same
   three samples and `Trivial` declare `GdiPlus.Font` and call `Font(...)` or
   `GdiPlus.Font(...)`, which are now `GdiPlusFont`; `Documentation/index.md` names the classes
   `Font` and `Image` throughout. `CLAUDE.md`'s version and
   architecture notes (the 1-based arrays, the default strategy, `CColor`, the classes `Font`
   and `Image`) and
   `GdiPlus/CHANGELOG.md` follow when the version is set.

## How to test

Every run goes under Drover (the documentation repository's `WIP.md`, Lanes). From the
documentation repository:

- **Does the package compile:** pack the sources into a project under `%TEMP%` and compile it on
  both architectures. `node scripts/impexp.mjs import <temp>\GdiPlus.twinproj
  D:\OCP\wc\GdiPlus\GdiPlus --overwrite`, then `node scripts/tbbuild.mjs
  <temp>\GdiPlus.twinproj --arch win32 --drover`, and again with `--arch win64`. About ten
  seconds each.
- **The cases:** from the worktree `.claude/worktrees/gdiplus-rework`, `node
  scripts/package_tests.mjs GdiPlus --drover --package-from D:\OCP\wc\GdiPlus\GdiPlus`, about
  five minutes. A case the rework fixes reports *fixed*; a case it breaks, or a new case that
  fails, reports *changed*. Look at the log after two minutes: if the test project does not
  compile, every unit says so with `{ERROR}` lines, and the run is stopped with `python -m
  drover stop J-<n> --now` (`PYTHONPATH=modules\Warden\python`, the main checkout's).

## What to watch for

- **The compiler reports a project's errors in rounds.** Fixing the errors of one run of the
  cases can bring more to light in the next; before a run, search the cases for every spelling
  the change removes, not only the ones the last run named.
- **`IsMissing` is always False for a typed optional parameter.** A helper that must tell an
  omitted argument from a given one takes an explicit flag, as `SetOffsetImpl` (`Matrix.twin`)
  does. The `Optional` outputs in `GetOffsetImpl`, `GetElementsImpl`, `LineCap.twin` and
  `Implementation.twin` only write a temporary when omitted, which is harmless; a redesign of
  those helpers should still drop the pattern.
- **A function that assigns to another function's name** compiles and writes a temporary, so
  the function returns an empty value.
- **A factory function named as its class** that writes `Return X(...)` calls itself and
  overflows the stack; it must write `Return New X(...)`.
- **An output parameter declared `ByVal`** makes a getter return nothing without an error.
- **An array filled from `result(1)` after `Dim result(n)`** has an empty element at index 0:
  size it `(0 To n - 1)` and fill it from 0.
- **`gdiplus.dll`'s `GdipCreateStreamOnFile` is a stub** that returns `NotImplemented`. The
  package builds the stream on `SHCreateStreamOnFileEx` instead (`Metafile.twin`). Do not go
  back to the `Declare`.
