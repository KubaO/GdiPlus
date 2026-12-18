# Resuming the rework

What a session needs to carry the rework of the package on. This file holds only what is ahead:
the decisions in force, the work left, and what to watch for. What was done is in git
(`git log main..rework`). Bring the file up to date in the same commit as the work that changes
it, and delete an item when it is done instead of marking it done.

The tests and the documentation of the package are in the twinBASIC documentation repository
(`D:\OCP\wc\twinBASIC-documentation`): its `WIP.GdiPlus.md` gives the causes of the defects and
how to run the cases, and `test/package-tests/GdiPlus/` holds the cases.

## Where the work is

- Branch `rework`, off `main`. Nothing is pushed: pushing is the owner's.
- The `printcore` branch is not part of this work.
- **Edit the exported sources under `GdiPlus/Sources/`.** `GdiPlus.twinproj` and the samples'
  `.twinproj` files are binary and go stale as the sources change. Pack `GdiPlus.twinproj` from
  the sources with the documentation repository's `node scripts/impexp.mjs` before a version is
  published. Change a sample by exporting it with `impexp`, editing it, and packing it again.

## Decisions in force (owner, 2026-12-18)

1. Breaking changes are allowed where the product is better overall.
2. **Colours.** Every colour parameter takes `Color`, never a bare `Long`. Named colours are
   `Color` values, not members of a `Long` enum. A VB colour goes through
   `ColorFromVB(ByVal value As OLE_COLOR) As Color`. It translates a system colour with
   `OleTranslateColor` and gives alpha 255, so it serves `vbRed`, `RGB(...)` and `Me.BackColor`
   alike. `Color.ToVB() As OLE_COLOR` drops the alpha. `FromCOLORREF`, `AsCOLORREF` and
   `SetFromCOLORREF` go.
3. **Errors.** The default `GdipErrorHandlingStrategy` is `RaiseErrors`. Each method decides by
   the status of its own call, and `LastResult` only records it.
4. **Arrays.** A returned array starts at 0. An input array may start anywhere. `Option Base 1`
   goes, and so do the hand-made SAFEARRAY descriptors (`StaticSA`, `InitStaticTrailingSA`,
   `AllocateStaticTrailingSA`, `ReDimOversized`): data is copied into ordinary arrays.
5. **Names.** `Font` becomes `GdiPlusFont`, and `Image` becomes `GdiPlusImage`, so that neither
   hides `VB.Font` or `VB.Image`.
6. **Scope.** The samples, `README.md` and `Documentation/` change along with the API.

## The work left, in order

1. **Names** (decision 5): rename the classes, their factory functions and the modules
   `GdipFont` and `GdipImage` if they then read wrongly. Compile case `NewFontWithoutPrefix` and
   run-time case `Font_VariableDeclaredAsFont` check this.
2. **Constructors**: a form that takes a handle becomes a named factory (`FromHBITMAP`,
   `FromHdc`), not an overload of `New`. Each factory function is one `Return New X(...)`, and
   none may call itself (`GdiPlusUser.TestControlNoICM` and `TestControlForceBilinear` do now).
   The module `Native` gets a name nothing else has, since it hides the `Native` property
   (`InstalledFontCollection.New` gets error 438). The overloads told apart only by a
   whole-number type go: `Bitmap(64, 64)` takes the HBITMAP form, `Metafile(filename)` is a type
   mismatch.
3. **Errors** (decision 3): `CloneImpl` and the other methods that test `LastResult` instead of
   their own status.
4. **Output objects**: each getter that GDI+ fills creates its target first. This covers every
   `Transform` getter, `Graphics.Clip`, `GraphicsPath.PathData`, `Pen.CustomEndCap` and
   `ArrowCap.Clone`.
5. **Arrays** (decision 4): the effects' parameters, `PathData`, `PathIterator`, the gradient
   blends (`SurroundColors`, the interpolation colours), `Image.Save` with encoder parameters,
   palettes, and the codec lists that never return. `StringFormat.GetTabStops` and the indexed
   `ASCII` property of the property items count from 1 today.
6. **`VBGraphics`**: VB's semantics for `Line ... BF`, `PSet`, `DrawWidth`, and `Circle` with a
   start and an end.
7. **The 32-bit access violations** (`DrawImage` with a `GpRectF`, `IsVisible` with a
   `GpPointF`, `PathData`'s getters): check the compiler's UDT leads in the documentation
   repository's `WIP.BugHunt.md` on the current BETA before writing a workaround.
8. **The samples, `README.md`, `Documentation/index.md` and `CLAUDE.md`** follow the API,
   starting with the colour API that is in place. Update `CLAUDE.md`'s version, its architecture notes (the 1-based arrays,
   the default strategy, `CColor`) and `GdiPlus/CHANGELOG.md` when the version is set.

Each step also rewrites its test cases on the documentation repository's `gdiplus-rework` branch
(worktree `.claude/worktrees/gdiplus-rework`), where the cases already use the colour API. That
branch's section pages still document 0.9.45.0, so its `check_package_tests.mjs` fails until the
section is rewritten for the new version: `CColor.md` becomes a page for `Colors`, the `Long`
colour forms leave the brush, `Pen`, `Graphics`, `ImageAttributes`, `Color` and `VBGraphics` pages,
and the markers name the renamed cases.

## What to watch for

- **`IsMissing` is always False for a typed optional parameter.** A helper that must tell an
  omitted argument from a given one takes an explicit flag, as `SetOffsetImpl` (`Matrix.twin`)
  does. The `Optional` outputs in `GetOffsetImpl`, `GetElementsImpl`, `LineCap.twin` and
  `Implementation.twin` only write a temporary when omitted, which is harmless; a redesign of
  those helpers should still drop the pattern.
- **A function that assigns to another function's name** compiles and writes a temporary:
  `GpSizeF.Width = ...` inside `GpSizeFFrom` returned an empty value.
- **An output parameter declared `ByVal`** makes a getter return nothing without an error.
- **`gdiplus.dll`'s `GdipCreateStreamOnFile` is a stub** that returns `NotImplemented`. The
  package builds the stream on `SHCreateStreamOnFileEx` instead (`Metafile.twin`). Do not go
  back to the `Declare`.
