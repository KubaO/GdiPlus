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

1. **Colours, the test cases** (decision 2). The package compiles with the new colour API:
   `Colors.<Name>` (a `[MustBeQualified]` property returning a `Color`), `ColorFromARGB`,
   `ColorFromVB`, `Color.ToVB`, `Color()` as opaque black, palette entries as `Color`, and the VB
   syntax of `VBGraphics` (`Line`, `Circle`, `PSet`) taking a VB colour. The test project's cases
   still use the old spellings (`CColor.`, `SolidBrush(vbRed)`, `.RGB`, `UseTransparentAlpha`):
   rewrite them, run them against the local tree, and check each colour case's meaning survives.
   Where the rewritten cases live while 0.9.45.0 is still the published version is the owner's
   question (see the documentation repository's `WIP.GdiPlus.md`).
2. **Names** (decision 5): rename the classes, their factory functions and the modules
   `GdipFont` and `GdipImage` if they then read wrongly. Compile case `NewFontWithoutPrefix` and
   run-time case `Font_VariableDeclaredAsFont` check this.
3. **Constructors**: a form that takes a handle becomes a named factory (`FromHBITMAP`,
   `FromHdc`), not an overload of `New`. Each factory function is one `Return New X(...)`, and
   none may call itself (`HatchBrush(...)`, `GdiPlusUser.TestControlNoICM` and
   `TestControlForceBilinear` do now). The module `Native` gets a name nothing else has, since
   it hides the `Native` property (`InstalledFontCollection.New` gets error 438). The overloads
   told apart only by a whole-number type go: `Bitmap(64, 64)` takes the HBITMAP form,
   `Metafile(filename)` is a type mismatch.
4. **Errors** (decision 3): `CloneImpl` and the other methods that test `LastResult` instead of
   their own status.
5. **Output objects**: each getter that GDI+ fills creates its target first. This covers every
   `Transform` getter, `Graphics.Clip`, `GraphicsPath.PathData`, `Pen.CustomEndCap` and
   `ArrowCap.Clone`.
6. **Arrays** (decision 4): the effects' parameters, `PathData`, `PathIterator`, the gradient
   blends, `Image.Save` with encoder parameters, palettes, and the codec lists that never return.
   `StringFormat.GetTabStops` and the indexed `ASCII` property of the property items count from
   1 today.
7. **`VBGraphics`**: VB's semantics for `Line ... BF`, `PSet`, `DrawWidth`, and `Circle` with a
   start and an end.
8. **The 32-bit access violations** (`DrawImage` with a `GpRectF`, `IsVisible` with a
   `GpPointF`, `PathData`'s getters): check the compiler's UDT leads in the documentation
   repository's `WIP.BugHunt.md` on the current BETA before writing a workaround.
9. **The samples, `README.md`, `Documentation/index.md` and `CLAUDE.md`** follow the API. Update
   `CLAUDE.md`'s version, its architecture notes (the 1-based arrays, the default strategy) and
   `GdiPlus/CHANGELOG.md` when the version is set.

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
