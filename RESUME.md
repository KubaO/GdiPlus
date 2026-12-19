# Resuming the rework

**The package is done: 1.0.0 is on TWINSERV (19 December 2026), with the sources of commit `e943a83`,
tagged `1.0.0`. 1.0.0.1 is published too; it changes the description of
`ColorFromVB` and no code. 1.0.2 is tagged and not yet published; it fixes what the rewrite of the
section found (the changelog). What is left is its section in the twinBASIC documentation**: see "The work left".

What a session needs to carry the rework on. This file holds only what is ahead:
the decisions in force, the work left, how to test, and what to watch for. What was done is in
git (`git log d7f8a16..rework`). Bring the file up to date in the same commit as the work that
changes it, and delete an item when it is done instead of marking it done.

The tests and the documentation of the package are in the twinBASIC documentation repository
(`D:\OCP\wc\twinBASIC-documentation`): its `WIP.GdiPlus.md` gives the causes of the defects and
the rules for the test cases. Its `WIP.md`, `WIP.Authoring.md`, `WIP.Contributed.md` and
`docs/Documentation/Contributed-Packages.md` are the rules for the section: read them first.

## Where the work is

- **This repository:** commit on the branch `rework`, and push nothing. The owner moves `main` up
  to it and pushes `main`, so `main` may lag `rework` by the last step. The `printcore` branch is
  not part of this work.
- **Edit the exported sources under `GdiPlus/Sources/`.** `GdiPlus.twinproj` and the samples'
  `.twinproj` files are binary and go stale as the sources change. Pack `GdiPlus.twinproj` from
  the sources with the documentation repository's `node scripts/impexp.mjs`, from a copy of
  `GdiPlus/` without its `Packages/` and `References/`, before a version is published. A change now
  needs a new version, by Semantic Versioning (`CLAUDE.md`, Version History). Change a sample by exporting it with `impexp`, editing it, and packing it again.
- **The test cases for the new API** are on the documentation repository's long-lived branch
  `gdiplus-rework`, in its worktree `.claude/worktrees/gdiplus-rework`. The section is rewritten
  there too, and the branch is then merged into `staging`, whose test project and section are
  still those of 0.9.45.0.
- **The branch's section pages still document 0.9.45.0**, so its `check_package_tests.mjs` fails
  until the section is rewritten for 1.0.0. The package's own `GdiPlus/CHANGELOG.md` and
  `Documentation/index.md` describe the new API. The rewrite has to:
  - make `Enumerations/CColor.md` a page for `Colors`, and take the `Long` colour forms, `RGB`,
    `BGR`, `LinearRGBs`, `CenterRGB` and `UseTransparentAlpha` off the brush, `Pen`,
    `Graphics`, `ImageAttributes`, `Types/Color` and `VBGraphics` pages;
  - give Reserved1 and Reserved2 as 8 and 16 in `GdiplusStartupParams.md`;
  - make `Font.md` and `Image.md` document `GdiPlusFont` and `GdiPlusImage`, and change every page
    that names the classes `Font` or `Image`;
  - document the factories that replace the handle forms: `Bitmap.md` (`Bitmap(hicon)` and the
    HBITMAP form, and the example that declares `GdipCreateBitmapFromHBITMAP` itself),
    `Metafile.md` (`Metafile(hEmf ...)`, `Metafile(hWmf, header ...)`, and the callout about the
    type mismatch of the file-name forms, which no longer happens), `Region.md` (`FromHRGN`),
    `Font.md` (the HDC, HFONT and LOGFONT forms), and `Graphics.md` and `VBGraphics.md`, whose
    `(options, h1, h2)` functions are gone;
  - say in `GdiPlusBase.md`, and wherever a page tells what a failed call does, that the default
    strategy is `RaiseErrors`, and that a method decides by its own call's status; its marker
    names `Gr_BaseTests.GdipErrorHandlingStrategy_Default_IgnoresErrors`, now
    `GdipErrorHandlingStrategy_Default_RaisesErrors`, beside the new
    `IgnoreErrors_AFailedCall_RaisesNothing` and `RaiseErrors_AGoodCallAfterARaisedError_RaisesNothing`;
  - say that `Transform` of every class, `Clip` and `PathData` return a copy of what GDI+ holds, a
    `Matrix` read through `ITransformable` included, and that `NextSubpathPath` and
    `NextMarkerPath` return a new path at each call, an empty one with a count of 0 at the end;
    `index.md`, `ITransformable.md`, `PathIterator.md`, `Types/MarkerPath.md` and
    `Types/SubPathPath.md` say they do not work;
  - say that every array the package returns starts at 0, `Matrix.Elements` included, that an array
    it takes may start anywhere, and that `Matrix.GetElements` refuses an array of fewer than six
    elements;
  - say that a call which has nothing to return gives an array with no elements and the status
    `Ok`, where it raised error 9 (`GetPoints`, `GetTypes`, `Enumerate`, `Families`);
  - make `PathData`'s `Point`, `Type` and `TypedPoint` count from 0, with `InvalidParameter` for
    another index, and its `Points` and `Types` copies instead of views;
  - make `Palette` one `ColorPalette` instead of an array, and give the histogram's dimensions as
    `(0 To HistogramSize - 1, 0 To 3)`;
  - say that `Save`, `SaveAdd` and `SaveAddImage` take every element of the parameter array, which
    may start anywhere, with no dummy element 0, and that `Save` has forms without parameters;
  - make `PropertyItem`, `FindFirstItem` and `FindNextItem` return one item instead of an array, and
    `GetItemData` take one; say that an item, an encoder parameter and a codec hold their own
    values, so that they outlive the image and can be copied; `GpImageItemData` has the byte
    arrays `Desc` and `Data`;
  - make `GpEncoderParameter`'s readers count from 0, with `ASCII` one text without an index, and
    `SigPattern` and `SigMask` count from 0; document `SigCount` and `SigSize`, and the structures
    `GpImageCodecInfoNative`, `GpEncoderParameterNative`, `GpPropertyItemNative`,
    `GpImageItemDataNative` and `GpRedEyeCorrectionParams`, which GDI+ reads and fills;
  - give the effects' `Parameters` no size argument; make `RedEyeCorrectionParams` an ordinary
    array `areas` with `numberOfAreas` read-only, without `Allocate`, `Free`, `Area`, `GetAreas`
    and `GetGpAreas`; and spell the field `highlight` of `LevelsParams`;
  - describe `VBGraphics` as VB draws: `DrawWidth` a `Long` of pixels whatever the scale, with error
    380 below 1; `BF` and `B` with the corners in any order, the outline whole over the inside;
    wide lines with round ends; `PSet` a round dot of `DrawWidth` pixels; `Circle` with *start* and
    *end*, in radians counterclockwise, a negative one with its radius, filled only when both are
    negative, and error 5 for more than 2 * Pi or a negative radius. Two things differ from VB:
    from 0 to 2 * Pi is the whole circle, where VB6 draws one pixel, and a line of `DrawWidth` 1
    includes its last pixel. A translucent **ForeColor** is drawn twice along the edge of `BF`;
  - give the points, sizes and rectangles as taken by reference in every syntax line, without
    `ByVal`, and drop the advice to copy an element of an array into a variable before it is passed
    as a point or a size; calling a method of an element still needs the copy;
  - describe `Matrix(rect, point)` as moving the rectangle to the point, and document
    `Matrix(rect, dstplg())`, which maps it to the parallelogram of three points;
  - give the *baseInset* of `CustomLineCap` as a `Single`;
  - say that `InitializePalette` works, and document `ConvertFormat` without a palette, which fills
    one in from *paletteType*; the form with a palette takes its colours from the palette alone, as
    in C++, which is no defect;
  - say in `GdiPlusAbort.md` that GDI+ does call **Abort** while it draws an image given to
    `Image.SetAbort`, or a copy of the image, that a failure such as `E_ABORT` stops the drawing with
    the status `Aborted`, and that `SetAbort Nothing` ends it; `Graphics.SetAbort` takes a
    `GdiPlusAbort` too, and GDI+ accepts it and does not call it;
  - make the second and third forms of `GdiplusStartupInput` the function `GdiplusStartupInputEx`,
    whose last argument is *gdiplusVersion*, 2 by default; give the tokens of
    `NotificationHookProc` and `NotificationUnhookProc` as `LongPtr`; and say that the module
    function `NotificationHook` works, and returns `GenericError` in a process that has started
    GDI+ with its background thread, as the IDE has;
  - say in `GdiPlusUser.md` that GDI+ stops when the last user and the last object of the package are
    gone, in whatever order, and that an instance made while GDI+ runs ignores its arguments, in
    place of its two notes of 0.9.45.0; and drop `GpToken` from `index.md`'s `symbols:`;
  - give the callback of `EnumerateMetaFile` as returning a `GDIP_BOOL`: 0 stops the enumeration,
    with the status `Aborted`;
  - change the samples in the pages to the new API: `Colors.<Name>`, the named factories, and the
    errors that a failed call now raises, for which a sample that reads `LastResult` of a failure
    sets `IgnoreErrors` first;
  - drop the callouts of defects the rework fixed: a callout's marker names the case it rests
    on, and a case that reports *fixed* means its callout goes;
  - make the markers name the renamed and new cases.

  The branch's `RunAll.twin` lags the cases until the next run of `package_tests.mjs`, which
  rewrites it.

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

## The work left, in order

All of it is in the documentation repository, on the branch `gdiplus-rework`, and follows the steps
of its `docs/Documentation/Contributed-Packages.md`. Nothing of these steps is done yet.

1. Rebase `gdiplus-rework` on `staging` (owner: not a merge).
2. `node indexer/twin-index.mjs sync --upgrade --package GdiPlus`, then `analyze --package GdiPlus`:
   the public symbols to document, to update and to remove, and the callouts to check again.
3. Rewrite the pages, as listed under "Where the work is": `indexed_from:` and the version line
   become `1.0.0.0`, and a page that is renamed or goes gets a `redirect_from:`. Then `sync
   --package GdiPlus` writes the snapshot.
4. `test/example-projects/contributed-GdiPlus/Settings`: the package's reference to 1.0.0.
5. `package_tests.mjs GdiPlus --drover --update`, now without `--package-from`. Every case passes
   with 1.0.0, so `expect.json` should end with no defect; read any entry it writes.
6. The section's samples: `check_examples.mjs --only "^Reference/Contributed/GdiPlus/" --drover`.
7. Judge the package's Experimental status again (`docs/Community/Experimental.md`,
   `WIP.Contributed.md`): the owner decides.
8. Bring `WIP.GdiPlus.md` up to date, run all the gates, and merge into `staging`.

## How to test

Every run goes under Drover (the documentation repository's `WIP.md`, Lanes). From the
documentation repository:

- **Does the package compile:** pack the sources into a project under `%TEMP%` and compile it on
  both architectures. `node scripts/impexp.mjs import <temp>\GdiPlus.twinproj
  D:\OCP\wc\GdiPlus\GdiPlus --overwrite`, then `node scripts/tbbuild.mjs
  <temp>\GdiPlus.twinproj --arch win32 --drover`, and again with `--arch win64`. About ten
  seconds each.
- **The cases:** from the worktree `.claude/worktrees/gdiplus-rework`, `node
  scripts/package_tests.mjs GdiPlus --drover --package-from D:\OCP\wc\GdiPlus\GdiPlus`, five to
  eight minutes. Look at the log after two minutes: if the test project does not compile, every
  unit says so with `{ERROR}` lines, and the run is stopped with `python -m drover stop J-<n>
  --now` (`PYTHONPATH=modules\Warden\python`, the main checkout's).
- **Reading a run.** Its log ends in a list of every case not as `expect.json` says: a case the
  rework fixes reports *fixed*; a case it breaks, a new case that fails, or a known defect that
  now fails in another way reports *changed*. A known defect that fails as before is *documented*
  and is not listed. So **compare the run with the one before it**: the `verdicts.json` beside
  each run's `result.json` (the log's last lines name the folder) holds every case, under
  `packages[].cases[]`, with its `name`, `arch`, `verdict` and what it `got`. No case that passed
  in the run before may fail. The last step's run ended with nothing broken and every case
  passing, 1280 results.
- **A few cases** take half a minute: stage the test project with the package embedded, as
  `stageTree` in `package_tests.mjs` does, and run `node scripts/tbrun.mjs <tree> --arch <a>
  --tests --only <Fixture.Case,...> --drover`. No tool does the staging alone yet.
- **`test.bat`** in the worktree stops at `check_package_tests`, which fails until the section is
  rewritten. Run the gates listed after it in `test.bat` one by one; they all pass.

## What to watch for

- **A case that makes a call fail on purpose creates a `Gr_IgnoringErrors` first**
  (`Dim quiet As Gr_IgnoringErrors = New Gr_IgnoringErrors`), which sets `IgnoreErrors` and puts
  the strategy back when the case ends. Under the default `RaiseErrors` a failed constructor
  raises, and the variable it was meant for stays `Nothing`. The `exe` project builds from its
  own files only, so its cases set the strategy and put it back themselves.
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
