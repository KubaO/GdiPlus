## 1.0.2

### Fixed
- `Graphics.ReleaseHDC` with the device context as its argument marks it as released. Before, the object released it again when it was destroyed, and that raised error 3302. A device context that is still held is released before the graphics is deleted.
- `Graphics`'s `Flush`, `EndContainer`, `GetNearestColor` and `GetNearestColorTo` follow `GdipErrorHandlingStrategy` and set `LastResult` when they fail, as every other method does.
- `Graphics` and `VBGraphics` made with `New` and a combination of options that they do not support fail with `InvalidParameter`, instead of returning an object that cannot draw.
- `Region.IsInfinite` fails with the status of its call. It recorded -1, whatever the status was.
- `Intersection` and `Union` of `GpRect`, and the methods that use them, are exact for coordinates beyond 16777216.
- `PathIterator.Rewind` returns the status of its call. It always returned `Ok`.
- `Intersection` and `Union` of `GpRectF` are public, as those of `GpRect` are.
- `Bitmap` from a `GDIP_BITMAPINFO` and its pixels passes the address of the pixels to GDI+. It passed the value of the first byte.
- `Bitmap` from a DirectDraw surface passes the surface to GDI+. It passed the address of the variable that holds it.
- `MetafileHeader.IsDisplay` tests the flag of the header. It was `True` for every EMF+ metafile.
- `Metafile.ConvertToEmfPlus` follows `GdipErrorHandlingStrategy` and sets `LastResult` when it fails.

## 1.0.0.1
Tagged `1.0.1`.

### Changed
- The description of `ColorFromVB` and the manual say which ARGB values raise error 5: an opaque one does, and one with an alpha of 0, 2 or `&H80` can be a valid VB color. The code is as in 1.0.0.

## 1.0.0
From this version on, the package follows [Semantic Versioning](https://semver.org): a breaking change raises the first number, an addition the second, and a fix the third.

### Breaking Changes
- **Errors.** `GdipErrorHandlingStrategy` is `RaiseErrors` by default. A failed call raises an error, and a failed constructor returns no object. Set it to `IgnoreErrors` for the former behavior.
- **Colors.** Every color parameter takes a `Color`, never a `Long`. The enum `CColor` is replaced by `Colors`, whose members need the prefix: `Colors.Red`. `Color(argb)` becomes `ColorFromARGB`, and `FromCOLORREF` becomes `ColorFromVB`, which translates system colors. `Color.BGR`, `AsCOLORREF` and `SetFromCOLORREF` become `ColorFromVB` and `Color.ToVB`. The properties `RGB` of `Color`, `Pen` and `SolidBrush`, and `LinearRGBs`, `CenterRGB` and `VBGraphics.UseTransparentAlpha` are gone.
- **Names.** `Font` becomes `GdiPlusFont` and `Image` becomes `GdiPlusImage`, so that they do not hide `VB.Font` and `VB.Image`.
- **Handles.** The constructors that take a handle become named functions: `BitmapFromHBITMAP`, `BitmapFromHICON`, `BitmapFromResource`, `FontFromHDC`, `FontFromHFONT`, `FontFromLOGFONTA`, `FontFromLOGFONTW`, `MetafileFromHMETAFILE`, `MetafileFromHENHMETAFILE`, and `RegionFromHRGN` for `FromHRGN`. Note that `Metafile(hEmf, True)` still compiles, and means the recording form `Metafile(referenceHdc, type)`.
- The functions `Graphics(options, h1, h2)` and `VBGraphics(options, h1, h2)` are gone: use `GraphicsFromHDC` and the others.
- **Arrays.** Every returned array starts at 0, and is empty when there is nothing to return. An array passed in may start anywhere. An array of encoder parameters has no dummy element 0: each element is a parameter. `PathData`'s `Point`, `Type` and `TypedPoint` count from 0, and its `Points` and `Types` are copies.
- `Palette`, `PropertyItem`, `FindFirstItem` and `FindNextItem` return one structure, not an array. `RedEyeCorrectionParams.areas` is an ordinary array, and `numberOfAreas` is read-only. `Allocate`, `Free`, `Area`, `GetAreas` and `GetGpAreas` are gone.
- The readers of `GpEncoderParameter` count from 0, and `ASCII` takes no index. The effects' `Parameters` takes no size. `LevelsParams` spells its field `highlight`.
- Points, sizes and rectangles are passed by reference.
- `GdiplusStartupInput` with startup parameters or a version becomes `GdiplusStartupInputEx`. The tokens of the notification hooks are `LongPtr`.
- `Graphics.SetAbort` takes a `GdiPlusAbort` instead of an address.
- `VBGraphics` draws as VB does. `DrawWidth` is a `Long` of pixels whatever the scale, `B` and `BF` take the corners in any order, and `Circle` draws arcs and pies.
- `Transform` read from a `Matrix` through `ITransformable` is a copy, as for every other class.
- `GetNative` is private to the package.
- `GpToken`, `GpEncoderParametersHeader` and the enum `GraphicsFlags` are gone, and so are the `Long` color members of the handle types, such as `GpPen.SetRGB`.

### Added
- `Matrix` from a rectangle and three points.
- `Bitmap.ConvertFormat` without a palette, which makes one of the given type.
- `GdiPlusImage.Save` without encoder parameters.
- `SetAbort` works for images.
- Codecs, property items, image items and encoder parameters hold their own values, so they can be copied and outlive the image.

### Changed
- The sample `AnalogClock Raw` declares the Windows API it uses, and no longer needs WinDevLib.

### Fixed
- GDI+ is shut down when the last `GdiPlusUser` and the last object of the package are gone. Before, every `GdiPlusUser` started it again, and nothing stopped it.
- In 32-bit programs, passing an element of an array as a point or a size no longer crashes, and neither do `DrawImage` with a destination rectangle and `IsVisible` with a point.
- These now work: `DrawImage` with three points and a source part, `InitializePalette`, the font collections, `Matrix` from a rectangle and a point, `GraphicsPath` from points, `GdipCreateStreamOnFile`, and every constructor of `Metafile` that takes a file name.
- These no longer call themselves until the stack overflows: `HatchBrush`, and `TestControlForceBilinear` and `TestControlNoICM` of `GdiPlusUser`.
- `GetImageDecoders` and `GetImageEncoders` return.
- `Pen.CustomEndCap` and `ArrowCap.MiddleInset` return their own values.
- `Transform` of every class, `Clip`, `PathData`, `NextSubpathPath` and `NextMarkerPath` return their object.
- A method decides by the status of its own call, not by an earlier failure.
- `CustomLineCap` keeps the fraction of *baseInset*.
- `GdiPlusUser` passes its startup parameters on to GDI+. `GdiplusStartupReserved1` and `GdiplusStartupReserved2` are 8 and 16.
- The `PropertyTag` constants from `&H8000` up are no longer negative.
- Strings read from GDI+ end before their NUL, and `FontFamily.FamilyName` returns the name alone.
- `DarkSeaGreen` has the right value, and `RotatedHue` keeps the alpha.
- `GpPoint.DotProd` does not overflow.
- Setting one of several optional values, such as `Matrix.OffsetX`, leaves the others as they were.
- The callback of `EnumerateMetaFile` is declared to return a `GDIP_BOOL`, as GDI+ expects: 0 stops the enumeration. It was declared without a type, which made it a `Variant`.
- The package compiles without warnings.

## 0.9.0.45
- Remove the wrapper for DrawImageRectFX as it's not implemented in GDI+.
- Remove the wrapper for ForceValidation as it's not implemented in GDI+.
- Update samples to *link* to a local GdiPlus package so as not to bloat the repository.
- The link errors caused by DrawImageRectFX and ForceValidation are now fixed.

## 0.9.0.44
- Fix incorrect alias for AddPolygon2I.
- Add Image.ForceValidation.
- Add TestControl in GdiPlusUser.
- Declare GdipFontCollectionEnumerable and GdipFontCollectionEnumerate.
- Declare NotificationHook and NotificationUnhook.
- Add ImageAttributes.SetCachedBackground.
- Add DrawImageRECT.
- Add ImageCodec GUIDs.

## 0.9.0.43
- Expand members and conversions for GpPoint[F], GpSize[F], GpRect[F].
### Breaking Changes
- Previously Add and Sub methods were non-modifying. Now they are - use Sum and Diff instead.

## 0.9.0.42
- Fix the NoColor constructor.
- Add Color.IsNull.

## 0.9.0.41
- Fix the few invalid Gdip... import names.

## 0.9.0.40
- Fix ArrayLen, ArrayPtr, and everything that broke because of them.

## 0.9.0.39
- Drop dependency on WinDevLib. This makes the package ~35x smaller - only 780kB.

## 0.9.0.38
- Add easier to use variations of DrawDriverString and MeasureDriverString.
- Factor out VBGraphics to its own class.
- Add GpRect[F] constructors that default size to 0. Clean up coordinate types.
- Accept null strings for drawing and measuring. They are treated like empty strings.
- Add ArrayPtr and refactor all locations where a pointer to array data is needed.
- Fix compilation errors on win64.

## 0.9.0.37
- Fix bugs:
  - Fix GenericDefaultStringFormat and GenericTypographicStringFormat returning uninitialized objects.
  - Fix StringFormat.SetTabStops to work correctly with arrays that start at an index other than 1.
  - Fix StringFormat constructor not setting the native handle.
- Add StopOnErrors strategy.
- Ensure that Graphics.MeasureCharacterRanges correctly outputs the result array, even if none was provided.
- Add a MeasureCharacterRanges overload that returns the region array.

## 0.9.0.36

- Fix bugs:
  - Fix StringFormat.TabStops property.
  - Fix GpStringFormat.SetTabStops2 signature.
  - Fix non-functional InstalledFontCollection, PrivateFontCollection, Matrix, PathIterator and Region classes
  - Fix memory leak in PrivateFontCollection by fixing the signature of GpPrivateFontCollection.Delete.
  - Fix Graphics.MeasureStringS failing to build due to incorrect use of IsMissing on a UDT.
  - Fix Matrix.Reset incorrectly zeroing out the matrix. Instead it sets the matrix to identity.

## 0.9.0.35

- Fix bugs:
  - Initialization of the VB compatibility layer in Graphics.
  - Building without WinDevLib.
  - Missing ByVal for GpPoint\[F], causing crashes.
  - Missing (GpRect, rgb, rgb) constructor in LinearGradientBrush.
- Add the global error handling strategy, and a global error handler delegate.
- Further uniformize Graphics, Matrix, LinearGradientBrush, PathGradientBrush, TextureBrush, Color, and FontFamily.
- Make PathData inherit GdiPlusBase.
- Use byte-sized PathPointType instead of the generic Byte type.
- Add a preliminary manual to the repository.
- Add the missing changelog entry for 0.9.34.

## 0.9.0.34

- Fix bugs:
  - PathGradientBrush: SurroundColorCount returning a wrong count, RotateTransform having a messed up name
  - StringFormat: type returned by the Trimming property
  - GraphicsPath: native function used in IsOutlineVisible with integer arguments
  - Pen: incorrect types in DashOffset property
  - Image: clone not working
  - LineCap: BaseInset returning a wrong value
  - GdipEffects: ColorLutParams constructor incorrectly referencing the arguments

- Make the GpXxx (UDT-based) and Xxx (Class-based) APIs consistent across all classes/types.

  All of the functionality built on top of the native API is implemented in UDT-based types.
  The class types use the UDT API. This makes it as easy to use the UDT-based API as the Class-based
  API. Note that the UDT API does not automatically manage resources due to limitations of the UDT
  lifecycle methods in twinBASIC.
  
- Make the Imaging-related types and classes easier to use.

- Remove the reference+count APIs from the classes. The supported way of passing around arrays is
  to use native tB arrays.
  
- Define ITransformable and implement it on all classes that can be transformed.

  All transformable objects now support RotateAt and Shear even if the native API doesn't.
  
- Add BufferedGraphicsXxx constructors to the Graphics type to make it easy to perform buffered painting
  of windows and controls without flicker.
  
- Rename free-standing Graphics constructor functions to prevent silent misuse bugs.

- Remove the Brush class. The Brush type is an alias of the IBrush interface.

- Make LastStatus private in GdiPlusBase. This forces SetStatus to be used, and makes it a single point
  where all errors can be caught.

## 0.9.0.33

- Fix Font.InitMetrics returning a wrong value.
- Fix GraphicsPath.New incorrectly invoking PathData property rather than GdipPathData.PathData constructor.