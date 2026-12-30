# Windows Development Library for twinBASIC
## WinDevLib 

**Current Version: 9.5.780 (December 30th, 2026)**

(c) 2022-2026 Jon Johnson (fafalone)

> [!IMPORTANT]
> **Version 9.2.634 and higher now requires twinBASIC Beta 954 or newer.** The project is now using twinBASIC's new `Alias` syntax support, which is impractical to version-gate. 

WinDevLib is a project to make all common Windows API COM interfaces, DLL declares, and related Types/Enums/Consts available while programming in twinBASIC.\
Included are definitions of 3800+ common COM interfaces and 15,000+ APIs from all the common system modules, a level of coverage which makes WDL an entirely different experience than any VBx library, the largest of which offer at most 1/10th as much with huge gaps.\
This makes working with WDL similar to working in C++ with `#include <Windows.h>` and a number of other headers for commonly used features. These have all been redone by hand from the original headers, in order to restore 64bit type info lost in VB6 versions, avoid the errors of automated conversion tools (e.g. Win32API_PtrSafe.txt is riddled with errors), and make them friendlier by converting groups of constants associated with a variable into an Enum so it comes up in Intellisense. 

This involves not only writing the definitions, but using tB compatible types-- so in some cases, even though there may be an existing way to import references to interfaces, they may be unusable due to e.g. the use of unsigned types, C-style arrays, double pointers, etc. In most cases WDL definitions are also compatible with VBA7, and with minor adjustments VB6; where they're not it's usually minor syntax adjustments, so this is also a great resource for APIs for those as well, covering vastly more than other other similar project.

This project is implemented purely in tB native code, as unlike VB6 there's language support for defining interfaces and coclasses. As a twinPACK, regular code is supported in addition to what would be allowed in a type library, so some content normally found in regular modules have been built in (like you'd find in oleexp.tlb's mIID.bas, mPKEY.bas, etc, and helper functions).

WinDevLib also serves a comprehensive twinBASIC replacement for [oleexp.tlb](http://www.vbforums.com/showthread.php?786079-VB6-Modern-Shell-Interface-Type-Library-oleexp-tlb), my Modern Shell Interfaces Type Library project for VB6. 100% of the content is covered with little to no change (just String arguments in some places due to differences between how they're handled in typelibs). 

Please report any bugs via the Issues feature here on GitHub.

### Requirements

[twinBASIC Beta 954 or newer](https://github.com/twinbasic/twinbasic/releases) is required.

### Adding WinDevLib to your project
You have 2 options for this:

#### Via the Package Server
twinBASIC has an online package server and WinDevLib is published on it. Open your project settings and scroll to the **Library References** section, then click **Available Packages**. Add "Windows Development Library for twinBASIC v9.3.704" (or whatever the newest version is). For more details, including illustrations, [see this post](https://github.com/fafalone/WinDevLib/issues/9#issuecomment-1416767019). The other similar entry, "WinDevLib for Implements" contains `Implements` compatible versions of a small number of common interfaces not defined in a compatible way in the main project; you normally don't need this.

#### From a local file
You can download the project from this repository and use the WinDevLib.twinpack file. Navigate to the same area as above, and click on the "Import from file" button. WinDevLib.twinproj is the source for the package, if you want to edit it.


### Optional Features

#### Compiler Flags
WinDevLib has some compiler constants you can enable:

`WINDEVLIB_LITE` - This flag disables most API declares and misc WinAPI definitions, including everything in wdAPIComCtl, wdAPI, and wdDefs. I used to like doing my APIs separate too, which is why oleexp never had the expansive coverage. But with that coverage now present, I think it's worth using, but this option will still be supported.

`WDL_NO_DIRECTX` - Excludes DirectX, Media Foundation, XAudio, and WinML content. This is useful to substantially cut down on Intellisense entries in non-multimedia apps. Basic 2D graphics remain (GDI, GDI+, WIC).\
`WDL_NO_GL` - Excludes OpenGL.

`WDL_NO_BYVAL_UDT` - Do not use ByVal UDT arguments in interfaces/APIs. Reverts to the previous workarounds from VBx like `LongLong` for `POINT` and separate 32/64 bit defs for GUIDs. Useful for VBx code compatibility.

`WDL_NO_COMCTL` - You can use this flag if you already have an alternative common controls definition set, e.g. tbComCtlLib; it will disable wdAPIComCtl. (Note: WinDevLib has more complete comctl defs than tbComCtlLib, as that project was deprecated and not updated).

`WDL_DLGSH` - This enabled constants from dlg.h. These are extremely uncommon to use, and have very short, generic names likely to cause conflicts, so they're opt-in.

`WDL_NOQUADLI` - Restores the old `LARGE_INTEGER` definition of lo/high Long values.

>[!WARNING]
>The `WDL_NOQUADLI` constant will break alignment on numerous Types; most only on x64, but some on both. 

`WDL_AVOID_INTRINSICS` - Uses the `Interlocked*` APIs that are exported from kernel32.dll (32bit mode only) instead of the static library containing compiler intrinsic versions of those in addition to all the ones not exported and all the 64bit ones.

`WDL_NO_LIBS` - Fully exclude static libraries (currently only Interlocked); mainly intended for comparing current tB versions to Beta 423 where the `Import Library` syntax is not yet supported.

`WDL_NO_DELEGATES` - Do not use Delegate functions in place of function pointers.

`WDL_NO_WS_ALIASES` - Do not use `ws_`prefixes for the short name common word Winsock APIs (`send`, `connect`, `bind`, etc)

`WDL_XAUDIO8` - Use XAudio8 DLLs for XAudio2 APIs (Windows 8)

`WDL_NOMATH` - Exclude built in math helper function (see below). Note: XAudio2 inlined helper functions unavailable when math disabled.

`WDL_ADS_DEFINED` - activeds.tlb is referenced, enable interfaces using its contents.

>[!IMPORTANT]
>Currently flags are not inherited from the main project, so the only way to use these is to set them in the compiler flags for WinDevLib.twinproj then build a custom twinpack.

#### Custom Helpers
In addition to coverage of common Windows SDK-defined macros and inlined functions, a small number of custom helpers are provided to deal with Windows data types and similar not properly supported by the language. These are:

`Public Function GetMem(Of T)(ByVal ptr As LongPtr) As T` - A generic to dereference a pointer into any type. The native `CType(Of )` allows dereferencing to UDTs, but this helper allows instrinsic types in addition to UDTs, and is used the same way.

`Public Function DCast(Of T, T2)(v As T2) As T` - Direct Cast: Copies the data of v into any type, without modification, so no overflows, and possible to e.g. go from `LongLong` to `POINT`, with `Dim pt As POINT = DCast(Of POINT)(SomeLongLong)`

`Public Function toType(Of T)(ParamArray fields() As Variant) As T` - Makes a UDT from a list of arguments. Only numeric types are currently supported. You must currently insert any padding bytes yourself.

`Public Type CTypeHelper(Of T)` / `Public Type TType(Of T)` - These are helpers for the `CType(Of )` operator, intended to allow a pointer to refer to any type, not just a UDT. For example, if you have only a pointer to an array of Single, you could pass it to a ByRef As Single argument with `CType(Of TType(Of Single))(ptr).x` and the API would still be able to access all members just like f(0).

`Public Function LPWSTRtoStr(lPtr As LongPtr, Optional ByVal fFree As Boolean = True) As String`\
Converts a pointer to an LPWSTR/LPCWSTR/PWSTR/etc to an instrinsic `String` (BSTR)\
`Public Function LPSTRtoStr(lPtr As LongPtr, Optional ByVal fFree As Boolean = True) As String`\
Converts a pointer to an ANSI (CP_ACP) LPSTR/LPCSTR/PSTR/etc to an instrinsic `String` (BSTR)\
`Public Function LPUTF8StrToStr(lPtr As LongPtr, Optional ByVal fFree As Boolean = True) As String`\
Converts a pointer to a UTF-8 string to an instrinsic `String` (BSTR)

`Public Function WCHARtoSTR(aCh() As Integer) As String`\
Converts an Integer array of WCHARs to a tB String (BSTR).

`Public Function UtfToANSI(sIn As String) As String`\
Converts a Unicode string to ANSI. This function is `[ConstantFoldable]` -- it can be used to create strings resolved at compile time and stored as constants; this technique was developed to use ANSI strings in kernel mode, where the APIs that handle a normal `String` cannot be used.

`Public Function VariantLPWSTRtoSTR(pVar As Variant, pOut As String) As Boolean`\
Retrieves a tB-style String from a VT_LPWSTR Variant. Returns False if pVar is a null pointer, or the Variant is not a VT_LPWSTR, or PropVariantToStringAlloc returns a nullptr.

`Public Function VariantUI4ToI4(pvar As Variant, pOut As Long) As Boolean`\
Get a regular `Long` from a `Variant` containing an unsupported unsigned long type.

`Public Function ChrW2(ByVal AscW2 As Long) As String`\
An alternative for `ChrW` that supports certain extended Unicode characters.

`Public Function DecToBin(ByVal nNumber) As String`\
`Public Function BinToDec(ByVal nBinary As String) As Long`\
Convert between binary and base-10.

`Public Function GetSystemErrorString(lErrNum As Long, Optional ByVal lpSource As LongPtr = 0) As String`\
`Public Function GetNtErrorString(lErrNum As Long) As String`\
Retrieve descriptions of `HRESULT` and `NTSTATUS` error codes, respectively.

`Public Function VariantSetType(pvar As Variant, [TypeHint(VARENUM)] ByVal vt As Integer, [TypeHint(VARENUM)] Optional ByVal vtOnlyIf As Integer = -1) As Boolean`\
Sets a Variant to the specified type without any alteration to the data. vtOnlyIf will abort the change and return False if the original type is other than specified. This should only be used when `VariantChangeType` is not applicable, and only with full understanding of consequences like automation errors if you attempt to use intrinsic operations on unsupported types; e.g. if you set the type to `VT_UI4`, then `CLng()` will raise a 'type unsupported' runtime error.

`Public Function PointerAdd(ByVal Start As LongPtr, ByVal Incr As LongPtr) As LongPtr`\
`Public Function UnsignedAdd(ByVal Start As Long, ByVal Incr As Long) As Long`\
`Public Function UnsignedAdd(ByVal Start As Integer, ByVal Incr As Integer) As Integer`\
`Public Function UnsignedAdd(ByVal Start As LongLong, ByVal Incr As LongLong) As LongLong`\
Perform addition as if `Start` and `Incr` were unsigned, returning an unsigned result. Important for large address aware operations in 32bit.'

`Public Function SwapVtableEntry(pObj As LongPtr, EntryNumber As Integer, ByVal lpFN As LongPtr) As LongPtr`\
This is the common vtable redirection helper function rewritten to support both 32 and 64bit operations.

`Public Function PointToLongLong(pt As POINT) As LongLong`\
`Public Function PointToLongLong(ByVal ptx As Long, ByVal pty As Long) As LongLong`\
`Public Function PointToLongLong(ByVal ptx As Integer, ByVal pty As Integer) As LongLong`\
`Public Function PointFToLongLong(pt As POINTF) As LongLong`\
`Public Function PointFToLongLong(ptx As Single, pty As Single) As LongLong`\
`Public Function PointSToLong(pt As POINTS) As Long`\
`Public Function SizeToLongLong(z As SIZE) As LongLong`\
`Public Function SizeToLongLong(ByVal cx As Long, ByVal cy As Long) As LongLong`\
`Public Function toPOINT(ByVal x As Long, ByVal y As Long) As POINT`
`Public Function toPOINTF(ByVal x As Long, ByVal y As Long) As POINTF`
`Public Function toSIZE(ByVal cx As Long, ByVal cy As Long) As SIZE`\
Functions for converting POINT and SIZE types or coords to Long or LongLong for methods requiring them to be  passed ByVal (though WDL itself now uses ByVal UDTs where approprite as tB now supports them).

`Public Function CUIntToInt(ByVal Value As Long) As Integer` - Create unsigned Integer from a Long\
`Public Function CIntToUInt(ByVal Value As Integer) As Long` - Convert an Integer to Long as if it were unsigned (&HFFFF = 65536 instead of -1)\
`Public Function CULngToLng(ByVal Value As Double) As Long`\
`Public Function CULngToLng(ByVal Value As LongLong) As Long`\
`Public Function CLngToULng(ByVal Value As Long) As LongLong`\
`Public Sub CLngToULng(ByVal Value As Long, pULng As Double)` 

Math helpers:
```
   Functions: The first column take Double arguments, the second (with f) take Single (float).
   Log10, Log10f   - Base 10 logarithm; native Log is actually Ln 
   Pow, powf       - Power function for easier porting of code from langs w/o x^y.
   Asin, Asinf     - Arcsine
   Acos, Acosf     - Arccosine
   Atan, Atanf     - Arctangent (alias for Atn)
   Sec, Secf       - Secant
   Asec, Asecf     - Arcsecant
   Cosec, Cosecf   - Cosecant
   Acosec, Acosecf - Arccosecant
   Acotan, Acotan  - Arccotangent
   Sinh, Sinhf     - Hyperbolic sine
   Cosh, Coshf     - Hyperbolic cosine
   Tanh, Tanhf     - Hyperbolic tangent
   Sech, Sechf      - Hyperbolic secant
   Cosech, Cosechf - Hyperbolic cosecant
   Cotanh, Cotanhf - Hyperbolic cotangent
   Asinh, Asinhf   - Hyperbolic arcsine
   Acosh, Acoshf   - Hyperbolic arccosine
   Atanh, Atanhf   - Hyperbolic arccotangent
   Asech, Asechf   - Hyperbolic arcsecant
   Acosech, Acosechf - Hyperbolic arccosecant
   Acotanh, Acotanhf - Hyperbolic arccotangent
```

### Guide to switching existing code to WinDevLib

#### API definition differences
This section applies both to API calls and type library interface methods.

1) Convert `Currency` to `LongLong` for interfaces and APIs: It's no longer neccessary to worry about multiplying and dividing by 10,000 since tB supports a true 64bit integer type in both 32bit and 64bit mode. So this change is ultimately for the better, but existing codebases will have had to have used `Currency` for all interfaces and oleexp APIs expecting a 64bit integer.

2) Optional UDTs no longer use `As Any`. If you see errors like `Validation of call to 'CreateFile' failed.  Argument for 'lpSecurityAttributes': cannot coerce type 'Long' to 'SECURITY_ATTRIBUTES'`, this is an example of the issue. twinBASIC supports substituing `ByVal vbNullPtr` or any `LongPtr` for a UDT (the `ByVal` is now required), so WinDevLib can use the proper type while still permitting you to pass the equivalent of `ByVal 0`.   
  
   Example:  
  
   VB6:  
   ```vba
   Public Declare Function CreateFileW Lib "kernel32" (ByVal lpFileName As Long, ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, lpSecurityAttributes As Any, ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As Long) As Long

   hFile = CreateFileW(StrPtr("name"), 0, 0, ByVal 0, ...)
   ```
   twinBASIC:
   ```vba
   Public Declare PtrSafe Function CreateFileW Lib "kernel32" (ByVal lpFileName As LongPtr, ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, lpSecurityAttributes As SECURITY_ATTRIBUTES, ByVal    dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As LongPtr) As LongPtr

   hFile = CreateFileW(StrPtr("name"), 0, 0, ByVal vbNullPtr, ...)
   '---or---
   Dim pSec As SECURITY_ATTRIBUTES
   Dim lPtr As LongPtr = VarPtr(pSec)
   hFile = CreateFileW(StrPtr("name"), 0, 0, ByVal lPtr, ...)
   ```

3) ByVal UDTs are supported in newer twinBASIC versions and are used in all cases in this package if used with tB Beta 896 or newer. So in some cases you may see a 'wrong number of arguments' error where for example a ByVal `POINT` or `SIZE` was split into two ByVal `Long`s. You'd now use the proper type.

4) String vs Long(Ptr) in APIs with both ANSI and Unicode versions: Most VB programs are written with ANSI versions of APIs being the default. **This is not the case with WinDevLib**. APIs are Unicode by default-- i.e. they use the W, rather than A, version of APIs e.g. `DeleteFile` maps to `DeleteFileW` rather than `DeleteFileA`. The A and W variants use String/LongPtr, and in almost all cases, the mapped version uses `String` with twinBASIC's `DeclareWide` keyword-- this disables Unicode-ANSI conversion. Since this is automatic, you generally don't need to make any changes; you can still use `String` without `StrPtr` or any manual Unicode <-> ANSI conversion. Note this usually only applies to strings passed as input, you'll need to update any externally allocated strings returned as a pointer, where you previously used e.g. `lstrlenA`, to use `lstrlenW` and Unicode handling in general. 

   All APIs are provided, as a minimum, as the explicit W variant, and an untagged version that maps to the W version. Most ANSI variants are also included, but code should use Unicode wherever possible.

   UDTs used by these calls are also supplied in the same manner, the W variant, an untagged variant that's the same as the W version, and in some cases, an A version. UDTs always use `LongPtr` for strings, even the untagged versions for `DeclareWide`. 

   If you have any doubts about which API is being called, twinBASIC will show the full declaration when you hover your cursor over the API in your code.

   Special thanks to GCUser99 for helping normalize API declaration in this project. 👍

5) Member names in UDTs have in almost all cases use their official SDK names, even where VB6 programmers traditionally used others. If you encounter errors where UDT members are missing, check the definition to see if the name has changed. This may also happen where unions are worked around in different ways.
   
6) **CURRENTLY N/A DUE TO BUGS** Callbacks that were previously LongPtr now expect a delegate function in many cases. A delegate is a typed function pointer defined with the correct prototype for the function it references. For compatibility these function the same way as previously and you need not make any changes, it's merely a better, easier way of defining callbacks that's also much closer to the C/C++ source. tB may show a warning, but it can be turned off.\
To use these, you can view the definition then make a regular function with that name and those arguments. See the [twinBASIC documentation overview of delegates](https://github.com/twinbasic/documentation/wiki/twinBASIC-Features#delegate-types-for-call-by-pointer) for more details and examples of using this new feature.

> [!TIP]
> Reminder: `Nothing` can be used in place of an interface where WinDevLib has the interface as an argument but another signature used `Long`/`LongPtr`


> [!NOTE]
>  This is just for using WinDevLib-- you'll likely have a lot more changes to make if you want to make your project x64 compatible. 


#### oleexp type library issues

WinDevLib started as a project to replace my VB6 COM interface type library, oleexp.tlb. This is still probably the most common use case. WinDevLib presented the best opportunity there would be to ditch some olelib legacy baggage. It's fairly simple to move your VB6 projects to WinDevLib, just follow these steps:

The following steps apply only if you're converting code that previously relied on my oleexp.tlb project:
 
1) Replace oleexp.IUnknown with IUnknownUnrestricted. WinDevLib keeps this separate due to the major issues with conflicts with the former approach. If your project has IUnknown *without* oleexp. in front of it, **do not** replace those, as it's not referring to oleexp. 

2) After you've done that, you can now go ahead and simply delete all remaining instances of `oleexp.` (including the .). 

##### Issues specific to oleexpimp.tlb

There's 'WinDevLib for Implements' (WinDevLibImpl.twinpack/.twinproj) as well, but you'll note it has substantially fewer interfaces than oleexpimp.tlb. This is because there's two reasons for an interface to have an alternate version: It uses `[Preservesig]` on one or more methods, or it uses `As Any`. twinBASIC allows using `Implements` with `As Any` by replacing it with `As LongPtr` (which is what the alternate versions do). So many interfaces were in oleexpimp.tlb for this latter reason, and subsequently are *not* included in WinDevLibImpl as it's not neccessary.

If you find an oleexpimp.tlb interface is not in WinDevLibImpl, you will be able to use the one from WinDevLib, simply make sure `As Any` is changed to `As LongPtr`. 

tB has announced plans to support `[PreserveSig]` in implemented interfaces in the future; when that happens WinDevLibImpl will be deprecated.

>[!IMPORTANT]
>There currently seems to be an issue with using WinDevLib and WinDevLibImpl together if the versions differ. If you're using WinDevLibImpl, ensure you update it every time WinDevLib is updated.

#### Scope of coverage

The goal of the API coverage in WinDevLib is to provide the kind of programming experience you'd get in C/C++ by including windows.h and many of the more common feature sets like DirectX and GDIPlus. However even the 15,000+ APIs are just scratching the surface of the total Windows API set, and due to the low quality of automated conversion, even by Microsoft themselves (see: Win32API_PtrSafe.txt), I'm not interested in simply feeding headers or metadata through a conversion utility or using a database, so instead WinDevLib is focused on the most commonly used features in the major system DLLs. This should cover about 99.99% of the Win32 APIs/interfaces an app is likely to use.

Current coverage is already quite extensive, spanning hundreds of Windows SDK header files. Anything not currently included can be added by request or as time goes on and coverage is expanded. For details, see [COVERAGE.md](COVERAGE.md). Contributions are also welcome. They must be within the scope described above and conform to WinDevLib standards. For more information see [CONTRIBUTING.md](CONTRIBUTING.md)

 
### Updates

**Update (v9.5.780, 30 Dec 2026):**
- Added public constants for the WinDevLib package version: WINDEVLIB_MAJOR, WINDEVLIB_MINOR, and WINDEVLIB_BUILD. WINDEVLIB_REVISION exists but is unused in public versions; you could use this for custom builds.
- Direct3D 8 and D3DX8 were 32bit only, so unlike some other components in dx8vb.dll WDL couldn't offer a 64bit upgrade; now it can:  
  I've forked and created a custom build of https://github.com/crosire/d3d8to9, found at https://github.com/fafalone/d3d8to9, that transparently replaces D3D8 with a translation layer to D3D9.
  WinDevLib then offers a full re-implementation of D3DX8 and D3DXOF which works under 64bit as well. NOTE: Most names conflict with D3DX9, so all versions for 8 use D3DX8 instead of just D3DX in the interface/type/API name.
  This is still experimental and has only been tested on small demos.
- Add tbs.h 100% (TPM info)
- Update D3D12 content to SDK version 620/preview 722
- WDL_RTL_BYTESWAP functionality has been reversed; Emit() intrinsics are now preferred because the DLL exports are x86-only.
- Add missing No-ByVal-UDT branch for RtlValidProcessProtection/RtlTestProtectedAccess, IDCompositionAnimation
- Implemented ByVal UDT support for IPresentationManager, FwpsOpenToken0, IMFCapturePhotoConfirmation, IAudioSystemEffects3
- Some additional undocumented shell content
- (API Standards, BREAKING CHANGE) Should use ByVal/ByRef (Interface) instead of ByVal LongPtr: SHCreateShellItem, SHMultiFileProperties, IViewObject::SetAdvise/GetAdvise, IDCompositionDevice[2]::CreateTransformGroup, IDCompositionDevice2::CreateTransform3DGroup, ID3D11ShaderReflection::GetConstantBufferByIndex/GetConstantBufferByName/GetVariableByName, ID3D11LibraryReflection::GetFunctionByIndex 
- (API Standards, BREAKING CHANGE) Should use ByRef (Type) instead of ByVal LongPtr: StrRetToBuf[A,W], RegQueryInfoKey[A,W], RtlImageRvaToVa, GetXStateFeaturesMask, SetXStateFeaturesMask, RtlDestroyQueryDebugBuffer, DbgUiWaitStateChange, CryptUIWizFreeDigitalSignContext, CryptAcquireCertificatePrivateKey, CertFreeCertificateContext, IPropertyBag2_Write_Proxy, IAudioClient::Initialize, IAudioClient3::InitializeSharedAudioStream, IHardwareAudioEngineBase::SetEngineDeviceFormat, IPerChannelDbLevel::SetLevelAllChannels
- (API Standards, breaking change) CallWindowProc[A,W], SendDriverMessage, winmm *Driver calls, lParam should be As Any since it doesn't typically point back into tB code
- (API Standards, breaking change) ITypeInfo.CreateInstance and Invoke aren't hard coded to IDispatch in the SDK, so they use Any now. Additional, Invoke's pVarResult member is now the proper ByRef Variant. The old version will remain available as ITypeInfoDisp. Also, CreateInstance's first argument should be ByVal As IUnknown instead of ByRef As Any.
- (API Standards, breaking change) Some type member names changed to match SDK/WDK
- (Breaking change) GET_POINTERID_WPARAM, GET_DEVICE_LPARAM and GET_MOUSEORKEY_LPARAM now just return Long for better compatibility with their usage; previously you'd need to almost always wrap them with CIntToUInt.
- (Bug fix) Missing method: ICompositionFramePresentStatistics, IMFMediaEngineVideoRendererEffect
- (Bug fix) Missing argument: CM_Open_DevNode_Key[_Ex], IPolicyConfig[Vista]::Get/SetPropertyValue
- (Bug fix) Missing member: SERVERSILO_DIAGNOSTIC_INFORMATION, COPYFILE2_INFO_ERROR, D3DLVERTEX, WICImageParameters (No-DirectX branch)
- (Bug fix) Extra argument: GetStringType[W] (note: yes, the -W arguments differ from -A), HttpQueryRequestProperty
- (Bug fix) Incorrect alias: SetWindowLongPtrA (32bit), SetClassLongPtrW (32bit), InitiateSystemShutdown, InitiateSystemShutdownEx
- (Bug fix) HBITMAP_UserSize* functions are exported by ole32.dll, not oleaut32.dll.
- (Bug fix) HtmlHelp[A,W] are exported from hhctrl.ocx
- (Bug fix) Coding error: SECURITY_MANDATORY_LABEL_AUTHORITY, IDListContainerIsConsistent, IsPropVariantString, IsVariantString, InitVariantFromDispatch, InitVariantFromIDList, FILE_ID_128_IS_INVALID, MAKE_INVALID_FILE_ID_128, LdrNameOrIdFromResourceEntry, TpInitializeCallbackEnviron, RtlConvertLongToLuid, D3D_SET_OBJECT_NAME_N_W, D3D_SET_OBJECT_NAME_A, WLAN_API_*, NETIO_SUCCESS, DNS_TEXT_RECORD_LENGTH, IS_SPECIAL_OID_INFO_ALGID, MFGetAttributeString, Pack2UINT32AsUINT64, MakeARGB, XMASWAP2BYTES, XACT3DApply
- (Bug fix) RTM_ macro implementations were all marked Private; several had coding errors, most took a struct as ByVal LongPtr instead of ByRef.
- (Bug fix) InitVariantFromString completely differs from the PropVariant version (VT_BSTR vs VT_LPWSTR for starters), but it re-used that code.
- (Bug fix) Union substitute padding incorrect: MMTIME, PROCESS_DEVICEMAP_INFORMATION_EX, DHCP_OPTION_SCOPE_INFO
- (Bug fix) Union substitute array size incorrect: EVENT_TRACE_PROFILE_ADD_INFORMATION_V2
- (Bug fix) Argument type incorrect: HtmlHelpA, VectorFromBstr, GetLongPathNameTransacted[A,W], IDWriteTextAnalysisSink::SetLineBreakpoints, MFPutWorkItemEx[2], MFPutWaitingWorkItem, MFScheduleWorkItemEx, IOleUndoManager::DiscardFrom/UndoTo/RedoTo, CreateOleAdviseHolder, D3DDisassemble10Effect, IPlayToSourceClassFactory::CreateInstance, IDefaultFolderMenuInitialize::Initialize, IFrameworkInputPane::Advise, IMediaObject::Get/SetInputMaxLatency, IVMRImageCompositor::CompositeImage
- (Bug fix) Member type incorrect: VM_COUNTERS_EX2.SharedCommitUsage, ICreateTypeInfo::SetFuncAndParamNames, BITMAPINFO.bmiColors, FILE_DIRECTORY_INFORMATION Time members, SYSTEM_OBJECT_INFORMATION.NameInfo, DMO_OUTPUT_DATA_BUFFER.rtTimestamp/.rtTimelength
- (Bug fix) Constant type incorrect: AUDIO_MIN_FRAMERATE, AUDIO_MAX_FRAMERATE, DS3D_MINCONEANGLE, DSFXCHORUS_PHASE_MIN/MAX, DSFXFLANGER_PHASE_MIN/MAX
- (Bug fix) Argument should be ByRef: CM_Get_Next_Res_Des[_Ex], SetThreadToken, ScriptFreeCache, ScriptShape, ScriptPlace, ScriptTextOut, ScriptGetCMap, ScriptGetGlyphABCWidth, ScriptGetFontProperties, ScriptCacheGetHeight, ScriptShapeOpenType, ScriptPlaceOpenType, ScriptGetFontScriptTags, ScriptGetFontLanguageTags, ScriptGetFontFeatureTags, ScriptGetFontAlternateGlyphs, ScriptSubstituteSingleGlyph, ScriptPositionSingleGlyph, IOleInPlaceSite::GetWindowContext (No-ByVal-UDT branch only), NtOpenJobObject, IDWriteFactory::CreateFontFace, HttpOpenRequest[A,W], DnsQuery[A,W,UTF8], HttpPrepareUrl, NCryptUnprotectSecret, OpenPersonalTrustDBDialogEx, IMediaObject::GetInputMaxLatency, IMFContentDecryptionModuleFactory::CreateContentDecryptionModuleAccess, MFCreatePresentationDescriptor, MFCreateStreamDescriptor
- (Bug fix) Argument should be ByVal SetupScanFileQueue[A,W], PdhSetCounterScaleFactor, PdhGetDataSourceTimeRangeH, PdhSetLogSetRunID, SHCreateItemFromRelativeName, WSASetEvent
- (Bug fix) Return type incorrect: CreateTypeLib ([PreserveSig(False)] variant), RUNTIME_REPORT_TYPE_TO_MASK, WaitForPrinterChange, INetworkListManager::GetNetworkConnection
- (Bug fix) Should be a Sub: SHGetSettings, MapGenericMask
- (Bug fix) Should not be a Sub: UrlCombine[A,W], UrlCanonicalizeA[A,W]
- (Bug fix) Return type incorrect: FindExecutable[A,W], CopyAcceleratorTable[A,W], GetMenuBarInfo, SetupCloseFileQueue
- (Bug fix) Use of ANSI type in Unicode item: GCP_RESULTSA.lpGlyphs, WKSTA_INFO_101.wki101_lanroot, ACTRL_ACCESS_ENTRYW
- (Bug fix) Use of Unicode type in ANSI item: EnumPrinterDataExA, IDXGIInfoQueue::AddMessage, DnsReplaceRecordSetA, DnsModifyRecordsInSet_A
- (Bug fix) OUTLINETEXTMETRICA string members are offsets, not regular strings, so should use LongPtr to avoid inappropriate frees.
- (Bug fix) Value incorrect: MSV1_0_PACKAGE_NAMEW_LENGTH, LSAD_AES256_ENC, MAC_KEY_STRING_LENGTH, HHWIN_PROP_NO_TOOLBAR, RGB_GAMMA_MIN, MAX_FOREST_TRUST_BINARY_DATA_SIZE, IDCARETTIMER, ID_TME_TIMER, POWER_INFORMATION_BBR_DIRECT_ACCESS_REQUEST_CATEGORY_MASK_RAW, IMAGE_ARCHIVE_START, IMAGE_ARCHIVE_END, IMAGE_ARCHIVE_PAD, SYSTEM_STORE_REGISTRATION_INFORMATION_VERSION, IID_ID3D12CommandQueue1, IID_ID3D12StateObjectDatabase, D3DCOMPILE_OPTIMIZATION_LEVEL3, EAP_MAX_TYPES, URLACTION_NETWORK_CURR_MAX, NL_MAX_METRIC_COMPONENT, CRED_TARGETNAME_ATTRIBUTE_CACHEDINTERACTIVE_LENGTH, CRED_TARGETNAME_ATTRIBUTE_REMOTEINTERACTIVE_LENGTH, CRED_TARGETNAME_ATTRIBUTE_NETWORKCLEARTEXT_LENGTH, CRED_TARGETNAME_ATTRIBUTE_NETWORK_LENGTH, CRED_TARGETNAME_ATTRIBUTE_SERVICE_LENGTH, CRED_TARGETNAME_ATTRIBUTE_INTERACTIVE_LENGTH, CRED_TARGETNAME_ATTRIBUTE_BATCH_LENGTH, CRED_TARGETNAME_ATTRIBUTE_NAME_LENGTH, CRED_TARGETNAME_ATTRIBUTE_TARGET_LENGTH, CRED_TARGETNAME_LEGACYGENERIC_NAMESPACE_LENGTH, CRED_TARGETNAME_DOMAIN_NAMESPACE_LENGTH, CRED_SESSION_WILDCARD_NAME_LENGTH, CREDUI_MAX_PACKED_CREDENTIALS_LENGTH, CERT_CHAIN_MAX_URL_RETRIEVAL_BYTE_COUNT_DEFAULT, CERT_CHAIN_OCSP_VALIDITY_SECONDS_DEFAULT, CRYPTNET_URL_CACHE_DEFAULT_FLUSH_EXEMPT_SECONDS_DEFAULT, CRYPTNET_PRE_FETCH_MAX_MAX_AGE_SECONDS_DEFAULT, CRYPTNET_PRE_FETCH_MIN_OCSP_VALIDITY_PERIOD_SECONDS_DEFAULT, IID_IMFMediaEvent, IID_IVMRVideoStreamControl, AudioObjectType_BottomBackLeft, WAVE_FORMAT_XMA
- (Bug fix) Constant type incorrect: TOUCHPREDICTIONPARAMETERS_DEFAULT_LATENCY/_SAMPLETIME/_USE_HW_TIMESTAMP, RECOVERY_MAX_PING_INTERVAL, XAUDIO2_DEFAULT_FILTER_ONEOVERQ
- (Bug fix) Name typo or incorrect: URL_PART_PASSWORD (was URL_PART_PASSshort), ITypeLib::GetTypeInfoOfGuid (was GetTypeInfoOfIID), TLIBATTR/CUSTDATAITEM/TYPEATTR.guid (was .iid), RTL_USER_PROCESS_PARAMETERS.CurrentDirector(i)es, ID3D12ShaderReflection::GetNumInterfaces(lots), IP_ADAPTER_WINS_SERVER_ADDRESS_LH (was _XP), WSADATA.lpVendorInfo (was lpVenderInfo), IMFCaptureRecordSink::SetOutputByt(e)Stream, IMFCapturePhotoSink::SetOutputByt(e)Stream, InputQPSettings.step (was -s)
- (Bug fix) Definition incorrect for x64: OleUIUpdateLinksW, IDXGISwapChain2::GetFrameLatencyWaitableObject, IInternetSecurityManagerEx2::QueryCustomPolicyEx2, IsPenEvent
- (Bug fix) PAGESET_TOLASTPAGE is assigned to a Long so shouldn't be Integer -1.
- (Bug fix) ANSI type/call can't use String due to pointer ownership and/or location: OLEUICONVERTA.lpszUserType/lpszDefLabel, OLEUIPASTEENTRYA.lpstrFormatName/lpstrResultText, OLEUICHANGESOURCEA.lpszDisplayName/lpszFrom/lpszTo; **dozens in wdInternet, for full list see https://github.com/fafalone/WinDevLib/blob/main/BugFixReports/wdInternetANSI.txt **; **dozens in wdAPICrypto, for full list see https://github.com/fafalone/WinDevLib/blob/main/BugFixReports/wdAPICryptoANSI.txt **
- (Bug fix) Should be in kernelbase, not kernel32: QueryInterruptTimePrecise, QueryUnbiasedInterruptTimePrecise, QueryInterruptTime, QueryAuxiliaryCounterFrequency, ConvertAuxiliaryCounterToPerformanceCounter, ConvertPerformanceCounterToAuxiliaryCounter
- (Bug fix) _wcsrev is only exported by msmvcrt, not ntdll.
- (Bug fix) SYSTEM_BOOT_ENVIRONMENT_INFORMATION had the custom bitfield flagset union substitute in the wrong location
- (Bug fix) PROCESS_UPTIME_INFORMATION had the custom bitfield substitute laid out wrong
- (Bug fix) PEB/PEB_XP split of AppCompatFlags to use enum flagset laid out wrong
- (Bug fix) Double indirection should be ByRef LongPtr: SearchPath[A], GetFullPathNameA, GetFullPathNameTransactedA, GetSecurityInfo, IDxcCompilerArgs::AddArguments[UTF8], HlinkCreateShortcut, CredMarshalCredential[A], IEnumDMO::Next, IMFPluginControl::GetPreferredClsidByIndex, IMFTimedTextTrack::GetInBandMetadataTrackDispatchType, IMFMediaKeySession2::get_KeyStatuses, IMFContentDecryptionModuleSession::GetSessionId, IMFContentDecryptionModuleSession::GetKeyStatuses, IMFContentDecryptionModule::GetProtectionSystemIds, IMFContentDecryptionModuleAccess::GetKeySystem
- (Bug fix) PBI_BITFIELD bottom 2/3rds of binary literals one bit off
- (Bug fix) ID2D1LinearGradientBrush and ID2D1RadialGradientBrush.GetGradientStopCollection No-ByVal-UDT branches can't be rewritten as functions because they're `void` methods, random junk would be read as an HRESULT and may trigger an error where none occurred.
- (Bug fix) IDXGIInfoQueue::GetStorageFilter No-ByVal-UDT branch should be a Sub like the main branch
- (Bug fix) IDXGIInfoQueue::PopRetrievalFilter No-ByVal-UDT branch missing [PreserveSig]
- (Bug fix) ID3DInclude should Extend Nothing instead of IUnknown
- (Bug fix) IURLSearchHook2 should Extend IURLSearchHook instead of IUnknown
- (Bug fix) IMFSampleGrabberSinkCallback[2] should extend the interfaces they inherit from instead of repeat their methods (tB allows this on `Implements`)
- (Bug fix) Proper [out] semantics for UIPropertyToInterface
- (Bug fix) WINDEVLIB_LITE missing content in wdInternet.twin, wdD3D.twin, wdDSound, wdXPS.twin and wdOPC.twin
- (Bug fix) XAudio2CutoffFrequencyToOnePoleCoefficient, XAudio2CutoffFrequencyToRadians, D3DRGB/D3DRGBA, QOS_ADD_OVERHEAD and QOS_SUBTRACT_OVERHEAD rounded where C/C++ truncates
- (Bug fix) Missing [PackingAlignment(n)]: WINHTTP_FAST_FORWARDING_STATUS
- (Bug fix) Incorrect custom enum assignment: WlanGetAvailableNetworkList[2]
- (Bug fix) Cannot use As String for argument expecting array of strings: RegisterMediaTypeClass, RegisterMediaTypes
- (Bug fix) DavRegisterAuthCallback, DavGetTheLockOwnerOfTheFile, DavInvalidateCache, DavCancelConnectionsToServer and DavUnregisterAuthCallback should be in davclnt.dll, not netapi32.dll.
- (Bug fix) IN4ADDR_ANY, IN4ADDR_LOOPBACK, IN4ADDR_BROADCAST and IN4ADDR_NONE should be Long constants, not IN_ADDR structs
- (Bug fix) WINHTTP_PROXY_RESULT_ENTRY.ProxyScheme uses the WININET INTERNET_SCHEME enum instead of INTERNET_SCHEME_WINHTTP; INTERNET_STATUS_CALLBACK used the WINHTTP version of status values instead of INET_STATUS_VALUES
- (Bug fix) IOCTL_TCP_QUERY_INFORMATION_EX missing &H
- (Bug fix) Incorrect calling convention: GetOwnerModuleFromPidAndInfo (there was an _stdcall alt but the main was _cdecl; it's _stdcall)
- (Bug fix) HI32, LO32, Pack2UINT32AsUINT64, Unpack2UINT32AsUINT64, PackSize, UnpackSize, PackRatio and UnpackRatio were mistakenly marked Private
- (Bug fix) Use of tag name instead of proper name: ASF_FLAT_PICTURE, ASF_FLAT_SYNCHRONISED_LYRICS (were ASFFlatPicture and ASFFlatSynchronisedLyrics)
- (Bug fix) GdipCreateBitmapFromDirectDrawSurface had a placeholder byref as any for a previously undefined ByVal IDirectDrawSurface7; it's been defined a while now so this has been fixed.
- (Bug fix) GpFillModeAlternate and GpFillModeWinding were deleted as the official names (no Gp-) were already defined. The enum is now an alias.
- (Bug fix) Syntax error when WDL_XAUDIO8 set
- (Bug fix) Overflow from implicit Integer type in constant math: XMA_READBUFFER_MAX_BYTES
- (Bug fix) dxva2trace.h region of wdDXVA, wdMIME, OLE Databases (wdDB.twin), XACT Audio (wdXACT.twin), Windows Parental Controls (wdWPC.twin) and Active IMM (wdActiveIMM.twin) excluded from WINDEVLIB_LITE due to numerous usage of full version content. Kernel Streaming (wdAPIKS.twin) should have been excluded to begin with and now is.
- (Bug fix) Various other minor changes to correct WINDEVLIB_LITE missing items errors
- (Bug fix) Duplicate definitions: ICMP6_ISTYPEINFORMATIONAL and ICMP6_ISTYPEERROR
- (Bug fix) SHLoadLibraryFromItem and SHLoadLibraryFromKnownFolder should return error HRESULTs instead of raising runtime errors
- (Bug fix) SecureZeroMemory should return the pointer instead of nothing
- (Bug fix) GetSystemErrorString and GetNtErrorString used inappropriately small buffers, so some strings that existed would return "" instead.
- (Bug fix) GDI_DIBSIZE/GDI__DIBSIZE used signed Long math, so would overflow on e.g. on 24bit bitmap exceeding 40000 × 20000 where C wouldn't.


**Update (v9.5.778, 13 Dec 2026):**
- NOTE: This is the start of the second pass bugs audit.
- Add neutral-named aliases of IShellLink, ICopyHook, INewShortcutHook, and IExtractIcon along with corresponding IID_ functions
- Changed ULARGE_INTEGER to an alias of LARGE_INTEGER... they're identical 
- (API Standards, BREAKING CHANGE) IShellFolder ParseDisplayName, BindToObject and BindToStorage should use ByVal IBindCtx instead of ByVal LongPtr: Change 0 to Nothing. (or remove ObjPtr to an IBindCtx)
- (API Standards, BREAKING CHANGE) ICustomDestinationList.AppendCategory and AddUserTasks should use ByVal IObjectArray instead of ByVal LongPtr: Change 0 to Nothing. (or remove ObjPtr to an IObjectArray)
- (API Standards, BREAKING CHANGE) IContextMenuSite.DoContextMenuPopup should use ByVal IUnknown instead of ByVal LongPtr
- (API Standards, BREAKING CHANGE) IStorage.SetElementTimes, IMoniker.GetTimeOfLastChange, IPropertyStorage.SetTimes, IRunningObjectTable.NoteChangeTime/GetTimeOfLastChange, STATSTG.atime/ctime/mtime should use FILETIME instead of LongLong
- (API Standards, breaking change) Method names disagree with SDK: IShellView2::SelectAndPositionItem (was IShellView2.SelectItemAndPosition), IShellBrowser.InsertMenusSB (was IShellBrowser.InsertMenuSB), IShellBrowser..RemoveMenusSB (was IShellBrowser.RemoveWindowSB), IDelayedPropertyStoreFactory.GetDelayedPropertyStore (was GetPropertyStore), IOperationsProgressDialog.UpdateLocation(s), ICDBurn.GetRecorderDriveLetter (was ICDBurn.GetRecordedDriveLetter), IShellFolderBand.SetBandInfo(SFB)/.GetBandInfo(FSB), IDockingWindowSite.SetBorderSpace(DW), IBindCtx.RegisterObjectBound/RevokeObjectBound (was IBindCtx.RegisterBoundObject/RevokeBoundObject, IMoniker.ComposeWith (was IMoniker.CompositeWith)
- (API Standards, breaking change) Type members renamed to match SDK: STATDATA, EXCEPINFO
- (Bug fix) IPersistIDList should extend IPersist rather than duplicate its vtable; this was an old VB6 Implements issue not needed in tB
- (Bug fix) For IPropertyStorage::ReadPropertyNames, rewriting as a Function is invalid for count>1.
- (Bug fix) IFileDialog::GetFileName and IPropertyStorage::WritePropertyNames can't use ByRef String for a LPWSTR *
- (Bug fix) Syntax error when No-ByVal-UDT=1 and Win64=1 in IAccPropServer::GetPropValue
- (Bug fix) Duplicate function: IID_IBrowserProgressConnection
- (Bug fix) FSM_STATE enum members all have fsm_ prefixes now; SHUTDOWN was an actual conflict with winsock's shutdown when no-ws-aliases was set; and many of them are short, common names likely to conflict- INIT, NORMAL, etc.
- (Bug fix) Incorrect enum assignment: IQueryAssociations::GetKey/GetData/GetEnum
- (Bug fix) Value incorrect: REC_S_IDIDTHEUPDATES, REC_S_NOTCOMPLETE, REC_S_NOTCOMPLETEBUTPROPAGATE, CMIC_MASK_HASTITLE, CMIC_MASK_FLAG_SEP_VDM
- (Bug fix) Argument should be ByVal: IReconcilableObject.Reconcile, IBriefcaseInitiator.IsMonikerInBriefcase
- (Bug fix) IParseAndCreateItem.GetItem should be ByRef As Any instead of ByVal LongPtr
- (Bug fix) IShellExecuteHookA used a Unicode type; no neutral name alias existed
- (Bug fix) Incorrect default interface for coclass: EnumerableObjectCollection, NetworkPlaces, ImageList, ImageProperties, AttachmentServices, ShellDesktop
- (Bug fix) Name typo: sCLSID_DesktopGa[d]get, MKREDUCE (should be MKRREDUCE-- the SDK itself has this), IPrintDialogCallback::SelectionChange (was -d), LVFOOTERINFO.cchText(Max), LVGROUPMETRICS.crRight (was .crRigth), PUNCTUATION.szPunc(t)uation, DWM(W)A_LAST
- (Bug fix) ScreenSaverIDs enum members had a non-SDK prefix when they're *not* small common words.
- (Bug fix) Name incorrect: MP_POPUPFLAGS should be MENUPOPUPPOPUPFLAGS
- (Bug fix) x64 register storage issue in memset asm
- (Bug fix) Definition incorrect: DLGTEMPLATE
- (Bug fix) Coding error: TreeView_SetExtendedStyle, TreeView_GetItemPartRect; numerous other SendMessage wrapper macros had 0 instead of ByVal vbNullPtr for the lParam
- (Bug fix) REExtendedRegisterClass is only exported by the older, system riched20.
- (Bug fix) Use of ANSI type in Unicode call: ListView_FindItem
- (Bug fix) Return type incorrect: PropSheet_QuerySiblings
- (Bug fix) Many DWORD and COLORREF returning comctl SendMessage wrappers would not properly handle unsigned returns above the signed limit on x64
- (Bug fix) BufferedPaintMakeOpaque should be a Function to return the HRESULT
- (Bug fix) Extra argument: PropSheet_SetWizButtons, NetAddr_GetAddress
- (Bug fix) Common controls notify types cannot use String in ANSI types because the tB code does not own the memory. For embedded types, an alternate ANSI type has been created with LongPtr for strings as well, e.g. TVITEMAPtr. Affected: NMDATETIMESTRINGA, NMDATETIMEWMKEYDOWNA, NMDATETIMEFORMATA, NMDATETIMEFORMATQUERYA, NMLVGETINFOTIPA, NMTBGETINFOTIPA, NMTVGETINFOTIPA, NMHDDISPINFOA, NMTBDISPINFOA, NMTTDISPINFOA, NMTOOLBARA, OFNOTIFYA, NMCOMBOBOXEXA, NMLVDISPINFOA, NMLVFINDITEMA, NMTREEVIEWA, NMTVDISPINFOA, NMTVDISPINFOEXA.
- (Bug fix) For FINDREPLACEA, tB code does own the strings but they must stay allocated after the call returns because the dialog is modeless; these have been changed to LongPtr outright.


**Update (v9.5.776, 11 Dec 2026):**
- NOTE: With this update the initial audit has been completed. Now I'll be commencing a second pass due to a number of error classes not being checked along the way.
- Add oledb.h, oledberr.h, msdatsrc.h - 100%
- Add imapierror.h 100%
- Add legacy HTML Window APIs (mshtmhst.h now 100%); they still work on Win10. Note: One delegate/function pair requires IHTMLWindow2; this is in the mshtml typelib that's already tB-compatible so not duplicated; it's gated by a new compiler constant WDL_MSHTML_DEFINED.
- Added MPR API version neutral name aliases that are selected based on NTDDI_VERSION. (Reminder: tB still lacks passthrough so a custom WinDevLib.twinpack is the only way to set this as of this writing)
- Implemented ByVal UDT support for IDocHostShowUI
- (API Standards, breaking change) IDirectPlay8Address::Duplicate/SetEqual/IsEqual, IMsoComponentManager::FCreateSubComponentManager should use As Interface instead of As LongPtr
- (API Standards, breaking change) FileIOCallbackSetFilePointer and FileIOCallbackGetFileSize used LongLong for LARGE_INTEGER; the former was unimplemented ByVal UDT support
- (Bug fix) Missing method: IActiveScript
- (Bug fix) Member type incorrect: DPN_SERVICE_PROVIDER_INFO, FixupInfo.fixupMsgId, IMimeAddressTable.GetTypes
- (Bug fix) Incorrect InterfaceId: IDirectPlay8Peer, IMsoComponentManager, IControlCenterExperienceManager
- (Bug fix) Member type should be a pointer, not inlined: DPNMSG_SEND_COMPLETE.pBuffers, ROUTER_IKEv2_IF_CUSTOM_CONFIG2.customPolicy, IMEKMS.pKeyList, SPDISPLAYPHRASE.pTokens
- (Bug fix) Missing argument: IESEvent::OnESEventReceived, PFNRASSETCOMMSETTINGS, PIS_SERVICE, AmsiScanBuffer, AmsiScanString, IAVIFile::GetStream, WindowsPromoteStringBuffer
- (Bug fix) Double indirection should be ByRef LongPtr: IATSC_VCT::GetRecordName, IPMT::QueryServiceGatewayInfo, IMimeSecurity2::CreateReceipt, IMimeHeaderTable.GetRowData, IMimePropertySchema.GetPropertyName, IMimeAddressTable.GetFormat, IMimeWebDocument.GetURL and IMimeMessage.GetAddressFormat; IMimeMessageW::AttachURLW, INewsgroupHelp::GetUrl, ISpStreamFormat::GetFormat, ISpDisplayAlternates::GetDisplay, ISpAudio::GetDefaultFormat, ISpRecoContext::GetAudioOptions, ISpRecognizer::GetFormat, ISpPhrase::GetPhrase, ISpRecoResult::Serialize, ISpSerializeState::GetSerializedState, ISpRecoGrammar2::GetRules, IBrowserService2::GetBaseBrowserData/v_MayGetNextToolbarFocus
- (Bug fix) Argument type incorrect: IBDA_SignalStatistics::(numerous), IBDA_DiseqCommand::put_EnableDiseqCommands/put_DiseqUseToneBurst, IDsAdminNewObj::SetButtons, IActiveScriptParse::ParseScriptText, ISpEnginePronunciation.Normalize/GetPronunciations, WCN_VALUE_TYPE_PRIMARY_DEVICE_TYPE.[Sub]Category, IApplicationViewCollection::GetViewForHwnd
- (Bug fix) Value incorrect: DMUS_SEGF_SEGMENTEND, DSGETDC_VALID_FLAGS, DS_DIRECTORY_SERVICE_ALL_VERSIONS, SPVERSION_MASK, all WIM_MSG_* in WimNotificationCodes, MAX_COLOR_CHANNELS, CONTEXT_MENU_ANCHOR, PHOTOACQ_ERROR_RESTART_REQUIRED, SPFEI_FLAGCHECK, ICM_KEYFRAMERATE, IBBM_Last, FACTOID_EMAIL, WSMAN_SHELL_NS_LEN
- (Bug fix) Definition incorrect for x64: DMUS_VARIATIONS_PARAM, DOCHOSTUIINFO, IMimeInternational.Rfc1522Encode, IMimeMessageTree.ResolveURL, IMimeMessageTree.GetBodyProp/SetBodyProp, CMS_RECIPIENT_INFO, WSMAN_PLUGIN_SIGNAL
- (Bug fix) IDirectMusic8 should extend IDirectMusic rather than repeat its vtable.
- (Bug fix) Name typo: DMUS_IO_SEGMENT_HEADER.dwFlags (was DMusicIoSegFlags), RASTUNNELENDPOINT[8].dwType (was dwTType), LINEMESSAGE.[h]Device, FIND_[L]ENGTH, SP_STREAMPOS_ASAP/SP_STREAMPOS_REALTIME (had -S), IXMLHTTPRequest3Callback::OnClientCertificateRequested (had -d)
- (Bug fix) Use of tag name instead of proper name: DMUS_VARIATIONT_TYPES, DMUS_EMBELLISHT_TYPES and DMUS_PATTERNT_TYPES, INK_METRIC_FLAGS (was INKMETRIC_FLAGS), InkSelectionConstants (was ItemSelectionConstants)
- (Bug fix) For DSBROWSEINFOA and DSBITEMA, all path strings should be LongPtr because ADS paths are always Unicode.
- (Bug fix) Strings are ANSI but are API-allocated, so must be LongPtr so tB does not auto-free them: DS_DOMAIN_TRUSTSA and DOMAIN_CONTROLLER_INFOA; FAX_LOG_CATEGORYA, FAX_CONFIGURATIONA, FAX_DEVICE_STATUSA, FAX_JOB_ENTRYA, FAX_PORT_INFOA, FAX_ROUTING_METHODA, FAX_GLOBAL_ROUTING_INFOA, FAX_COVERPAGE_INFOA and FAX_JOB_PARAMA, MIMEPARAMINFO, ADDRESSPROPS, ENUMHEADERROW, ENUMPROPERTY, MESSAGEPROPS, AccountContext
- (Bug fix) ANSI type uses Unicode definition: RASCONNSTATUSA
- (Bug fix) Missing member: RASPPPIP[A,W], PACKET_DESCRIPTION
- (Bug fix) RASAPIVERSION had an extra member duplicating its name due to parser error
- (Bug fix) Extra argument: AmsiScanString, HSTRING_UserFree
- (Bug fix) Array size incorrect: CF_SYNC_ROOT_STANDARD_INFO[_sa]
- (Bug fix) Some issues with conflicts in wdAPIInterlocked; the blocks for tB Beta pre-606 causing them have now been removed as the minimum supported version has been higher for some time now.
- (Bug fix) Coding error: IsWindowsServer, IsActiveSessionCountLimited
- (Bug fix) Numerous Software Licensing APIs are in sppc.dll/spcwga.dll, not slc.dll. (Errors in MSDN)
- (Bug fix) SetupColorMatching[A,W] are in icmui.dll, not mscms.dll.
- (Bug fix) CMGetPS2* APIs should be delegates as they're not exported by system CM DLLs, only 3rd party versions.
- (Bug fix) Incorrect custom enum assignment: WIM_INFO.WimAttributes/WimFlagsAndAttr, WIMMountImageHandle
- (Bug fix) Use of ANSI type in Unicode call: EnumColorProfiles, MimeEditGetBackgroundImageUrl
- (Bug fix) Improper omission of type char for hex literal: S_SURFACE_DISCARDED, VIDEO_CONFIGURE_QUERY
- (Bug fix) Incorrect default interface for coclass: PublishDropTarget, InternetPrintOrdering
- (Bug fix) mshtmcid.h enum inexplicably had a WB prefix (they're not short common words); oleexp.tlb has them without the prefix too. So it's been removed (and 63 additional missing consts added)
- (Bug fix) Duplicate CoClasses: SpObjectToken, SpResourceManager
- (Bug fix) Incorrect alias: MCIWndCreate
- (Bug fix) Argument should be ByVal: IHandwrittenTextInsertion::InsertRecognitionResultsArray (unsupported, tmp LongPtr sub), IBrowserService2::UpdateSecureLockIcon, IApplicationView[14393]::IsEqualByAppUserModelId, 
- (Bug fix) Argument should be ByRef: IApplicationView[14393]::GetRootSwitchableOwner/EnumerateOwnershipTree, IApplicationViewCollection::GetViews[ByZOrder,ByAppUserModelId]
- (Bug fix) Argument should be single indirection, not double: SLIsGenuineLocal
- (Bug fix) Return type incorrect: ISpAudio.EventHandle
- (Bug fix) The MQ* declares were switched to standard, direct declares for mqrt.dll and the wrapper DLL deleted from the repo; MSDN listed only the .lib and since they also failed an export search (turns out the dll doesn't ship with Windows anymore), I assumed it was implemented in the .lib.
- (Bug fix) Definition incorrect: AVISave[A,W]
- (Bug fix) Union substitute padding incorrect: WSMAN_DATA
- (Bug fix) Many appmodel APIs are exported from kernelbase, not kernel32
- (Bug fix) IApplicationView should extend IInspectable, not IUnknown.
- (Bug fix) IExpDispSupport::FindCIE4ConnectionPoint should be FindConnectionPoint
- (Bug fix) Some additional fixes to wdShellUndoc
- (Bug fix) All GDI_ESCAPES constants are now prefixed with esc_ due to conflicts with API names.
- (Bug fix) CMDSETID_MimeEdit/CMDSETID_MimeEditHost string constants changed to CMDSETIDSTR due to conflict with UUID-returning functions of the same name
- (Bug fix) GUID_DSCFX_ strings given _str suffixes due to conflict with UUID-returning functions for them.
- (Bug fix) MOUSE_EVENT is now MOUSE_EVENT_REC due to conflict with API mouse_event
- (Bug fix) Enum WS_HTTP_HEADER_MAPPING renamed eWS_HTTP_HEADER_MAPPING due to conflict with type
- (Bug fix) Duplicate type/alias: MRUINFO, SpObjectToken, SpResourceManager
- (Bug fix) Duplicate constants: Most CONFIGFLAG_ values, all CSCONFIGFLAG_, DWORDLONG_MAX, MSG_Publisher_Name, PAGE_TARGETS_NO_UPDATE, PAGE_TARGETS_NO_UPDATE, RASCCPCA_MPPC, RASCCPCA_STAC
- (Bug fix) Duplicate functions: ICMP4_ISTYPEERROR, all Direct3D 9 UUIDs, all DirectSound interface UUIDs, IS_COMPATIBLE_MMREG_MID, IS_COMPATIBLE_MMREG_PID, REGISTRY_EXTENSION_GUID, RTM_VIEW_*, 

**Update (v9.5.774, 05 Dec 2026):**
- Add missing content from some fully completed features 
- Add audevcod.h, DVDevCod.h (100%)
- Add `memmove` helper, implemented as pure Emit() assembly
- (API Standards, breaking change) IAMWstDecoder did not have a proper ByVal UDT version, only a No-ByVal-UDT version
- (API Standards, breaking change) CREATE_VIRTUAL_DISK_PARAMETERS was approached inconsistently to all other union substitutions; instead of being a single arm of the union, it now defines a union substite array.
- (Bug fix) dbghelp.h/imagehlp.h had architectural problems related to mapping x86A/x86W/x64A/x64W types; the entire file has been rewritten with numerous fixes and changes.
- (Bug fix) Missing argument: glutJoystickFunc, IMemAllocator::GetBuffer
- (Bug fix) Extra argument: SetVirtualDiskInformation, PrepareStreamingWave (x86 No-ByVal UDT branch)
- (Bug fix) Missing method: ISyncMgrConflictResolveInfo
- (Bug fix) Definition incorrect for x64: wglCopyContext, IPin::QueryId, MQRECEIVECALLBACK, ATA_PASS_THROUGH_EX, SCSI_PASS_THROUGH_BUFFERED
- (Bug fix) Argument type incorrect: PFNGLPROGRAMNAMEDPARAMETER4FVNVPROC (glProgramNamedParameter4fvNV), glutInit, glutGetModeValues, SQL_POSITION_TO, SQL_LOCK_RECORD, SQL_REFRESH_RECORD, SQL_UPDATE_RECORD, SQL_DELETE_RECORD, SQL_ADD_RECORD, IDirectDrawMediaSampleAllocator::GetDirectDraw, IDirectDrawMediaSample::GetSurfaceAndReleaseLock, all IAMNetShowConfig booleans, IAMNetworkStatus::get_IsBroadcast, IAMExtendedErrorInfo::get_HasError, IAMNetShowPreroll::get_Preroll, IAMNetShowExProps::GetCodecInstalled, IAMVideoControl::GetMaxAvailableFrameRate, GetStorageDependencyInformation, WTS_PROCESS_INFO_EXA, WTSCLIENTA.ClientAddress, WTS_VALIDATION_INFORMATIONW.License/.HardwareId, MQRECEIVECALLBACK
- (Bug fix) Argument should be ByRef: IReferenceClock::GetTime, ICaptureGraphBuilder[2]::ControlStream, IMediaSample::Get[Media]Time/Set[Media]Time, IMemAllocator::GetBuffer, IMediaStreamFilter::ReferenceTimeToStreamTime/GetCurrentStreamTime, IAMMediaTypeSample::GetTime/SetTime, all IAMNetShowConfig get_ booleans, IAMNetworkStatus::get_IsBroadcast, IAMExtendedErrorInfo::get_HasError, IAMNetShowPreroll::get_Preroll, IAMNetShowExProps::GetCodecInstalled
- (Bug fix) Argument should be ByVal: IAMNetShowExProps::GetCodecInstalled, IMemInputPin::NotifyAllocator, SetVirtualDiskMetadata, WTSSetListenerSecurity[A,W]
- (Bug fix) Double indirection should be ByRef LongPtr: IEncoderAPI::GetParameterValues, IAMStreamConfig::GetFormat/GetStreamCaps, IAMMediaTypeSample::GetMediaType, IMixerOCX::GetStatus, IVdsDrive::QueryExtents
- (Bug fix) Value incorrect: IID_IFilterInfo, IID_IAMChannelInfo, CLSID_CameraUIControl, a number of FHCFG_E_* consts, all STORAGE_MEDIA_TYPE values, WMDM_MAXLEN_PROPERTYNAME
- (Bug fix) Name typo: IID_ICameraUIControl (was _II), AM_AC3_DIALOGUE_LEVE[L], IDiskQuotaUser::GetQuotaThreshold (was GetQuotaThreashold), WTSINFOA.OutgoingCompressedBytes (should by By; error in SDK), IKsPropertySet.QuerySupport[ed], KS_SIZE_MPEGVIDEOINFO2 (was KS_SIZE_MPEG1VIDEOINFO2)
- (Bug fix) AMExtendedSeekingCapabilities for some reason had e.g. CanSeek for AM_EXSEEK_CANSEEK, and 'None' which should have been generally disallowed.
- (Bug fix) Extra member: CREATE_VIRTUAL_DISK_PARAMETERS_V1
- (Bug fix) Union substitute padding incorrect: RAW_SCSI_VIRTUAL_DISK_PARAMETERS, PARTITION_INFORMATION_EX_MBR
- (Bug fix) Union substitute array size incorrect: PROTOCOLCOUNTERS, WMDM_PROP_DESC, KS_VIDEOINFO, PARTITION_INFORMATION_EX, SET_PARTITION_INFORMATION_EX, PANEL_QUERY_BRIGHTNESS_RANGES
- (Bug fix) Union substitute array should use different type for alignment: GNSS_AGNSS_INJECT
- (Bug fix) SURFACE_VIRTUAL_DISK_VERSION was defined as a constant instead of an enum (invalid syntax)
- (Bug fix) Coding error: XMA2FillFormatEx, XACT3DCalculate, PrepareStreamingWave, DEFINE_KSPROPERTY_ITEM
- (Bug fix) Most WTS ANSI types cannot use String as they are externally allocated
- (Bug fix) Incorrect DispId: IUPnPDevice.FriendlyName/IconUrl/Services
- (Bug fix) Methods out of order: IKsPropertySet
- (Bug fix) KSDATAFORMAT/KSDATARANGE have an alignment LongLong as a union arm, but with the inlined types it would be a major downgrade to shift to an array substitute, so for now manual padding has been inserted into all the types that inline these.
- (Bug fix) MF_MDL_SHARED_PAYLOAD_KEY EUS member coding error
- (Bug fix) Use of tag instead of name: KS_MPEGAUDIOINFO (was KS_MPEAUDIOINFO)
- (Bug fix) DISK_DETECTION_INFO, the union was actually of a single struct so both members are now included instead of a substitute array
- (Bug fix) PANEL_SET_BRIGHTNESS is a similar situation as the previous item; the other non-struct union member was added as a EUS block (Experimental Union Substitution)
- (Bug fix) Member type incorrect: NVMEIdentifyStruct
- (Bug fix) DRIVEATTRIBUTE should have [PackingAlignment(1)]

**Update (v9.5.772, 27 Nov 2026):**
- Add missing content from some fully completed features 
- (API Standards, breaking change) DML_BINDING_TABLE_DESC and IBackgroundCopyFile5::SetProperty should not have used primitives in place of structs containing only those primitives
- (API Standards, breaking change) Member name changed to match SDK: BITS_FILE_PROPERTY_VALUE.String, WINBIO_IDENTITY.Type
- (API Standards, breaking change) Enums improperly using tag names: WBEM_LOCKING_FLAG_TYPE (was WBEM_LOCKING), SWbemAnalysisMatrixList/SWbemAssocQueryInf (had leading underscores)
- (API Standards, breaking change) Should use ByVal As Interface instead of ByVal As LongPtr: INetSharingManager::INetSharingConfigurationForINetConnection/NetConnectionProps
- (Bug fix) Return type incorrect: IOpcCertificateEnumerator::GetCurrent
- (Bug fix) Argument should by ByRef: IOpcSignatureReference/IOpcSignatureRelationshipReference/IOpcSignaturePartReference ::GetDigestValue, IOpcSignatureCustomObject::GetXml, IOpcDigitalSignature::GetNamespaces,GetSignatureValue,GetSignatureXml
- (Bug fix) Member should be a pointer, not inlined: DML_ACTIVATION_HARD_SWISH_OPERATOR_DESC, BLUETOOTH_SELECT_DEVICE_PARAMS.prgClassOfDevices
- (Bug fix) Name typo: DML_RNN_OPERATOR_DESC/DML_LSTM_OPERATOR_DESC/DML_GRU_OPERATOR_DESC .Re(c)urrenceTensor
- (Bug fix) Union substitute padding incorrect: SdpQueryUuid[Union], EapCredential[TypeData], WINML_VARIABLE_DESC, TRIGGER_TYPE_UNION
- (Bug fix) Union substitute array size incorrect: EAP_METHOD_PROPERTY_VALUE
- (Bug fix) Union substite requires different datatype for alignment: SDP_ELEMENT_DATA, DSTORAGE_DESTINATION, DSTORAGE_ERROR_FIRST_FAILURE (also x86 size incorrect)
- (Bug fix) Double indirection should be ByRef LongPtr: IBackgroundCopyJob1::AddFiles, IBackgroundCopyFile6::GetFilledFileRanges, ICredentialProvider::GetFieldDescriptorAt
- (Bug fix) Incorrect method definitions: ITaskNamedValueCollection
- (Bug fix) Argument type incorrect: IDStorageQueue2::GetCompressionSupport, DStorageCreateCompressionCodec, ITriggerCollection.Item, IActionCollection.Item, IWbemPathKeyList::MakeSingleton
- (Bug fix) Missing method: IRunnableTask, IRtwqAsyncResult
- (Bug fix) DAILY and WEEEKLY types had padding that should have been in the union substitute they're used in
- (Bug fix) CoClass Task/[s]CLSID_Task should be CTask/[s]CLSID_CTask
- (Bug fix) Macro implementations IS_OPC_CONFORMANCE_ERROR and IS_ZIP_CONFORMANCE_ERROR use & instead of And, fail in LITE mode; also should return Boolean for clarity
- (Bug fix) WbemBackupRestore coclass should use IWbemBackupRestoreEx as its default interface; DirectManipulation[Shared]Manager should have IDirectManipulationManager
- (Bug fix) Value incorrect: EAP_GROUP_MASK, BLUETOOTH_AUTHENTICATION_METHOD_*, NAP_MASK, DSTORAGE_STAGING_BUFFER_SIZE_32MB
- (Bug fix) Coding error: IsBthLEUuidMatch improper sign extension
- (Bug fix) RTWQASYNCRESULT should have a pVtable member to stand in for its currently inexpressible inheritance from IRtwqAsyncResult.
- (Bug fix) Use of String for LPWSTR without DeclareWide: FilterAttach[AtAltitude], FilterDetach
- (Bug fix) Definition incorrect for x64: ICredentialProviderCredentialEvents::SetFieldBitmap

**Update (v9.5.770, 23 Nov 2026):**
- Add missing content from some fully completed features 
- IsWindows8Point1OrGreater and tests for a newer version now take a custom optional NoVersionLie argument to match IsWindowsVersionOrGreater
- (BREAKING CHANGE) IMAGE_FILE_MACHINE_* constants are almost always stored in an Integer field, so the enum values in ImageMachineType are no longer coerced to a postive Long. Therefore CIntToUInt is no longer required for comparison-- and will be incorrect in existing code that does use it.
- (API Standards) IWpdSerializer::GetIPortableDeviceValuesFromBuffer should use As Any buffer
- (API Standards) IDirectInput7W::CreateDeviceEx, IDirectInput8[A,W]::CreateDevice, ImageList_CoCreateInstance, SHWeakQueryInterface, SHWeakReleaseInterface, CoGetStdMarshalEx, CoCreateFreeThreadedMarshaler, IMsoComponentManager::FCreateSubComponentManager used LongPtr for COM aggregation punkOuter
- (Bug fix) Value incorrect: SECURITY_MAX_SID_SIZE, sCLSID_PortableDevicePropVariantCollection
- (Bug fix) Missing method: IPortableDeviceContent, IPortableDeviceServiceCapabilities, IEnumPortableDeviceObjectIDs
- (Bug fix) Argument type incorrect: IPortableDeviceServiceCapabilities::GetFormatRenderingProfiles, IWpdSerializer::WriteIPortableDeviceValuesToBuffer, PDXVAHDSW_GetVideoProcessorCaps
- (Bug fix) Argument should be ByVal: IPortableDevicePropVariantCollection::ChangeType, IPortableDeviceUnitsStream::SeekInUnits (w/ No-ByVal-UDT alt)
- (Bug fix) Argument should be ByRef: HidP_SetButtonArray
- (Bug fix) Return type incorrect: DXVA2FloatToFixed
- (Bug fix) Name typos: IPortableDeviceValues (multiple methods), DXVA_Deblock_H264.bbSinternalLeftVert/.bbSinternalTopHorz
- (Bug fix) Coding error: HidP_IsSameUsageAndPage
- (Bug fix) Member should be inlined, not a pointer: HID_INTERFACE_NOTIFY_PNP.i, HID_INTERFACE_HIDPARSE.i
- (Bug fix) Array size incorrect: DXVA_Slice_H264_Long.Weights, DXVA_QMatrix_MJPEG.quantvals
- (Bug fix) DXVA_Status_AV1 should have [PackingAlignment(1)]
- (Bug fix) DXVA2FloatToFixed rounds where C truncates
- (Bug fix) DXVA2FixedToFloat treats Fraction as signed
- (Bug fix) DXVABit and DXVABitMask shift a 16-bit Integer
- (Bug fix) DXVA_FilmGrainChar_H264 used its tag name instead of actual name (was DXVA_FilmGrainCharacteristics)
- (Bug fix) DXVA2_Fixed32TransparentAlpha and DXVA2_Fixed32OpaqueAlpha improperly marked Private
- (Bug fix) IsWindowsVersionOrGreater with NoVersionLie=True incorrect for Windows 8.1 when called from 8.1.

**Update (v9.5.768, 21 Nov 2026):**
- Add missing content from some fully completed features 
- (API Standards) Some DSound struct member names were changed to match SDK
- (Bug fix) Additional corrections to math helpers to match C behavior
- (Bug fix) IDxcResult::GetNumOutputs still had `ThisCall` active in the pre-Beta990 block.
- (Bug fix) ID3DXTextureGutterHelper, ID3DXPRTEngine missing Extends
- (Bug fix) ID3DXFont some members missing [PreserveSig]
- (Bug fix) Extra argument: IDirect3DDevice9.GetIndices, D3DXGetImageInfo*
- (Bug fix) Extra member: DIEFFECT_DX5
- (Bug fix) Return type incorrect: ID3D10ShaderReflectionType::GetDesc, ID3D10BlendState1::GetDesc1, ID3D10ShaderResourceView1::GetDesc1, ID3D10InfoQueue.SetMuteDebugOutput, ID3DXSkinInfo::GetBoneOffsetMatrix
- (Bug fix) Missing alias: D3DXCreateVolumeTextureFromResourceEx
- (Bug fix) String for LPSTR*: IDirectXFileBinary
- (Bug fix) Coding error: D3DVS_VERSION, c_dfDIKeyboard, c_dfDIJoystick2, GET_DIDEVICE_[SUB]TYPE, DIEFT_GETTYPE, DIDFT_GETINSTANCE 
- (Bug fix) Members out of order: D3D10_SHADER_DEBUG_OUTPUTVAR
- (Bug fix) Arguments out of order: DIMAKEUSAGEDWORD
- (Bug fix) Value incorrect: D3DOK_NOAUTOGEN, DSERR_OUTOFMEMORY, DSERR_NOINTERFACE, DSERR_BUFFERTOOSMALL, DSERR_DS8_REQUIRED, DSERR_SENDLOOP, DSERR_BADSENDBUFFERGUID, DSERR_FXUNAVAILABLE
- (Bug fix) D3D10_ENCODE_BASIC_FILTER used & instead of And
- (Bug fix) D3DPS_END/D3DVS_END, D3DX_16F_SIGN_MASK sign extension error
- (Bug fix) ID3DX10Font 32bit No-ByVal-UDT branch still had ByVal UDTs in place of their Single members.
- (Bug fix) D3DCONTENTPROTECTIONCAPS should have [PackingAlignment(4)] on 32bit
- (Bug fix) D3D9X UDTs using String for LPSTR should still use LongPtr as they're also passed Unicode functions
- (Bug fix) Definition incorrect for x64: IDirect3D9[Ex]::GetAdapterMonitor, ID3DXConstantTable::GetBufferPointer, ID3DXConstantTable.GetBufferPointer, ID3DXPatchMesh.LockAttributeBuffer, D3DXBONECOMBINATION.BoneId
- (Bug fix) Argument type incorrect: D3D10_PASS_DESC.pIAInputSignature, ID3DXConstantTable::SetVector[Array], ID3DXRenderToEnvMap::BeginCube, ID3DXPMesh::ClonePMeshFVF,ClonePMesh, ID3DXAnimationController::GetTrackDesc,SetTrackDesc, D3DXGetImageInfoFromFileInMemory, all D3DX declares needing ID3DXPRTBuffer, IDirectSoundFullDuplex::Initialize, IDirectSoundCaptureBuffer::GetCap, IDirectSound3DListener::GetRolloffFactor
- (Bug fix) IDWriteFactory3 method name for overload changed
- (Bug fix) c_dfDI* functions used VarPtr to temp variables that would become invalid
- (Bug fix) IDirectInputDevice8A.GetDeviceInfo and GetEffectInfo take the W structs
- (Bug fix) Incorrect InterfaceId: IDirectInput8A
- (Bug fix) Case incorrect: DirectSoundGetDeviceId Alias
- (Bug fix) DICONFIGUREDEVICESPARAMSA should use LongPtr for String even though it's ANSI as it gets passed to an interface method
- (Bug fix, WinDevLibImpl) IPersistFile/IPersistStream contained IPersist's base method but did not extend it, meaning a QI directly for IPersist would fail if it wasn't implemented too, and if it was, you'd have two different GetClassID implementations.

**Update (v9.5.767, 18 Nov 2026):**
- (Bug fix) NT_SUCCESS regression
- (Bug fix) PALETTERGB while not strictly incorrect did not match C due to differences in tB's RGB() function; it now matches C.
- (Bug fix) _SURROGATE functions still incorrect
- (Bug fix) HasOverlappedIoCompleted incorrect for some values

**Update (v9.5.766, 18 Nov 2026):**
- (Bug fix) NT_ERROR/NT_WARNING/NT_INFORMATION, MAKELONG macro implementations did not properly handle unsigned math.
- (Bug fix) MAKELPARAM, MAKEWPARAM, MAKELRESULT, and POINTTOPOINTS were impacted by the above, but still incorrect for x64; they now have x64 branches so both are correct.
- (Bug fix) MAKELONG and MAKELPARAM were also duplicated in 2 modules in recent WDL versions
- (Bug fix) HRESULT_SEVERITY and SCODE_SEVERITY shifted in the wrong direction
- (Bug fix) GET_APPCOMMAND_LPARAM and GID_ROTATE_ANGLE_FROM_ARGUMENT could overflow with some valid values
- (Bug fix) GET_DEVICE_LPARAM, GET_MOUSEORKEY_LPARAM, GET_FLAGS_LPARAM, GET_X_LPARAM, GET_Y_LPARAM, GET_SC_WPARAM, and GET_WM_COMMAND_ID could overflow on x64
- (Bug fix) GID_ROTATE_ANGLE_TO_ARGUMENT would round where C/C++ truncates
- (Bug fix) MAKELCID, SUBLANGID and LANGIDFROMLCID fail for LANGIDs of &H8000 and above
- (Bug fix) On x64, ULongToHandle sign-extended instead of zero-extended
- (Bug fix) PALETTEINDEX doesn't mask the index to a WORD
- (Bug fix) VarTypeEx sign extension would make VarTypeEx(VT_ILLEGAL)=VT_ILLEGAL False
- (Bug fix) ICMP 'is' functions should return Boolean for clarity
- (Bug fix) SHLoadLibraryFromItem, SHLoadLibraryFromKnownFolder, SHAddFolderPathToLibrary, and SHRemoveFolderPathFromLibrary used Err.LastHResult for methods that returned it as [PreserveSig]
- (Bug fix) SHRemoveFolderPathFromLibrary leaked a pidl
- (Bug fix) CredRemoveLogonTypeFromFlags should be a Sub that modifies its argument instead of returning it
- (Bug fix) Acos, Asec, Acosec and Acotan return wrong values
- (Bug fix) VariantSetTypePtr vtOnlyIf broken
- (Bug fix) InitPropVariantFromStringPtr checked VarPtr of a direct byval ptr
- (Bug fix) ChrW2 incorrect outside of planes 0-1

**Update (v9.5.764, 17 Nov 2026):**
- Added unversioned aliases for the Windows Filtering Platform (fwpvi.h). These respond to the NTDDI_VERSION constant set in conditional compilation. Without that set, it uses the baseline version (Windows Vista+; the lowest used is NTDDI_WIN6). Note twinBASIC still does not, as of this writing, support passthrough of compilation constants, so you'd need to rebuild WinDevLib.twinpack from the .twinproj and import it as a file to use the higher versions for now.
- Add missing content from some fully completed features 
- (Breaking change) D3DPRESENT_PARAMETERS, D3DSURFACE_DESC, and D3DVOLUME_DESC are defined by both D3D8 and D3D9 with different layouts. The D3D9 versions have been renamed to D3D9PRESENT_PARAMETERS/D3D9SURFACE_DESC/D3D9VOLUME_DESC respectively.
- (Bug fix) A number of UIAutomation interfaces (and one accessibility) used ByRef SAFEARRAY when it should be ByVal-- which is currently unsupported (so these functions failed). As a workaround until its supported, they've been changed to ByVal As LongPtr: declare a temporary LongPtr variable, and use `CopyMemory tempVar, ByVal VarPtr(yourArray), LenB(tempVar)`, then pass tempVar.
- (Bug fix) Fixed-array substitute size incorrect: SID
- (Bug fix) Value incorrect: WM_KEYLAST, WM_MOUSELAST, SENSOR_STATE_*, ERROR_SOURCE_PROTHNDLR, IID_IPropertyFrame, CLSIDSTR_QueryAssociations, CLSIDSTR_QueryAssociations, CLSIDSTR_NetworkShare, IIDSTR_IQueryInfo, REGDF_NODETCONFIG, CONFIGFLAG_VERIFY_HARDWARE, SE_APP_SILO_USER_PROFILE_MINIMAL_CAPABILITY, SE_APP_SILO_PROFILES_ROOT_MINIMAL_CAPABILITY, SE_APP_SILO_VOLUME_ROOT_MINIMAL_CAPABILITY, DNS_ERROR_DNSSEC_BASE, GDI_HANDLE_BUFFER_SIZE, MEM_EXECUTE_OPTION_DISABLE, MEM_EXECUTE_OPTION_ENABLE, DDEM_MODEFAILED, FWPM_WEIGHT_RANGE_MAX, FWPM_AUTO_WEIGHT_MAX, FWPM_CONTEXT_IPSEC_INBOUND_RESERVED, CLSID_BackgroundCopyManager1_5, IID_INewWindowManager, IID_IStorageProviderHandler, IID_IThumbnailCachePrimer, IID_IShellDispatch6, IID_IActiveDesktopP, IID_IShellMenu, IID_IPropertyStorage, IID_IShellFolder3, PKEY_Security_EncryptionOwners, PKEY_DeviceInterface_Bluetooth_ProductId, PKEY_DeviceInterface_Bluetooth_VendorId, PKEY_SAM_GroupMembers, sCLSID_CAccPropServices, D3DSI_OPCODE_MASK, ISC_RET_MESSAGES, ISC_RET_DEFERRED_CRED_VALIDATION, ISC_RET_NO_POST_HANDSHAKE_AUTH, ISC_RET_REUSE_SESSION_TICKETS, ISC_REQ_MESSAGES, ISC_REQ_DEFERRED_CRED_VALIDATION, ISC_REQ_NO_POST_HANDSHAKE_AUTH, ISC_REQ_REUSE_SESSION_TICKETS, ASC_REQ_MESSAGES, ASC_REQ_REUSE_SESSION_TICKETS, ASC_RET_MESSAGES, ASC_RET_REUSE_SESSION_TICKETS
- (Bug fix) Name typo: ICoreWebView2PermissionRequestedEventArgs3::Save(s)InProfile, KeyCachedInformatio(n), FILE_DISPOSITION_FLAG_IGNORE_READONLY_ATTRIBUTE, IID[_]IPackagedComSyntaxSupport, [IID_]IInternetThreadSwitch, ITransferMedium[Item], CLSID_DesktopGa[d]get, [P]KEY_SAM_ScriptPath
- (Bug fix) Definition incorrect for x64: SYSTEM_PROCESS_INFORMATION
- (Bug fix) Missing method: ICoreWebView2_25, IDirectDrawSurface4, IDirectDrawSurface7
- (Bug fix) Argument type incorrect: IDirectDrawSurface4/7::GetAttachedSurface, IPsecSaContextSetSpi0, IAccessibleWindowlessSite::QueryObjectIdRanges, IMetaData::GetData, LoadIFilterEx
- (Bug fix) FWPM_FILTER0's chosen union arm only had 4 byte padding instead of 8, misaligning it and the entire struct. The providerContextKey member is now a propget/let, note you must use it as a whole, you cannot address the individual fields: only Dim g As UUID = filter.providerContextKey; filter.providerContextKey = g.
- (Bug fix) Member should be a pointer, not inlined: TOKENBINDING_RESULT_LIST.resultData, TOKENBINDING_KEY_TYPES.keyType, IPSEC_GETSPI0/1.rngCryptoModuleID
- (Bug fix) Member type incorrect: IPSEC_SA_DETAILS1.traffic, IPSEC_SA_DETAILS1.saBundle, IPSEC_TUNNEL_POLICY1.tunnelEndpoints, IPSEC_TUNNEL_POLICY2.tunnelEndpoints 
- (Bug fix) Missing member: IPSEC_TRAFFIC0, IPSEC_TRAFFIC1
- (Bug fix) Missing argument: SslGenerateKeyPair, IRichChunk::GetData
- (Bug fix) Return type incorrect: FwpmVSwitchEventCallback0, SspiFreeAuthIdentity, SspiZeroAuthIdentity, ISearchManager::GetParameter
- (Bug fix) Incorrect InterfaceId: IActiveDesktopP
- (Bug fix) Constant type incorrect: PHOTO_GAINCONTROL_*
- (Bug fix) Incorrect DispId: IWebBrowser::Refresh
- (Bug fix) Argument should be ByRef: IFileSearchBand::SetSearchParameters, IAccPropServer::GetPropValue, ITextProvider2::GetCaretRange, IUIAutomationTextPattern2::GetCaretRange, IUIAutomation::CreateAndConditionFromNativeArray, IUIAutomation::CreateOrConditionFromNativeArray, TextRange_Compare, WindowPattern_WaitForInputIdle, ILoadFilterWithPrivateComActivation::LoadFilterWithPrivateComActivation, IUrlAccessor4::ShouldIndexItemContent/ShouldIndexProperty
- (Bug fix) Argument should be ByVal: ISearchFolderItemFactory::SetFolderTypeID (plus No-ByVal-UDT alternates), ITextProvider::RangeFromPoint (plus No-ByVal-UDT alternates), SslDeserializeCertificateStore (plus No-ByVal-UDT alternates), IDirect3DDevice8::SetCursorProperties/CopyRects/UpdateTexture/GetFrontBuffer/SetRenderTarget/SetTexture/ProcessVertices/SetStreamSource/SetIndices, IConditionGenerator::RecognizeNamedEntities, IWordBreaker::ComposePhrase
- (Bug fix) There's no conflict so Uia_ExtendedProperty is now just ExtendedProperty, its SDK name
- (Bug fix) Derived interface repeating parent interfaces methods: IDirect3DBaseTexture8, IDirect3DTexture8, IDirect3DVolumeTexture8, IDirect3DCubeTexture8, IDirect3DVertexBuffer8, IDirect3DIndexBuffer8
- (Bug fix) Macro coding error: D3DCOLOR_COLORVALUE
- (Bug fix) Duplicated functions: D3DCOLOR_*
- (Bug fix) D3DADAPTER_IDENTIFIER8 should have [PackingAlignment(4)] in 32bit
- (Bug fix) ID3DX8Font (ID3DXFont DX8 version) should use DX8.1 GUID/methods. Old 8.0 version renamed ID3DX80Font.
- (Bug fix) String for LPWSTR without DeclareWide: ChangeAccountPassword
- (Bug fix) Unicode names in ANSI type: SecurityFunctionTableA
- (Bug fix) Double indirection should be ByRef LongPtr: ISearchCrawlScopeManager2::GetVersion

**Update (v9.5.762, 14 Nov 2026):**
- (Bug fix) Missing argument: CertGetCertificateChain, CryptSignMessage, CertVerifyRevocation, CertRetrieveLogoOrBiometricInfo, CryptCATPutCatAttrInfo, BCryptCreateMultiHash, GetBestRoute2
- (Bug fix) Extra argument: InternetUnlockRequestFile, WNetUseConnection4[A,W], WebSocketGetGlobalProperty, INetworkEvents::NetworkPropertyChanged, CertSetCertificateContextProperty
- (Bug fix) Argument type incorrect: WinHttpConnect, ws_htons, ws_ntohs, GetIcmpStatisticsEx, Dav[Un]RegisterAuthCallback, IHlinkBrowseContext::Clone, CertRegisterPhysicalStore
- (Bug fix) Incorrect casing: UnEnableRouter
- (Bug fix) Name typo: WINHTTP_OPTION[_]HTTP_VERSION, INTERNET_OPTION[_]HTTP_VERSION, IPPORT_FTP[_]DATA, WinHttpRegisterProxyChangeNotification[-e], INetworkEvents::NetworkDele[t]ed, INetworkConnectionEvents::NetworkConnectionConnectivityChanged/NetworkConnectionPropertyChanged
- (Bug fix) Alias incorrect: WNetRestoreConnection
- (Bug fix) String instead of LongPtr in -W variant: GetAddrInfoExW
- (Bug fix) Definition incorrect for x64: [ws_]accept, CoInternetGetSecurityUrl[Ex], FindNextUrlCacheGroup, if_indextoname, HlinkResolveShortcutToString, IInternetSecurityManagerEx2::ProcessUrlActionEx2/QueryCustomPolicyEx2 , IInternetHostSecurityManager::GetSecurityId, ProcessPrng, CERT_POLICY_QUALIFIER_NOTICE_REFERENCE, CRYPT_PROVIDER_DATA, CMC_STATUS_INFO, CERT_VERIFY_CERTIFICATE_TRUST
- (Bug fix) Double indirection should be ByRef LongPtr, not ByRef Type: InternetGetCookieEx2, CredGetTargetInfo[A,W]
- (Bug fix) Argument should be ByRef: DavGetUNCFromHTTPPath, DavGetHTTPFromUNCPath, IInternetZoneManagerEx2::GetIESecurityState
- (Bug fix) Argument should be ByVal: CertVerifyCTLUsage, WintrustAddActionID
- (Bug fix) Function should be a Sub: FreeDnsSettings
- (Bug fix) Return type incorrect: FindNextUrlCacheEntry[A,W], CryptFindOIDInfo, WintrustGetDefaultForUsage, RtlGenRandom
- (Bug fix) Inappropriate substitution of type for UDT consisting of that type or equivalent: [ws_]inet_ntoa
- (Bug fix) Syntax error in WDL_NO_WS_ALIASES compile option in `bind`
- (Bug fix) IHttpSecurity included a method of an interface it extends
- (Bug fix) Incorrect DISPID: INetwork::IsConnectedToInternet
- (Bug fix) Member type incorrect: INTERNET_CACHE_CONFIG_INFOW.CachePaths, ICMP_ECHO_REPLY32.Options, DNS_CONNECTION_PROXY_INFO.pwszFriendlyName, DNS_CONNECTION_PROXY_INFO_EX.pwszConnectionName, CERT_POLICY_QUALIFIER_USER_NOTICE.pNoticeReference, CPS_URLS.pAlgorithm/.pDigest, CERT_POLICY95_QUALIFIER1.rgCPSURLs, CRYPT_RETRIEVE_AUX_INFO.pLastSyncTime, SIP_SUBJECTINFO.pgSubjectType, SIP_ADD_NEWPROVIDER.pgSubject, WINTRUST_CERT_INFO.psCertContext, SIGNER_SUBJECT_INFO.pAttrAuthCode, CRYPT_XML_ALGORITHM_INFO.wsz*
- (Bug fix) Member should be a pointer, not inlined: INTERNET_COOKIE.pftExpires, ADDRINFO_DNS_SERVER.ai_addr, DHCP_IP_RESERVATION/DHCP_IP_RESERVATION_V6.ReservedForClient, CERT_CHAIN_FIND_BY_ISSUER_PARA.rgIssuer
- (Bug fix) Union substitute size incorrect: DHCP_OPTION_SCOPE_INFO, DHCP_OPTION_SCOPE_INFO6, DHCP_SEARCH_INFO_V6, INTERNET_PER_CONN_OPTIONA/W
- (Bug fix) Should have [PackingAlignment()]: WINHTTP_CONNECTION_INFO, WINHTTP_REQUEST_TIMES (x86 only)
- (Bug fix) SOCKADDR_INET using Byte() for its union substitute caused broken alignment in other types; changed to Long()
- (Bug fix) IP6_ADDRESS can only be 8-byte aligned under x64 (and must be), and must be 4-byte aligned under x86, so a union alternate using Long is used instead for x86.
- (Bug fix) uCLSSPEC and CRYPT_XML_KEY_INFO_ITEM should have padding befores their union substitute under x64
- (Bug fix) HTTP_REQUEST_V2 inherits from V1 and due to C rules should include the tail padding bytes under x86, which the flattened def in WDL erased.
- (Bug fix) Missing member: WSAMSG, DHCP_SERVER_CONFIG_INFO_V6
- (Bug fix) IPX_PATTERN should have 2 sets of its members for struct { ... } Src, Dest;
- (Bug fix) Array size incorrect: IF_COUNTED_STRING_LH, CRYPT_AES_128_KEY_STATE.Key
- (Bug fix) Members out of order: SENS_QOCINFO
- (Bug fix) Value incorrect: RSA1024BIT_KEY, CRYPTNET_CRL_PRE_FETCH_CONFIG_REGPATH, DIGEST_SIGN_EX, DIGEST_SIGN_EX_WITHFILEHANDLE, INVALID_SOCKET, HTTP_MIN_ALLOWED_BANDWIDTH_THROTTLING_RATE, IpSuffixOriginManual, IpSuffixOriginWellKnown, IpSuffixOriginDhcp, IpSuffixOriginLinkLayerAddress, IpSuffixOriginRandom, IpDadStateTentative, IpDadStateDuplicate, IpDadStateDeprecated, IpDadStatePreferred, NlincCategoryStateMax, all QosRSVPFilterType, SIO_TCP_INFO, SIO_UDP_NETRESET, ICU_REJECT_USERPWD
- (Bug fix) HTTP_URI_SCHEME should be named HTTP_SCHEME; MIB_IPROUTE_TYPE should be named MIB_IPFORWARD_TYPE; NCRYPT_PCP_RAW_POLICYDIGEST should be named NCRYPT_PCP_RAW_POLICYDIGEST_INFO; WINTRUST_DETACHED_SIG_HANDLES should be named WINTRUST_DETACHED_SIG_FILE_HANDLES
- (Bug fix) Definition incorrect: CryptMsgCountersign
- (Bug fix) Use of String for LPWSTR without DeclareWide: CryptHashCertificate2
- (Bug fix) CERT_ID and CERT_ALT_NAME_ENTRY should use LongLong for its x64 union byte array substitute as without 8 byte alignment multiple types embedding it are misaligned

**Update (v9.5.760, 12 Nov 2026):**
- Add processmodel.h
- Add missing content from some fully completed features 
- (BREAKING CHANGE) ByVal UDT support has now been implemented for the Console APIs (consoleapi[2].h); many used Long for ByVal COORD. Also for the PROGRESS_ROUTINE delegate.
- (Bug fix) Missing argument: NtDuplicateObject, NtMapViewOfSection, SetConsoleNumberOfCommands[A,W], GetProcessorSystemCycleTime, GetStringTypeA, RtlCompareUnicodeStrings, CreateEnlistment, SleepConditionVariableSRW, NtCancelIoFile, NtCreateProfile[Ex], IContextCallback::ContextCallback
- (Bug fix) Extra argument: ReadFileEx, WriteFileEx, OpenFileById, CreateMutexEx[A,W], NtMapViewOfSectionEx, ConvertFiberToThread 
- (Bug fix) COPYFILE2_INFO[*], OBJECT_BASIC_INFORMATION, SleepConditionVariableSRW, WakeAllConditionVariable, WakeConditionVariable, SleepConditionVariableCS, InitializeConditionVariable, all SRWLock functions inappropriately substituted a type for a struct consisting of only that type
- (Bug fix) Arguments out of order: MapViewOfFile3 
- (Bug fix) Definition incorrect: NtCancelIoFileEx, INPUT_RECORD, ST_DATA_MGR_STATS, WER_GATHER, IMAGE_ARM64_RUNTIME_FUNCTION_ENTRY_XDATA, IMAGE_ARM64_RUNTIME_FUNCTION_ENTRY_XDATA_EXTENDED, IMAGE_ARM64_RUNTIME_FUNCTION_ENTRY_XDATA_EPILOG_SCOPE, IMachineGlobalObjectTable::RegisterArgument
- (Bug fix) Incorrect argument type: FindNLSStringEx, GetSystemTimeAdjustmentPrecise, LdrGetProcedureAddress[Ex], LdrGetProcedureAddressForCaller, NtCreateProfileEx 
- (Bug fix) Argument should be ByVal: GetFirmwareEnvironmentVariableEx[A,W]
- (Bug fix) Argument should be ByRef: LdrLoadDll, NtPrivilegedServiceAuditAlarm, RtlFindLongestRunClear, RtlFindFirstRunClear
- (Bug fix) Double indirection should be ByRef LongPtr: RtlImageRvaToVa
- (Bug fix) Deleted incorrect overload of RtlGetImageFileMachines
- (Bug fix) Type member should be inlined, not a pointer: PROCESS_WAKE_INFORMATION
- (Bug fix) Definition incorrect for x64: GetLongPathName[A,W], ReOpenFile, IMachineGlobalObjectTable::RevokeObject, LdrResFindResource
- (Bug fix) Definition incorrect for x86: TEB, MEMORY_WORKING_SET_BLOCK, KUSER_SHARED_DATA, GDI_TEB_BATCH (affecting all TEB), PROCESS_DYNAMIC_EH_CONTINUATION_TARGET, RUNTIME_REPORT_PACKAGE_HEADER, RTL_USER_PROCESS_PARAMETERS_WIN10_19H1/20H1/21H2
- (Bug fix) Use of Boolean instead of CBoolean: NtOpenThreadToken[Ex], LdrOpenImageFileOptionsKey, LdrIsModuleSxsRedirected, RtlDosPathNameToNtPathName_U
- (Bug fix) Incorrect return type: SetUnhandledExceptionFilter, SetThreadUILanguage, SetThreadpoolThreadMinimum, NtFlushWriteBuffer, NtFlushProcessWriteBuffers, RtlNormalizeProcessParams, RtlDeNormalizeProcessParams, LdrControlFlowGuardEnforced, NtCancelIoFile[Ex], ENCLAVE_ROUTINE, DELAYLOAD_FAILURE_DLL_CALLBACK, OleUIPromptUser[A,W]
- (Bug fix) Missing member: CONSOLE_SCREEN_BUFFER_INFOEX, ST_STATS
- (Bug fix) Members out of order: IMAGE_LOAD_CONFIG_DIRECTORY32
- (Bug fix) Member type incorrect: SYSTEM_LOOKASIDE_INFORMATION, PS_SYSTEM_DLL_INIT_BLOCK_V2
- (Bug fix) Union substitute size incorrect: SYSTEM_LOGICAL_PROCESSOR_INFORMATION_EX, HEAP_INFORMATION_ITEM, HEAP_EXTENDED_INFORMATION, PROCESS_MITIGATION_POLICY_INFORMATION, EVENT_TRACE_PROFILE_ADD_INFORMATION_V3
- (Bug fix) Bitfield substitute size incorrect: SDB_CSTRUCT_COBALT_PROCFLAG
- (Bug fix) Missing padding due to union substitute not accounting for alignment: EVENT_TRACE_PROFILE_ADD_INFORMATION_V3, PROCESS_DEVICEMAP_INFORMATION[_EX]
- (Bug fix) Name typo: DbgUiConnectToDbg (was DdbgUiConnectToDbg)
- (Bug fix) Value incorrect: QUEUE_USER_APC_CALLBACK_DATA_CONTEXT, TXFS_MINIVERSION_DIRTY_VIEW, TXFS_MINIVERSION_DEFAULT_VIEW, IMAGE_SYM_CLASS_END_OF_FUNCTION, UNWIND_HISTORY_TABLE_SIZE, POLICY_AUDIT_SUBCATEGORY_COUNT
- (Bug fix) Missing methods: IPropertyPage, IOleInPlaceSiteWindowless
- (Bug fix) Incorrect alias: OleUIAddVerbMenu
- (Bug fix) Some DVASPECT values should be in an enum named DVASPECT2
- (Bug fix) Use of String for LPSTR with DeclareWide: SfpVerifyFile, QueryOptionalDelayLoadedAPI, RtlFindExportedRoutineByName
- (Bug fix) Use of String for LPWSTR without DeclareWide: WofFileEnumFiles, IsBadStringPtr, MFCreateSensorProfile, MFCreateRelativePanelWatcher

**Update (v9.5.758, 08 Nov 2026):** 
- Add MSStkPPg.h (100%)
- Add missing constants from some fully completed features 
- (Bug fix) InspectHSTRINGCallback[2] missing return types, was generating a error in tB 1042+
- (Bug fix) AuthzInitializeObjectAccessAuditEvent[2] incorrect calling convention and missing vargs ParamArray
- (Bug fix) FdiAlloc, FdiFree incorrect calling convention
- (Bug fix) MaskBlt, SetupDiGetClassDevsEx[A,W], SetupDiGetActualSectionToInstallEx[A,W], CM_Get_Next_Res_Des[_Ex], CM_Open_DevNode_Key[_Ex], RegGetKeySecurity, AddAce, AddResourceAttributeAce, AddConditionalAce, AuthzCachedAccessCheck, EnumPrinterData[A,W], PerfEnumerateCounterSetInstances, PdhGetFormattedCounterArray[A,W], CompressorCompress, CompressorDecompress, ILIsParent, SHPropStgCreate, SHPropStgWriteMultiple, ImmGetCandidateWindow, IMPSetIME[A,W], LsaLookupTranslateNames, BSTR_UserSize, VARIANT_UserSize, BSTR_UserSize64, VARIANT_UserSize64, InSendMessageEx, CharPrev[A,W], CLEANLOCALSTORAGE_UserSize[64] missing argument
- (Bug fix) SetupQueueCopySection[A,W], CoGetInstanceFromIStorage, GetPixelFormat, RegSetKeySecurity, ObjectPrivilegeAuditAlarm[W], LSA_ALLOCATE_CLIENT_BUFFER, AuthzInitializeContextFromAuthzContext, NetMessageNameEnum, NetConfigGet[All] extra argument
- (Bug fix) GetDisplayConfigBufferSizes, ExtTextOut arguments out of order
- (Bug fix) LSA_ALLOCATE_CLIENT_BUFFER, SetupDecompressOrCopyFile[A,W], VerFindFile[A,W] argument should be ByRef
- (Bug fix) SetupDiDestroyClassImageListEx, CM_Get_DevNode_Registry_Property_Ex, sndPlaySound, VarR8FromInt, VarR8FromUint incorrect alias
- (Bug fix) CM_Get_Device_Interface_Alia[s]_Ex, FE_EXPORT_FUNC (was FE_EXXPORT_FUNC) name typo
- (Bug fix) SHMessageBoxCheck[A,W], SetWindowFeedbackSetting, SetDisplayConfig, IsWellKnownSid, SetupDiSetDeviceInterfaceProperty[A,W], SetupDiSetDeviceProperty[A,W], PowerWriteIconResourceSpecifier, BuildExplicitAccessWithName[A,W], BuildImpersonateExplicitAccessWithName[A,W], PathCommonPrefixW, GetAltTabInfo[A,W], FE_EXPORT_FUNC argument should be ByVal
- (Bug fix) SetupQueryInfVersionInformation[A,W], ReportEvent[A,W], CalculatePopupWindowPosition, SetupDiGetDeviceInterfaceProperty[A], ScriptGetFontAlternateGlyphs, ScriptSubstituteSingleGlyph, ScriptPositionSingleGlyph incorrect argument type
- (Bug fix) PowerGetActiveScheme, DefRawInputProc, GetExplicitEntriesFromAcl[A,W], GetNamedSecurityInfo[A,W], ConvertStringSecurityDescriptorToSecurityDescriptor[A,W], CM_Import_PowerScheme, LsaQueryForestTrustInformation[2], LsaSetForestTrustInformation[2], LsaGetDeviceRegistrationInfo double indirection for Type should be LongPtr
- (Bug fix) SHPropStgReadMultiple single indirection should be ByRef Type.
- (Bug fix) GetGlyphIndices[A,W], StrFormatByteSize64, GetRawInputBuffer definition incorrect
- (Bug fix) acmFilterTagEnumW uses ANSI type in argument
- (Bug fix) qsort, SHSTOCKICONINFO, SHARDAPPIDINFOIDLIST, SHCopyKey[A,W], SHRegGetInt, GetActiveObject, VariantCopyPtrVar, FONTDESC, HH_WINTYPE, SCRIPT_TABDEF definition incorrect for x64
- (Bug fix) CreateService[A,W], CreateWindowStation[A,W], OpenWindowStation[A,W], GetMultipleTrustee[A,W], PowerReportThermalEvent incorrect return type
- (Bug fix) CorePrinterDriverInstalled[A,W] additional UDT should be ByVal, with no-byval-udt alt split for 32/64bit
- (Bug fix) SERVICE_TRIGGER, CBT_CREATEWNDA/W, RSOP_TARGET struct member should be a pointer, not inlined
- (Bug fix) DISPLAYCONFIG_MODE_INFO members out of order, union substitute size incorrect
- (Bug fix) SHITEMID, MMTIME, MULTIKEYHELPA, DMA_RESOURCE, EXTLOGFONTA, RSOP_TARGET incorrect member type
- (Bug fix) DRVCONFIGINFOEX, DRVCONFIGINFO, CS_DES, CS_RESOURCE, IRQ_RESOURCE_64, MEM_RESOURCE should have [PackingAlignment(1)]
- (Bug fix) KEYBDINPUT extra member
- (Bug fix) PRINTER_NOTIFY_INFO should have manual padding for x64 because its type uses a byte-array union substitute, not accounting for the pointer in it
- (Bug fix) BranchOfficeJobDataContainer should have manual padding before the array because the array type is 8-byte aligned, unaccounted for by union substitute
- (Bug fix) auxGetDevCapsA, SP_TROUBLESHOOTER_PARAMS_A, SP_POWERMESSAGEWAKE_PARAMS_A, SetupDiGetDeviceInterfaceDetailA, SetupVerifyInfFileA used -W definition
- (Bug fix) SCardGetCardTypeProviderNameW, RESTOREPOINTINFOW used -A definition
- (Bug fix) TRUSTED_DOMAIN_INFORMATION_EX2 missing member
- (Bug fix) WAITCHAIN_NODE_INFO, PDH_COUNTER_INFO_A/W incorrect union substitute size
- (Bug fix) PSFormatForDisplay, DeriveCapabilitySidsFromName, CveEventWrite, CreateFileRestoreContext, ScanRestorableFiles, RestoreFile, SupplyDecryptionInfo String for LPWSTR without DeclareWide
- (Bug fix) SHAnsiToAnsi, SHUnicodeToAnsi, SetDeskWallpaper String for LPSTR using DeclareWide
- (Bug fix) SCardControl is in winscard.dll, not kernel32.dll
- (Bug fix) SHSimulateDrop is in shlwapi.dll, not shell32.dll
- (Bug fix) IsValidDevmode missing alias
- (Bug fix) StgOpenLayoutDocfile is in dflayout.dll, not ole32.dll (Note: dflayout.dll is not included with Windows)
- (Bug fix) CoRegisterDeviceCatalog, CoRevokeDeviceCatalog are in combase.dll, not ole32.dll
- (Bug fix) MDT_DEFAULT, GCP_MAXEXTENT, MCI_WAVE_OUTPUT, MCI_VD_PLAY_SLOW, kJobProduction, kJobConsumption, MSV1_0_CRED_SHA_PRESENT, KERB_PURGE_ALL_TICKETS, KERB_WRAP_NO_ENCRYPT value incorrect
- (Bug fix) TRUSTLET_BINDING_DATA Type member should be inlined, not a pointer
- (Bug fix) IsProcessDPIAware incorrect casing

**Update (v9.5.756, 06 Nov 2026):** 
- Changed IgnoreWarnings on delegate-using functions to suppress the new TB0037 warning
- Add missing Media Foundation content
- (Bug fix) CoRevokeInitializeSpy argument should be ByVal with no-ByVal-UDT alternate
- (Bug fix) MFTRegisterLocalByCLSID, MFTRegisterLocal extra argument
- (Bug fix) MFCreateWAVEMediaSink missing argument
- (Bug fix) MFCreateMuxSink, IMFASFStreamConfig::AddPayloadExtension ByVal UDT had only x86 no-byval workaround instead of proper usage and alternate branching
- (Bug fix) IMFAudioMediaType::GetAudioFormat, IMFVideoMediaType::GetVideoFormat incorrect return type
- (Bug fix) MFIsVirtualCameraTypeSupported, IEVRTrustedVideoPlugin::IsInTrustedVideoMode, ::CanConstrict, IMFContentDecryptionModuleSession::Load argument should be ByRef
- (Bug fix) MFCreateVideoRenderer is in mf.dll, not evr.dll
- (Bug fix) MFVideoFlags multiple values incorrect
- (Bug fix) MFASYNC_LOCALIZE_REMOTE_CALLBACK, MF_AUDIO_RENDERER_ATTRIBUTE_FLAGS_NOPERSIST, MFASF_DEFAULT_BUFFER_WINDOW_MS value incorrect
- (Bug fix) MFAudioFormat_Float, MFAudioFormat_Dolby_AC3_SPDIF, MFAudioFormat_ADTSincorrect GUID
- (Bug fix) VMRMONITORINFO, VMR9MonitorInfo definition incorrect
- (Bug fix) OPM_OUTPUT_ID_DATA needed [PackingAlignment(1)]
- (Bug fix) MFP_ACQUIRE_USER_CREDENTIAL_EVENT, IMFPMediaItem::GetUrl, IMFMediaEngineProtectedContent::SetOPMWindow definition incorrect for x64
- (Bug fix) MFCreateEncryptedMediaExtensionsStoreActivate, MFCreateVirtualCamera, MFCreateSensorGroup, MFCreateCameraControlMonitor, MFCreateCameraOcclusionStateMonitor, MFCreateRelativePanelWatcher String for LPWSTR without DeclareWide
- (Bug fix) Win8-only X3DAudioCalculate lib typo.
- (Bug fix) X3DAudioInitialize should be a Function returning Long
- (Bug fix) XAUDIO2_USE_DEFAULT_PROCESSO(R) name typo
- (Bug fix) XAudio2 math helper coding errors
- (Regression) Conditional block for tB Beta 989 and earlier description typo.

**Update (v9.5.754, 06 Nov 2026):** 
- Add audioengineextensionapo.h/.idl (100%)
- (Bug fix) IDxcLinker::RegisterLibrary, IDxcResult::GetNumOutputs, ::GetOutputByIndex and ::PrimaryOutput must use ThisCall calling convention. Added and gated (usable in x64-only) old version for tB Beta < 990
- (Bug fix) ID2D1TransformedGeometry::GetSourceGeometry, ID2D1BitmapBrush::GetBitmap, ID2D1LinearGradientBrush::GetGradientStopCollection, ID2D1RadialGradientBrush::GetGradientStopCollection are void returns so can't be rewritten as a Function
- (Bug fix) IDXGIInfoQueue::PopRetrievalFilter missing [PreserveSig]
- (Bug fix) IDXGIInfoQueue::GetStorageFilter should be a Sub
- (Bug fix) IDWriteAsyncResult::GetWaitHandle, IDWriteFontSet2::GetExpirationEvent, IDWriteFontCollection3::GetExpirationEvent definitions incorrect for x64
- (Bug fix) IDWriteTextAnalysisSink::SetScriptAnalysis, ID2D1VertexBuffer::Map definitions incorrect
- (Bug fix) ID2D1ImageSource::TryReclaimResources, IDCompositionTexture::GetAvailableFence argument should be ByRef
- (Bug fix) D3D11_DEFAULT_BLEND_FACTOR_GREEN, D3D11_MAX_DEPTH type and value incorrect
- (Bug fix) D3D12_RESOURCE_BARRIER x64 union substitute size incorrect
- (Bug fix) D3D12_SHADER_RESOURCE_VIEW_DESC union substitute should be preceded by padding
- (Bug fix) D3D12_ROOT_PARAMETER missing end padding for x64
- (Bug fix) D3D12_RAYTRACING_GEOMETRY_DESC, D3D12_RENDER_PASS_BEGINNING_ACCESS union substitute size incorrect
- (Bug fix) D3D12_VERSIONED_DEVICE_REMOVED_EXTENDED_DATA missing union substitute padding for x86
- (Bug fix) D3D12_VERSION_NUMBER should use LongLong union arm to avoid breaking alignment in other types
- (Bug fix) D3D12_FEATURE_DATA_D3D12_OPTIONS16/17 definitions incorrect (transposed member)
- (Bug fix) D3DX11_IMAGE_LOAD_INFO, D3DX11_TEXTURE_LOAD_INFO member should be LongPtr instead of inline
- (Bug fix) D3DKMT_SETDISPLAYMODE_FLAGS missing member
- (Bug fix) DXGK_NODEMETADATA should be PackingAlignment(1)
- (Bug fix) ID3D11Linker, ID3D12WorkGraphProperties (NoByValUDT version) missing methods
- (Bug fix) ID3D12GraphicsCommandList1::ResolveSubresourceRegion, ID3D12Device::GetResourceAllocationInfo, ID3D12Device::GetCustomHeapProperties, D3D12EnableExperimentalFeatures missing arguments
- (Bug fix) D3D12GetInterface, ID3D11ShaderReflection::GetNumInterfaceSlots name typo
- (Bug fix) ID3D11VideoContext::VideoProcessorGetOutputTargetRect, VideoProcessorGetStreamOutputRate (NoByValUDT version) argument should be ByRef
- (Bug fix) ID3D12Device11::CreateSampler2, ID3D12Tools1::ClearReservedGPUVARangesList, ID3D12DeviceTools::SetNextAllocationAddress should use [PreserveSig]
- (Bug fix) ID3DX11DataProcessor::CreateDeviceObject method name incorrect
- (Bug fix) ID3D12StateObjectProperties1 incorrect GUID
- (Bug fix) DxcCreateInstance[2] should bind to dxcompiler.dll (which needs to be installed seperately, the previous dll exported the symbol but was not the correct one)
- (Bug fix) D3D12_VIDEO_ENCODER_FRAME_SUBREGION_LAYOUT_CONFIG_SUPPORT member should be a pointer
- (Bug fix) ID3D12VideoEncoder::GetCodecProfile, ::GetCodecConfigurationHeap, ID3D12VideoEncoderHeap::GetCodecProfile, ::GetCodecConfigurationHeap definition incorrect for x86 no-byval-udt version
- (Bug fix) IPerChannelDbLevel missing method; impacted multiple other descendant interfaces
- (Bug fix) IAudioMediaType::GetAudioFormat return should be a pointer
- (Bug fix) IAudioEndpointLastBufferControl::ReleaseOutputDataPointerForLastBuffer should use [PreserveSig]
- (Bug fix) ISpatialAudioClient::GetStaticObjectPosition, IAudioProcessingObject::GetLatency arguments should be ByRef
- (Bug fix) IAudioViewManagerService::SetAudioStreamWindow definition incorrect for x64
- (Bug fix) ISpatialAudioObjectForHrtf::SetOrientation, IKsFormatSupport::GetDevicePreferredFormat, IAudioSystemEffects2::GetEffectsList, IAudioProcessingObject::GetRegistrationProperties, IAudioProcessingObjectRT::APOProcess, IAudioProcessingObjectConfiguration::LockForProcess, AE_CURRENT_POSITION.f32FramesPerSecond, SpatialAudioObjectRenderStreamForMetadataActivationParams2.MaxMetadataItemCount incorrect type


**Update (v9.5.752, 02 Nov 2026):** 
- Add regstr.h (100%)
- Add missing constants from some fully completed features; add remaining NTSTATUS codes
- (Bug fix) IContextMenu::GetCommandString, IPropertyBag2::Read argument incorrect for x64
- (Bug fix) IEnumShellImageStore vtable out of order, Next definition incorrect
- (Bug fix) IShellView3::CreateViewWindow3, IFileDialogCustomize::RemoveAllControlItems missing argument
- (Bug fix) IPersistSerializedPropStorage2::GetPropertyStorageBuffer psps should be ByVal
- (Bug fix) IThumbnailCache::GetThumbnailByID first arg should be ByVal, so incorrect for x86 and missing no-byval-udt alts
- (Bug fix) IVisualProperties::GetFont, IPackageDebugSettings::EnumerateBackgroundTasks definitions incorrect
- (Bug fix) IPropertyChangeArray, IAssemblyCache, IPersistFolder3 missing method
- (Bug fix) IHomeGroup::IsMember, IAssemblyCache::Reserved argument should be ByRef
- (Bug fix) MKREDUCE enum, BIND_INTERRUPTABLE, GPS_MASK_VALID, REGSTR_PATH_SPECIAL_FOLDERS, E_NOT_SET, E_NOT_VALID_STATE, E_INSUFFICIENT_BUFFER, E_NOT_SUFFICIENT_BUFFER, E_TIME_SENSITIVE_THREAD, E_NO_TASK_QUEUE, CONNECT_E_NOCONNECTION, STATUS_VOLUME_UPGRADE_NOT_NEEDED, STATUS_VOLUME_UPGRADE_PENDING values incorrect
- (Bug fix) CSIDL_MYDOCUMENTS value incorrect for Vista+
- (Bug fix) NOTIFYICONDATA size constants incorrect for x64
- (Bug fix) Name typos: SM_CONVERTABLESLATEMODE (SM_CONVERTIBLESLATEMODE), VK_OEM102 (VK_OEM_102), VK_OEM_FINNISH (VK_OEM_FINISH), E_STRING_NOT_NULL_TERMINATEDL (E_STRING_NOT_NULL_TERMINATED)
- (Bug fix) Wrong GUID for CoClass MenuBand/values for sCLSID_MenuBand/CLSID_MenuBand, CoClass PropertySystem and CLSID_PropertySystem
- (Bug fix) COAUTHIDENTITY, NT_CONSOLE_PROPS, EXTRASEARCH definitions incorrect
- (Bug fix) STATPROPSETSTG definition incorrect- LongLong not a valid substitute for FILETIME due to alignment difference
- (Bug fix) UIPropertyToIUnknownArrayAlloc coding errors
- (Bug fix) IWICBitmapSourceTransform2 incorrect inheritance
- (Bug fix) IWICPlanarBitmapSourceTransform::DoesSupportTransform argument should be ByRef
- (Internal) **NOTE** You can now follow the status of the major bug audit by file, see the top of TODO.md

**Update (v9.5.750, 02 Nov 2026):** 
- **NOTE** This is the first release of a major bugfix series as I have the Claude LLM hunt for mistakes. Please review the list-- some of the fixes you may have been using simple workarounds for, and some may not raise an error right away. Only wdAPIComCtl, wdGDIP, and wdETW have been reviewed so far, a lot more will be coming.
- Add AppModel APIs (minappmodel.h, appmodel.h 100%, plus associated winerror.h consts)
- Add missing APIs, types, constants, and macros from some fully completed features
- (Breaking change) IMAGEDATA/ENIMAGE types were renamed from their original types with a "RichEd_" prefix for no apparent reason.
- (API Standards, breaking change) GdipGetMetafileHeaderFrom* functions now use ByRef As MetafileHeader instead of ByVal As LongPtr
- (Bug fix) TDICONS members used their pre-MAKEINTRESOURCEW values, this has been corrected- make sure to change if you applied the macro yourself.
- (Bug fix) GetDateFormatEx missing argument.
- (Bug fix) ETW_BUFFER_CALLBACK_INFORMATION LogfileHeader should be a pointer, not embedded.
- (Bug fix) TraceEventInstance definition incorrect
- (Bug fix) ETW_PROVIDER_TRAIT_TYPE enum values incorrect
- (Bug fix) EtwQueryProcessHandleInfoMax, INVALID_PROCESSTRACE_HANDLE values incorrect
- (Bug fix) TRACE_GUID_PROPERTIES.IsEnable, ITraceRelogger::SetCompressionMode should use CBoolean, not Boolean
- (Bug fix) EtwGetTraitFromProviderTraits < should be <=
- (Bug fix) TcpIp_TypeGroup2/4 missing member.
- (Bug fix) GdipCreatePath2[I], IPrintDialogServices::GetCurrentPrinterName, IPrintDialogServices::GetCurrentPortName missing ByVal
- (Bug fix) GdipGetStringFormatAlign ByVal on ByRef arg
- (Bug fix) GdipPathIterNextMarkerPath, DrawImageAbort, GetThumbnailImageAbort, TreeView_GetImageList missing argument
- (Bug fix) GdipAddPathClosedCurveI, GdipAddPathCurveI extra argument
- (Bug fix) GdiplusStartupInputEx members out of order
- (Bug fix) RedEyeCorrectionParams.areas should be a pointer, not inline RECT
- (Bug fix) EnumerateMetafileProc, PSPCALLBACK[A,W] missing return type
- (Bug fix) GdiplusShutdown, GdipFree incorrect return type (should be none)
- (Bug fix) COLORMATCHTOTARGET should be named EMRCOLORMATCHTOTARGET; COLORCORRECTPALETTE should be EMRCOLORCORRECTPALETTE
- (Bug fix) HitTestThemeBackground missing argument, missing ByVal, missing alternate for no-byval-udt.
- (Bug fix) GetBufferedPaintBits ppbBuffer should be LongPtr for RGBQUAD**
- (Bug fix) FlatSB_GetScrollProp, DPA_GetPtr, DTT_CALLBACK_PROC, ListView_SetColumnOrderArray, ListView_GetColumnOrderArray, Header_GetOrderArray, Header_SetOrderArray definitions incorrect for x64
- (Bug fix) CHARFORMAT2[A,W] missing padding after szFacename (Error in SDK's C-branch, missing implicit padding from inherited base in C++ def used by dll)
- (Bug fix) Edit_SetSel, Edit_SetHilite, Edit_Scroll, MonthCal_SetFirstDayOfWeek, ComboBox_InsertItemData should pass lParam ByVal
- (Bug fix) DPA_AppendPtr, DPA_SortedInsertPtr arg should be passed ByVal
- (Bug fix) Button_GetIdealSize psize should be As SIZE
- (Bug fix) Button_GetTextMargin pmargin should be As RECT
- (Bug fix) Button_GetNote argument order incorrect, incompatible for x64
- (Bug fix) TreeView_GetItemRect code error
- (Bug fix) Edit_GetText lpch should be ByRef, incorrect return type
- (Bug fix) Edit_GetFileLine textBuffer should be ByRef
- (Bug fix) ListView_GetGroupCount should use LVM_GETGROUPCOUNT and get count of groups, not items in a group
- (Bug fix) TreeView_SetExtendedStyle missing argument, coding error
- (Bug fix) ListView_GetEmptyText, PropSheet_RemovePage argument order incorrect
- (Bug fix) H_MAX value incorrect, resulting in dozens of other constants being incorrect as well (all CBEN, TCN_FIRST and TCN_KEYDOWN through FOCUSCHANGE, UDN_FIRST/UDN_DELTAPOS)
- (Bug fix) CFM_EFFECTS value incorrect (missing CFM_STRIKEOUT), CFM_EFFECTS2 value incorrect (missing CFM_HIDDEN). Impacted CFM_ALL, CFM_ALL2.
- (Bug fix) CBEM_SETEXTENDEDSTYLE value incorrect (its value belongs to CBEM_SETEXSTYLE, previously missing)
- (Bug fix) PSN_TRANSLATEACCELERATOR, PSN_QUERYINITIALFOCUS, PGK_MENU, UD_MINVAL, NMTTDISPINFOA_V1_SIZE, DTN_FIRST, DTN_LAST, MCN_FIRST, tomCharRepMax, CB_MSGMAX, LVM_GETSTRINGWIDTH values incorrect
- (Bug fix) Name typos: BST_INDETERMINAT(E), PGF_CALCWIDT(H), TBS_NOTIFYBEFOREREMOVE (TBS_NOTIFYBEFOREMOVE)

**Update (v9.5.748, 23 Oct 2026):**
- Add: Experimental addition of webservices.h by way of tBBlob. This is purely for testing at this point and shouldn't be considered a final version.
- (Breaking change) IDCompositionVisual Transform and SetClip, IDCompositionVisual3 SetTransform;  don't appear to violate overload resolution rules in tB but were not using it.
- (Bug fix) Comctl `COLORMAP` type conflicted with GDIPlus type `ColorMap`. The former has been renamed `COLORMAPcc`.
- (Bug fix) `WDL_NO_DIRECTX` flag resulted in numerous errors from other things using DX. This flag will now also disable Kernel Streaming (KS).
- (Bug fix) Removed duplicate aliases
- (Bug fix) Duplicate `IP_ADAPTER_DNS_SERVER_ADDRESS` alias should be named `IP_ADAPTER_WINS_SERVER_ADDRESS`
- (Bug fix) ITaskSettings::ExecutionTimeLimit, IPrincipal2::RequiredPrivilege incorrect/duplicate DispId
- (Bug fix) Removed Enum AcmDriverDetails as it conflicted with Alias ACMDRIVERDETAILS; members are now consts as they're not linked.
- (Bug fix) SFVM_CUSTOMVIEWINFO_DATA duplicate definition; these definitions differed and came from different sources; one renamed SFVM_CUSTOMVIEWINFO_DATA2.
- (Bug fix) Failed to remove 32bit _CONTEXT type after creating Alias _CONTEXT

**Update (v9.5.747, 19 Oct 2026):**
- (Breaking change) ITextDocument2Old, removed Get/Set from propget/propput names to match all other TOM interfaces.
- (Bug fix) ITextSelection2 should inherit from ITextRange2, not ITextRange.
- (Bug fix) ITextRange2::SetProperty signature incorrect.
- (Bug fix) ITextStoryRanges::_NewEnum signature incorrect.
- (Bug fix) ITextDocument2Old::GetWindow signature incorrect.

**Update (v9.5.746, 17 Oct 2026):**
- Add cryptxml.h (100%)
- Add cryptdlg.h (100%)
- (API Standards, BREAKING CHANGE) IRichEditOle, IRichEditOleCallback, IOleInPlaceUIWindow inconsistenly used interface types vs LongPtr and inappropriately used ByVal LongPtr instead of ByRef struct.

**Update (v9.5.745, 14 Oct 2026):**
- LPWSTRtoStr will no longer attempt to dereference a null pointer.
- (Bug fix) Typo in name and value of EPR_270.
- (Bug fix) UI_PKEY_Viewable, UI_PKEY_Minimized, and UI_PKEY_QuickAccessToolbarDock values incorrect.

**Update (v9.5.744, 09 Oct 2026):**
- Add XPS Document interfaces (xpsdigitalsignature.h/.idl, xpsobjectmodel.h/.idl, xpsobjectmodel_1.h/.idl, xpsobjectmodel_2.h/.idl 100%)
- Add Print Ticket APIs (prntvpt.h, 100%)
- (Bug fix) CreateIC[W] used `DEVMODEA` instead of -W versions.
- (Bug fix) ID2D1PrintControl didn't implement ByVal UDTs.
- (Bug fix) Version gateincorrectly applied to ThisCall in DShow interface
- (Internal) wdDocTarget.twin deleted and contents moved to new wdXPS.twin, as it's listed as part of XPS in the documentation.

**Update (v9.5.742, 03 Oct 2026):**
- Additional Native APIs and defs
- (TEMP FIX) Comctl and propsheets had multiple aliases-of-aliases that currently break any app they're used in.
- (Bug fix) Definition of buffered SID type incorrect; had an extra subauthority in the buffer, causing its size to exceed SECURITY_MAX_SID_SIZE; some derived defs also affected.
- (Bug fix) IRichEditUiaInformation::GetBoundaryRectangle used RECT instead of UiaRect (which is Doubles instead of Longs)

**Update (v9.5.741, 01 Oct 2026):**
- (API Standards, **MAJOR BREAKING CHANGE**): `IShellItem` and `IShellItemArray` `BindToHandler` methods now take an `IBindCtx` instead of `LongPtr`. The lack of consistency has been 
tripping me up enough I think it's worth making this change even though broken code will be widespread. If oleexp is ever updated again, the change will be applied to it too.
- (Bug fix) VarBstrFromCy definition incorrect
- (Bug fix) BuildSecurityDescriptor used ANSI type in unmarked alias; had duplicated argument names.
- (Bug fix) SCardControl, SupplyDecryptionInfo, GdipIsVisibleRectI, GetVirtualDiskInformation duplicate argument names.
- (Bug fix, WinDevLibImpl) ITextHost::TxSetScrollPos missing argument. 
- (Bug fix, WinDevLibImpl) ITextHost::TxSetCaretPos duplicate argument name.

**Update (v9.5.740, 29 Sep 2026):**
- twinBASIC now supports the `_thiscall` and `__fastcall` calling conventions in interfaces, this has been applied to `ITextServices[2]`, `ITextHost2`, and `IAMFilterGraphCallback`.
 so they're no longer limited to 64bit. This is version-gated to twinBASIC 990 so does not raise the minimum version; older versions have the original 64bit-only versions available.\
 This change applies to the WinDevLibImpl versions too.
- Add custom helpers VariantUI4ToI4, ChrW2, Dec2Bin, and Bin2Dec.
- Continued changing some unions to use property gets/lets to simulate union support.
- (Bug fix) PFM_ALL missing PFM_ALIGNMENT and PFM_OFFSETINDENT.
- (Bug fix) IMpeg2Demultiplexer, IAMOpenProgress, IAMGraphStreams, IAMAudioRendererStats, IAMLatency, IDVSplitter, IDVRGB219, 
IIPDVDec, IDVEnc, IAMDeviceRemoval, IAMPushSource, IVideoFrameStep, IAMVideoDecimationProperties, IDecimateVideoImage, 
IDrawVideoImage, IAMFilterMiscFlags, IAMResourceControl, IAMStreamSelect, IAMDevMemoryControl, IAMDevMemoryAllocator, 
IAMTimecodeDisplay, IAMTimecodeGenerator, and IAMTimecodeReader missing Extends IUnknown (or other base interface)
- (Bug fix, WinDevLibImpl) `ITextHost[2]` has been corrected to change methods with 4-byte return types to Sub; they're completely invalid with the old signatures. The Functions are the only
ones requiring v-table swaps now, the other changed ones can use `Err.ReturnHResult`.


**Update (v9.4.736, 28 Sep 2026):**
- Add CertPolEng.h (100%)
- Add licenseprotection.h (100%)
- Add additional functions from rtlsupportapi.h to bring it to 100%
- Add wct.h (100%)
- Add winevt.h (100%)
- Add xolehlp.h (100%)
- Add wslapi.h (100%)
- Adding missing undifferentiated unicode aliases for ntsec audit APIs.
- Some additional native APIs
- (Bug fix) SECURITY_FUNCTION_TABLE_A used Unicode (W) field names

**Update (v9.4.734, 27 Sep 2026):**
- Completed ks.h for everything not conditionally enabled only for kernel-mode.
- Add ksproxy.h (100%)
- Add xmllite.h/.idl (100%)
- Add winineti.h (100%)
- Add remaining NTSecAPI.h content, inc. Audit APIs, now 100%
- Add swdevicedef.h, swdevice.h (100%)
- Add compstui.h (100%)
- Add ondemandconnrouthelper.h (100%)
- Add wnvapi.h (100%)
- Add errors.h (100%)
- Additional native API defs, inc. all phnt ALPC defs
- Add IEDial.h/.idl (100%)
- Some additional NTSTATUS values
- Added remaining SetupAPI ANSI APIs, since they were the only ones actually without them.
- (Bug fix) NtSetSystemPowerState Flags argument associated with wrong enum.
- (Bug fix) SetupDiInterfaceCreateDeviceW should be SetupDiCreateInterfaceDeviceW

**Update (v9.4.732, 21 Sep 2026):**
- Completed ksmedia.h
- Add dhcpsapi.h (100%)
- Add keycredmgr.h (100%)
- Add diskguid.h (100%)
- Add a number of missing constants from mfapi.h and mferror.h.
- Some additional missing Media Foundation content
- (Bug fix) KS_MPEG2Level, KS_MPEG2Profile values incorrect

**Update (v9.4.730, 17 Sep 2026):**
- Additional winuser.h macros
- Add tvout.h (100%)
- (Bug fix) IInertiaProcessor::Process, ProcessTime definitions incorrect.

**Update (v9.4.729, 13 Sep 2026):**
- (Bug fix) Error in new `toType` helper wasn't picked up until it was used.

**Update (v9.4.728, 13 Sep 2026):**
- **CRITICAL TEMP FIX:** There's an active tB bug where any call, even if unreachable, to a function returning an alias of an alias causes an immediate crash on startup. D2D1_COLOR_F is a major offender and many of my D2D projects were broken. I'll look for others in the future until this is fixed.
- New helper: toType(Of T). Allows you to initialize a UDT with an argument list. Note you *must* supply arguments exactly as the UDT fields require. For example, a Long, you can't pass 1, because that's an Integer by default, you'd have to use 1&. This function cannot read the UDT field types itself yet.\
Example: `Dim pt As POINTF = toType(Of POINTF)(123!, 456!)` creates a valid `POINTF` type.\
Only numeric types are currently supported. Arrays are not currently supported. You must account for padding yourself.
- Add ratings.h (100%)
- Add ocmm.h/.idl, imgutil.h/.idl (100%) 
- Add certbcli.h (100%)
- Add winmm driver defs never added from mmiscapi.h; add mmddk.h (100%)
- Completed mmreg.h coverage outside GUIDs that will be covered by later ksmedia.h additions
- Additional IOCTL types/consts
- (Breaking change) ICategorizer::CompareCategory returns the result of the comparison as the HRESULT, so it's a real inconvenience to use error trapping. It's now PreserveSig to get the result directly. The original Sub version has been added to WinDevLibImpl.

**Update (v9.4.726, 12 Sep 2026):**
- Add mprapi.h, mprapidef.h (Note: Version aliasing is not implemented, so you would pick the type yourself, e.g. SOME_TYPE0/1/2, the SDK has if win7 SOME_TYPE = SOME_TYPE0, win8 has 1, win10 has 2-- that's not implemented, use 0/1/2 directly.)
- Add ipxconst.h, ipxrip.h, ipxsap.h, ipxtfflt.h, ipxrtdef.h, routprot.h, RTInfo.h, stm.h
- Add gnssdriver.h (Geolocation IOCTLs)
- Add WinSnmp.h
- Misc win32 and native additions
- (API Standards, **BREAKING CHANGE**) SHGetPropertyStoreFromParsingName now uses proper ByNal pbc As IBindCtx instead of As Any. Use `Nothing`.

**Update (v9.4.725, 03 Sep 2026):**
- Add ras.h, rasdlg.h, rasshost.h, raseapif.h,  mprerror.h, raserror.h 100%
- Add mgm.h (100%)
- Add rtmv2.h (100%)
- Add naptypes.idl/.h (100%)
- Add snmp.h, mgmtapi.h (100%)
- Add PdhVb* functions (performance counter APIs specifically for VB, but it's recommended you switch to the regular ones)
- Changed behavior of WDL_NO_WS_ALIASES flag; now the ws_ alias versions are always present, while the ones without are still only present if the flag is set.
- (API Standards, breaking change) Some inconsistency with gethostname/GetHostNameW. If the WDL_NO_WS_ALIASES flag was set, gethostname improperly used the ANSI binding. 

**Update (v9.4.722, 29 Aug 2026):**
- Add pdh.h, pshmsg.h (previously only minimal coverage, now 100%); add loadperf.h (100%)
- Add msacm.h, msacmdlg.h (previously only minimal coverage, now 100%)
- Add legacy telephone APIs, tapi.h and WinFax.h (100%)
- Add tcpioctl.h, madcapcl.h
- Add mq.h: Only exported by .lib so a new static wrapper dll has been created, mqrt_wrapper.dll. Source and binary in repo.
- Continued work to add [UseGetLastError(False)] for performance where appropriate.
- Reworked winmm error consts; they're all in a new enum MMRESULT, that matches the SDK return type, since most functions can return either a MMSYSERR_ value or a category-specific error. The old enums are kept as empty enums so this won't break existing code, just an empty intellisense list if you used them independently.
- (API Standards, breaking change) LookupPrivilegeName[A] used LongPtr for LPSTR.
- (Bug fix) JOY_POVCENTERED value incorrect
- (Bug fix) ACMSTREAMHEADER definition incorrect for x64

**Update (v9.4.721, 23 Aug 2026):**
- (Breaking change) ID2D1RenderTarget::EndDraw now uses ByVal LongPtr instead of As Any, to accomodate the most common usages/overload. 99% of cases won't need to make any change; ByVal 0 or ByVal vbNullPtr will continue to work.
- (Bug fix) NhpAllocateAndGetInterfaceInfoFromStack definition incorrect
- (Bug fix) Numerous errors with bitshift operators; MakeARGB, USER_SHADOW_ACCOUNT, VTBIT_*, FILE_RESTORE_VERSION_*, TCOMP macros, DMUS_SEGF_*, MF_VERSION, XSTATE_MASK_*, RTL_QUERY_REGISTRY_TYPECHECK_MASK, Uri_HAS_*, MAKEFOURCC(4x string), D3DSI_TEXLD_*, D3DSHADER_COMPARISON_MASK, D3DSHADER_INSTRUCTION_PREDICATED, D3DVSD_*, D3D8SPR_*, D3D10_TX_VERSION, D3DX10_NORMALMAP_*, D3DX11_NORMALMAP_*, D3DCOMPILE_OPTIMIZATION_LEVEL2,  

**Update (v9.4.720, 18 Aug 2026):**
- Add DhcpCSdk.h, dhcpv6csdk.h (100%)
- Misc Native API additions
- (Breaking change) IMFSourceReader::ReadSample signature was incompatible with usage requiring null argument at end in some cases.
- (Breaking change) IMFSourceReader::ReadSample pllTimestamp changed from As LongLong to As Any pending other option for passing a null pointer.

**Update (v9.4.717, 14 Aug 2026):**
- (API Standards, breaking change) EMR* types omitted array substitutes instead of any of the valid ones; they now use (0 To 0)
- (Bug fix) DdeInitialize[A,W] last arg should be ByVal
- (Bug fix) CP_WINANSI value incorrect

**Update (v9.4.716, 07 Aug 2026):**
- (BREAKING CHANGES) Union support can now be simulated with tB's recently added ability to have functions in types. These
 can, in most cases, become syntax-identical to real union support. Where this can be supported (no nested Types), the change
 is being made starting now. In cases where it's possible, the old "u" or 'ThingOrOtherThing' will be removed, and this is 
 where a breaking change will occur. For example in STGMEDIUM, "data" is removed and now you would simply use any real option
 you want, .pstg, .hglobal, etc. 
 In types where one arm was chosen over the other, you can now start using the other options. For example with LARGE_INTEGER,
 you can now use .lowpart and .highpart in addition to .QuadPart. These cases are not breaking changes.
 This is a complex subsitution so will be implemented continuously over many months.
 Types that use named unions will not be changed.
- Add Windows Parental Controls (wpc.h, wpcapi.h, wpcevent.h 100%)
- Add ICollectionUnrestricted with both the members of the Collection interface and IDispatch exposed, for some VB6 collection hacks.
- Add gamingtcui.h, gameux.h
- Misc Native API additions
- (API Standards, breaking change) SV2CVW2_PARAMS two fields renamed to proper SDK definitions
- (API Standards, breaking change) IMultiQ::QueryMultipleInterfaces 2nd arg should use ByRef type instead of ByVal LongPtr.
- (API Standards, breaking change) HeapFree and HeapAlloc should take ByVal LongPtr for memory pointers. This won't break most uses 
as it would just make the ByVal keyword redundant, but there may be some edge cases.
- (Bug fix) ISystemInformation::RebootRequired should return Boolean, not Long.
- (Bug fix) NtOpenMutant, NtOpenSemaphore, NtOpenEvent, NtOpenEventPair, NtOpenPartition all had ByVal handles that should be ByRef

**Update (v9.3.714, 16 Jul 2026):**
- Added flags for many undocumented ListView interface arguments from new sysinformer header.
- Add IPropertyValue additional methods from sysinformer header.
- Add IDrawPropertyControlWin10.
- (API Standards, breaking change) IListView::SetBackgroundImage, InsertItem now use proper type instead of ByVal LongPtr.
- (Bug fix) IListViewFooter::GetButtonLParam missing argument.
- (Bug fix) IListView[Vista]::GetNextItem extra argument.
- (Bug fix) IListViewFooterCallback lParam args should be LongPtr.
- (Bug fix) IListView GetItemIndex should be GetTopIndex.
 
**Update (v9.3.713, 14 Jul 2026):**
- (API Standards, breaking changes) Some comctl types had their member names changed to match SDK.
- (Bug fix) NMLVCUSTOMDRAW many members had wrong type.
- (Bug fix) HDLAYOUT both members should be LongPtr
- (Bug fix) HDN_ notification codes with ANSI/Unicode versions had their undifferentiated versions improperly aliased to ANSI.
- (Bug fix) NMTVASYNCDRAW.pimldp should be LongPtr

**Update (v9.3.712, 12 Jul 2026):**
- WebView2 updated to match current stable release 1.0.4078.44
- Add custom helpers toRECT to convert 4 Longs to a RECT, and for a LongLong to[U]LargInt for [U]LARGE_INTEGER
- (Bug fix) ICoreWebView2EnvironmentOptions4::GetCustomSchemeRegistrations is a triple pointer that should be expressed as ByRef LongPtr

**Update (v9.3.709, 11 Jul 2026):**
- (API Standards, breaking change) BITS enum interfaces, SyncMgr enum interfaces, IEnumSpObjectTokens, IEnumExtraSearch, IEnumGUID, IEnumOleUndoUnits, IEnumSearchRoots, IEnumSearchScopeRules, IEnumContextProps, and IEnumTravelLogEntry now use `[PreserveSig] Function Next(...) As Long` instead of a `Sub`.

**Update (v9.3.708, 11 Jul 2026):**
- (BREAKING CHANGE) StgOpenStorageEx argument `ByVal reserved2 As LongPtr` should be `pSecurityDescriptor As SECURITY_DESCRIPTOR`
- (API Standards, BREAKING CHANGE) StgCreateStorageEx arguments for `STGOPTIONS` and `SECURITY_DESCRIPTOR` should be ByRef type instead of ByVal LongPtr.
- (Bug fix) BG_AUTH_CREDENTIALS missing Credentials member

**Update (v9.3.707, 11 Jul 2026):**
- (Bug fix) Numerous duplicate constants

**Update (v9.3.706, 10 Jul 2026):**
- Added contents of mimelib.tlb, which was included with oleexp, for completeness. Numerous bugs have been fixed, and content updated to match current headers-- mimeole.idl, msoeapi.idl, and imnact.idl. Also added MimeInfo.h/.idl and mimedisp.h.\
Note that some constants and type/enum names have had prefixes added due to short, generic names likely to cause conflicts.
- Added colordlg.h 
- Misc additions from Windows SDKs from after 26000.100 through 28000.1839
- (API Standards, BREAKING CHANGE) `ProcessTrace` now uses correct ByRef LongLong syntax for `HandleArray`; remove VarPtr from callsites.
- (Breaking change) IDXGIAdapter now uses [PreserveSig] for compatibility with wqweto's d3d11 typelib.
- (Breaking change) Almost all existing code uses As `IPicture` with `OleCreatePictureIndirect` in scenarios where it will crash (later on so difficult to track down the cause)
 with the technically correct 'As Any' signature. So for compatibility purposes As `IPicture` is used now. `OleCreatePictureIndirectAny` has been added for the old signature with `As Any`
- (Bug fix) `FVIRTKEY` was defined as VBx/tB `True` (-1) instead of `CTRUE` (1).

**Update (v9.3.704, 28 Jun 2026):**
- Add ws2atm.h, ws2ipdef.h, mstcipip.h, ws2tcpip.h (100% besides some inlined functions)
- Misc additions from Windows SDKs from after 26000.100 through 28000.1839
- Added custom helper functions LPSTRtoStr, an ANSI (CP_ACP) equivalent to the existing Unicode LPWSTRtoStr, and LPUTF8StrToStr, a UTF-8 equivalent.
- Added SAFEARRAY versions of variable C-style array types from tdh.h
- Continued Alias implementation
- Misc additions
- (Breaking change) The IP OPTIONS for getsockopt/setsockopt defined in winsock.h are for winsock 1.x; there's naming conflicts with the values
for the current values defined in ws2ipdef.h. Previously WDL only had the 1.x defs; the `WS_IP_OPTIONS` enum has been renamed `WS1_IP_OPTIONS` 
and all values prefixed with `WS1_`. The new version of the `WS_IP_OPTIONS` enum uses the current values for ws2_32 APIs from ws2ipdef.h.
- (Bug fix) WTS_PRODUCT_INFO[A,W] should just be PRODUCT_INFO[A,W]. The public symbol for typedef struct A {...} B; is B when they differ.

**Update (v9.3.700, 21 Jun 2026):** 
- Add dxgi1_7.h/.idl
- (Breaking change) DxgiUsageFlags enum renamed DXGI_USAGE to match SDK
- Add dxva2trace.h, dxva2swdev.h (NOTE: In the latter, DXVA2_VIDEOSAMPLE is renamed DXVA2_VIDEOSAMPLE_SW due to a name collision with DXVA2_VideoSample from dxva2api.h).\
Note: The DXVA2Trace_PostProcessing compiler constant is applied if present (you must still build a custom twinpack until these are inherited).
- Add dxdiag.h, dxmini.h
- Add d3d11shadertracing.h
- Add ExDispid.h
- Add webauthnplugin.h
- (Bug fix) wdAD APIs used GUID instead of UUID.
- (Bug fix) ID3D11On12Device2 missing method
- (Bug fix) D3D11_REGKEY_PATH escaping issue
- (Bug fix) D3D11_SHADER_TRACE_DESC union size incorrect

**Update (v9.3.698, 20 Jun 2026):** 
- Interface IShellDetails inexplicably missing
- Misc additions from Windows SDKs from after 26000.100 through 28000.1839
- (API Standards, breaking change) IActiveDesktop now uses proper types instead of As Any
- (Bug fix) IActiveDesktop GetDesktopItemByID dwID should be LongPtr
- (Bug fix) IActiveDesktopP2 appears to actually be named IADesktopP2. Unknown where other name originated.
- (Bug fix) SHFOLDERCUSTOMSETTINGS pclsid definition incorrect
- (Bug fix) CoClass DesktopGadget name typo
- (Bug fix) ICurrentWorkingDirectory::GetDirectory missing ByVal

**Update (v9.3.696, 18 Jun 2026):** 
- Add missing coclasses from ShObjIdl_core.idl
- Add some missing Media Foundation GUIDs
- (Bug fix) IShellIconOverlayIdentifier::GetOverlayInfo cchMax should be ByVal
- (Bug fix) IAppActivationUIInfo missing GetShowUI method
- (Bug fix) IFrameworkInputPane::Unadvise name typo

**Update (v9.3.694, 17 Jun 2026):** 
- Wrapper DLLs will now be provided for APIs that are only exported by static libraries and not yet supported by tB's static library feature.\
These DLLs can be obtained from the StaticWrappers folder in the project GitHub repo.\
First wrapper: muiload.h/muiload.lib. See wdStaticWrappers.twin for more information.
- Add debug constants from MS DIA docs/WINE's cvinfo.h 
- Add Bluetooth IOCTLs (bthioctl.h, 100%)
- Add codecapi.h
- Misc additions from Windows SDKs from after 26000.100 through 28000.1839 
- Add additional security and power consts/types from winnt.h
- (BREAKING CHANGE) SID_IDENTIFIER_AUTHORITY static UDT defs now use functions returning the full type, rather than a constant that must be placed in .Value(5) of a local variable. This impacts:\
SECURITY_NULL_SID_AUTHORITY, SECURITY_WORLD_SID_AUTHORITY, SECURITY_LOCAL_SID_AUTHORITY, SECURITY_CREATOR_SID_AUTHORITY, SECURITY_NON_UNIQUE_AUTHORITY, SECURITY_NT_AUTHORITY, SECURITY_RESOURCE_MANAGER_AUTHORITY, SECURITY_APP_PACKAGE_AUTHORITY, SECURITY_MANDATORY_LABEL_AUTHORITY, SECURITY_SCOPED_POLICY_ID_AUTHORITY, SECURITY_AUTHENTICATION_AUTHORITY, SECURITY_PROCESS_TRUST_AUTHORITY

**Update (v9.3.692, 12 Jun 2026):** 
- Misc additions from Windows SDKs from after 26000.100 through 28000.1839
- Minor custom d3d9 definitions added for compatibility with The trick's typelib.
- (Breaking change) For X64 CONTEXT struct I switched the active union arm as IMO the floating point registers are more common to need. CONTEXT_XMMSAVE is available with the old def.
- (Bug fix) IAttachmentExecute::SetClientGuid name typo
- (Bug fix) IID_ID3DXConstantTable duplicate definition

**Update (v9.3.688, 23 May 2026):** 
- Add d2d1effectauthor_1.h
- Add d3dx9anim.h
- Add DirectPlay Voice (dvoice.h, 100%; same differences vs dxvb dll as others) 
- (Bug fix) IID_IMarshalOptions function name typo

**Update (v9.3.686, 16 May 2026):** 
- Initial coverage of D3DX10 (d3dx10.h, d3dx10core.h, d3dx10tex.h, d3dx10async.h, d3dx10mesh.h 100%)
- Add d3d9on12.h, 100%
- Add DeleteBrowsingHistory.h, 100%
- Continued work to add [UseGetLastError(False)] for performance where appropriate.
- IDispError was missed in implementing ByVal UDTs
- Add common alias SendMessageLong (lParam=ByVal LongPtr)
- (API Standards, breaking change) IAdviseSink::OnRename now uses proper IMoniker type instead of LongPtr
- (API Standards, breaking change) STARTUPINFO size member is named cb, not cbSize
- (API Standards, breaking change) IDataObjectAsyncCapability, IThumbnailHandlerFactory now uses proper IBindCtx types.
- (API Standards, breaking change) NotifyServiceStatusChange[A] used -W UDT in argument.
- (API Standards, breaking change) PICTDESC hPalette should be named hpal.
- (API Standards) Some OLE functions now use As Any to be more correct than e.g. stdole.IPictureDisp. Not a breaking change.
- (Bug fix) D3D_SHADER_FEATURE_EXTENDED_COMMAND_INFO definition incorrect.
- (Bug fix) IXACT3Engine::PrepareStreamingWave no-byval-udt 32bit argument split missing end padding bytes.
- (Internal) Moved comdlg defs to comctl module.

**Update (v9.3.684, 29 Mar 2026):** 
- Added generic type CTypeHelper(Of T). This is designed to allow `CType(Of T)(pointer)` to work 
with basic types as it would with UDTs. The scenario that led to this was if you have e.g. a 
ByRef f As Single argument and you want to pass a pointer. ByVal LongPtr wouldn't work, but with 
this new helper, you can use `CType(Of CTypeHelper(Of Single))(ptr).x`. This works with arrays-- 
where the API is expecting a pointer to the first member of an array, this will still allow the 
API to read all of the members, not just the first one.\
For brevity this helper is also available as `TType(Of T)`
- Add X3DAudio for XACT3 (xact3d3.h, 100%)
- Add XAudio FX APIs from xapofx.h (100%)
- XACT3 now uses v3.7 GUIDs instead of 3.6.
- Add DX9 file handling interfaces (dxfile.h, 100%)
- (Bug fix) X3DAudioInitialize/X3DAudioCalculate should be CDecl. The former should also be a Sub. 
The X3DAUDIO_HANDLE arguments in both should take the type ByRef, not a Byte.
- (Bug fix) XAudio2 direct DLL exports are in xaudio2_9.dll, not _9d
- (Bug fix) ILRemoveLastID pidl should be ByVal

**Update (v9.3.682, 29 Mar 2026):** 
- Added XACT3 audio definitions (xact3.h, xact3wb.h, xma2defs.h 100%)  
Notably, these include not only the large inlined functions, but the full C++ type implementations 
with Subs within the UDTs. Additionally, these too have an extensive custom type set that has 
been preserved through Aliases.

**Update (v9.3.680, 28 Mar 2026):** 
- Added IMsoComponent/IMsoComponentManager for .NET interop use
- Added new MSVC compiler instrinsics implementations: _byteswap_ulong and _byteswap_ushort
- Misc Native API additions
- Continued work to add [UseGetLastError(False)] for performance where appropriate.
- (API Standards, breaking change) CreateThread, CreateRemoteThread[Ex] now specify proper lpThreadAttributes type. Change to ByVal vbNullPtr if 0 was used.
- (API Standards, breaking change) IEnumSpellingError should use PreserveSig  [#47](https://github.com/fafalone/WinDevLib/issues/47)
- (Bug fix) LdrOpenImageFileOptionsKey duplicate entry
- (Bug fix) RtlIsAnyDebuggerPresent used wrong offset for KUSER_SHARED_DATA
- (Bug fix) NoVersionLie custom option for IsWindowsVersionOrGreater was still subject to version lie.

**Update (v9.3.678, 27 Mar 2026):** 
- Updated D3D12 to match latest d3d12.h, d3d12compatibility.h, d3d12sdklayers.h, and d3d12video.h. Add d3d12compiler.h/.idl. (D3D12_SDK_VERSION = 619)
- netioapi.h now complete
- Continued work to add [UseGetLastError(False)] for performance where appropriate.
- Misc Native API additions
- (API Standards) IHttpSecurity now extends its base instead of duplicating the methods.
- (API Standards, breaking change) DS3DALG_* values are now proper UUIDs instead of Strings.
- (Bug fix) XInputGetBatteryInformation used wrong enum in TypeHint.
- (Bug fix) IDirectSound::CreateSoundBuffer last arg incorrect
- (Bug fix) IDirectSoundBuffer::Unlock definition incorrect

**Update (v9.3.676, 17 Mar 2026):** 
- Continued work to add [UseGetLastError(False)] for performance where appropriate.
- Add some missing SAFEARRAY APIs and now all are marked as [UseGetLastError(False)] for performance (they do not use it anyway)
- Direct3D 12 now implements ByVal UDTs
- IBindCtx, CoGetObject should take As Any to accommodate BINDOPTS2/3
- (API Standards, breaking change) IMoniker::IsRunning, GetDisplayName not consistent in taking IMoniker/IBindCtx
- (Breaking change) FormatMessage[A,W] now uses ByRef ParamArray for va_list instead of ByRef LongPtr.  
This will not break most uses that simply pass 0 or ByVal 0, but would impact uses that passed a pointer to a valid va_list memory structure.
- (Breaking change) TraceMessageVa now uses ByRef ParamArray for va_list instead of Any
- (Bug fix) TraceMessage no longer marked Unimplemented with missing vararg param 
- (Bug fix) ICatInformation::GetCategoryDesc incorrect for x64
- (Bug fix) Improper use of SAFEARRAY for C-type `FLOAT f[4]` etc defs  in ID3D12GraphicsCommandList
- (Bug fix) ID3D12Device8::CreateSamplerFeedbackUnorderedAccessView definition incorrect for 32bit

**Update (v9.3.674, 11 Mar 2026):** 
- Add some missing comctl constants and types
- (Bug fix) ImageList_CoCreateInstance definition incorrect for x64
- (Bug fix) NMTOOLBAR missing member. Also missing explicit A/W types.
- (Bug fix) TTOOLINFO[A,W] should be named TTTOOLINFO[A,W]. The old incorrect names have been left in as aliases to not break existing code.
- (Bug fix) TRACKBAR_CLASS definition incorrect
- (Bug fix) TVGETITEMPARTRECTINFO definition incorrect
- (Bug fix) NMTCKEYDOWN definition incorrect

**Update (v9.3.672, 11 Mar 2026):** 
- (Bug fix) IDataObject::DAdvise missing argument
- (WinDevLibImpl, bug fix) IDataObject::DAdvise missing argument

**Update (v9.3.670, 11 Mar 2026):** 
- Since WDL nows requires a higher minimum tB build for Alias support, the version gate
around ByVal UDTs has now been changed to an optional new compiler constant:  
WDL_NO_BYVAL_UDT is now available to use VBx-compatible definitions without ByVal UDTs.
- Updated WebView2 defs to latest stable release 1.0.3800.47
- GetTextExtentExPointI, IDvdInfo2::GetDVDDirectory now use more convenient LongPtr/String instead of ByRef Integer for a string input
- (API Standards, breaking change) IOleInPlaceSite::GetWindowContext, IOleInPlaceObject::SetObjectRects
now use proper ByRef types 
- (Bug fix) IDropSource::QueryContinueDrag missing argument
- (Bug fix) IEnumOLEVERB::Next, ICategorizer::GetDescription, ICategoryProvider::GetCategoryName, IBandSite::QueryBand, 
IOpenControlPanel::GetPath, IPropertySystem::FormatForDisplay, ICDBurn::GetRecordedDriveLetter, UrlGetPartW, 
UrlApplySchemeW, CryptSetAsyncParam, CryptGetAsyncParam, PathCompactPathExW, PathRelativePathToW, IImageList2::GetOriginalSize, 
IAdviseSink::OnViewChange, NotifyServiceStatusChange[A,W] definitions incorrect 
- (WinDevLibImpl, bug fix) IEnumOLEVERB::Next definition incorrect 

**Update (v9.2.668, 10 Mar 2026):** 
- Add DirectMusic for legacy compatibility
- Add missing DirectShow header dmort.h (100%)
- Misc Native API additions
- Continued Alias implementation
- (Bug fix) Some D3D_BLOB_TEST_* values incorrect.
- (Bug fix) RtlCompareUnicodeString return type incorrect

**Update (v9.2.664, 08 Mar 2026):** 
- Add additional DirectComposition interfaces/APIs from newer SDK/for newer Win10/11
- (Breaking change) IDCompositionAnimation::SetAbsoluteBeginTime now uses proper LARGE_INTEGER type.
- (Breaking change) NMLVLINK now uses proper member names from SDK to conform to WDL API Standards.
- (Bug fix) L_MAX_URL_LENGTH value incorrect, subsequently breaking NMLVLINK, NMLVEMPTYMARKUP etc

**Update (v9.2.662, 08 Mar 2026):** 
- Add minidumpapiset.h (100% inc delegates, inlines, and aliases)
- (Breaking change) WinHttpCrackUrl/WinHttpCreateUrl now use an alternate UDT, WINHTTP_URL_COMPONENTS, since
 it uses alternate values for the nScheme member. The SDK has these two definitions in direct conflict.
- (Breaking change) The WCHARtoSTR helper function now has two Optional arguments:  
bStopOnNull - Ends the string if a null character is encountered. This is True by default, where previously the
string would be continued and null characters simply ignored.  
bFilterNull - Sets whether to include null characters in the destination string. This is False by default, where previously
null characters would be ignored. This optional only applies if bStopOnNull is False.
- Misc API additions
- (Bug fix) INSTALLDATA missing union substitution padding on x64.
- (Bug fix) SetCurrentProcessExplicitAppUserModelID String overload missing DeclareWide.

**Update (v9.2.660, 01 Mar 2026):** 
- Misc Native API additions
- Additional error constants
- (Bug fix) IMediaEvent::GetEvent lParams should be ByRef

**Update (v9.2.658, 28 Feb 2026):** 
- Add additional SQL APIs from odbcinst.h (100%)  
   Includes custom ANSI versions; the entry points for them are the unmarked versions remapped to Unicode,
   so custom versions with -A suffixes are aliased to them instead.
- (Bug fix) SECURITY_TRUSTED_INSTALLER_RID2/5 were specified as decimal literals but were above the signed
 long limit, so would overflow when assigned to a Long as done in typical usage. Changed to hex literals.

**Update (v9.2.656, 25 Feb 2026):** 
- Add initial coverage of odbc32.dll SQL APIs; sqltypes.h, sql.h, sqlext.h, sqlucode.h 100%  
Note: Since these have their own complete, unique type set, original types are preserved via aliases
 rather than mapped to intrinsic types.  
Note: SQLCHAR/SQLWCHAR are aliased to String as they're exclusively used in this way.  
Note: OBDC_STD is supported if defined (is not by default).  
- Add capture and MCI window APIs from vfw.h
- Add ShellHandwriting.h/.idl (Note: APIs do not appear in any DLL; they may only exist in C .lib files)
- (Bug fix) BIND_OPTS3 definition incorrect
- (Bug fix) IRecordInfo::RecordCreate incorrect for x64
- (Bug fix) IMFProtectedEnvironmentAccess::ReadGRL, IMFSignedLibrary::GetProcedureAddress, IMF2DBuffer2::Lock2DSize,
IMF2DBuffer::Lock2D,GetScanline0AndPitch ByVal/ByRef


**Update (v9.2.653, 29 Jan 2026):** 
- (API Standards, BREAKING CHANGES) Non-ANSI APIs with As Any should be using DeclareWide. This was inconsistently applied. 
Fixing this will be ongoing. 
- (API Standards, BREAKING CHANGE) GetFileInformationByHandleEx should use As Any for multiple UDT PVOID.
- (Bug fix) ID3D10Blob::GetBufferPointer definition incorrect
- (Bug fix) EnumCalendarInfoExEx, lstrlen used String without DeclareWide when expecting LPWSTR
- (Bug fix) IMediaObjectInPlace::GetLatency arg should be ByRef
- (Bug fix) IMFAsyncCallbackLogging definition issues; Implements-compat version added to WinDevLibImpl
- (WinDevLibImpl, bug fix) Some MF interfaces did not have [PreserveSig] commented out

**Update (v9.2.651, 28 Jan 2026):** 
- Add htiface.h/.idl, htiframe.h/.idl 100%
- Misc native API additions
- Added constants for backwards compatibility with NeHe's OpenGL typelib
- (Bug fix) Corrected a number of constants in the form of Const x = &H8000-FFFF as these would 
improperly become negative Integer types.

**Update (v9.2.648, 25 Jan 2026):** 
- (BREAKING CHANGE) For compatibility with existing OpenGL work, void* arguments have been changed from ByVal As LongPtr to ByRef As Any, except in cases where it's explicitly asking for a pointer.
- Misc native API additions
- (Bug fix) D2D1_VECTOR_3F Alias/Type duplicate 

**Update (v9.2.646, 24 Jan 2026):** 
- Added Intel vendor-specific and WGL extensions OpenGL functions. 
- Added WFP ALE Endpoint APIs (fwpstypes.h 100%, fwpsu.h minimal)
- Misc native API additions
- Continued implementation of Alias types
- (Bug fix) PROCESS_MITIGATION_POLICY_INFORMATION union size incorrect
- (Bug fix) CLSID_SchedulingAgent should be CLSID_CSchedulingAgent

**Update (v9.2.644, 23 Jan 2026):** 
- Added AMD and NVIDIA vendor-specific OpenGL functions. OpenGL coverage is now complete.
- Add Software Licensing APIs (slpublic.h, slerror.h, sliddefs.h 100%)
- Add some missing DispIds for shell interfaces

**Update (v9.2.643, 22 Jan 2026):** 
- (Bug fix) bind/ws_bind namelen should be ByVal

**Update (v9.2.642, 18 Jan 2026):** 
- Add missing interfaces and consts from ShObjIdl_core.h
- Add missing interfaces and consts from DocObj.h/.idl
- GLchar/GLcharARB is now LongPtr since String would pass Unicode
- Misc native API additions
- (Bug fix) IPrint::Print definition incorrect
- (Bug fix) RtlSetProcessIsCritical, RtlSetThreadIsCritical missing CDecl 
- (Bug fix) PFNGLSHADERSOURCEPROC missing argument
- (Bug fix) Many OpenGL constants were not properly marked as Long
- NOTE: twinBASIC Beta 954 or newer is required for the OpenGL delegates

**Update (v9.2.640, 15 Jan 2026):** 
- Added OpenGL EXT and MS vendor-specific functions
- opengl32, glu32, and GDI+ APIs now use `[UseGetLastError(False)]` for performance, since they don't use SetLastError.
- Added compiler const WDL_NO_GL to disable OpenGL.
- (Bug fix) BitmapData last member should be LongPtr [#44](https://github.com/fafalone/WinDevLib/issues/44)

**Update (v9.2.639, 13 Jan 2026):** 
- (Bug fix) glu.h functions are DLL exports from glu32.dll, not loaded by wglGetProcAddress

**Update (v9.2.638, 13 Jan 2026):** 
- Added initial OpenGL coverage.  
-- Included: Windows SDK gl.h, glu.h; OpenGL 1.2-4.6; ARB approved extension; FreeGLUT. Planned but not yet included: EXT functions, vendor-specific functions.  
-- Note: Most functions are loaded dynamically, and a context must be created first.\
 WDL will automatically initialize all dynamic functions on the first use of any dynamic function. Thanks to Wayne Phillips for the technique.
- GdipAddPathStringI is missing [#42](https://github.com/fafalone/WinDevLib/issues/42)
- (Bug fix) GdipPathIterNextMarkerPath, GdipBitmapApplyEffect, GdipBitmapCreateApplyEffect definitions incorrect [#43](https://github.com/fafalone/WinDevLib/issues/43)
 

**Update (v9.2.634, 27 Dec 2025):** 
- Began process of implementing Alias syntax:  
-- **twinBASIC Beta 923 or newer is now required.** This is impractical to version-gate, therefore support for old tB betas is ending.
-- `CBoolean` added as alias for `Byte`, all `BOOLEAN` C types will be changed  
-- oleexp.tlb public aliases added and usages being restored (e.g. REFERENCE_TIME)  
-- ANSI/Unicode UDTs will use an alias for the non-explicit version  
-- UDT aliases will be used, e.g. D2D1_POINT_2F for D2D_POINT_2F 
-- Not all C types will be used; only where they're far removed from their underlying  
type. Like DWORD wouldn't be used, but D2D1_TAG would be as that's not clearly just an 
alternate for LongLong. Short wouldn't be used but ATOM would.  
-- This will be an ongoing process as to not hold up bug fixes and new features.
- Additional urlmon.h content
- Add missing DateTime notify type aliases (e.g. NMDATETIMEFORMATQUERY for NMDATETIMEFORMATQUERYW)
- (Breaking change) ZONEATTRIBUTES now uses proper Integer type for arrays
- (Bug fix) IMediaSample::GetPointer incorrect for x64
- (Bug fix) IMediaSample::GetMediaType, IEnumMediaTypes::Next definitions incorrect
- (Bug fix) COMBOBOXEXITEM improperly used String; renamed to COMBOBOXEXITEMA and alias for W version added.  
NMCOMBOBOXEX corrected to match. Same bug fixed for NMCBEDRAGBEGIN and NMCBEENDEDIT.
- (Bug fix) Huge number of ByVals that should be ByRef in DX11/12 interfaces.
- (Bug fix) GetComponentIDFromCLSSPEC missing argument
- (Bug fix) SetupComm definition incorrect for x64

**Update (v9.2.632, 09 Dec 2025):** 
- Added a number of missing combaseapi.h APIs to bring coverage to 100%
- Added Enclave APIs (ntenclv.h, winenclave.h, winenclaveapi.h 100% inc. delegates)
- Added IORing APIs (ioringapi.h, ntioring_x.h 100%)
- Added 100% coverage of wofapi.h
- Added monitor/video IOCTL defs (ntddvdeo.h, 100%)
- Added additional ntddvol.h IOCTL defs to bring coverage to 100%

**Update (v9.2.630, 06 Dec 2025):** 
- Added AppxPackaging.h/.idl, 100%
- Added XmlDom.idl, 100% -- This covers IXMLDOMDocument used in other headers and related interfaces/coclasses,
 and also covers the XMLHttpRequest object, but does not cover the full MSXML library (msxml[6].h)
- Some additional XML interfacesfrom msxml.
- Misc Native API additions.
- (Bug fix) For ListView macros, changed numerous improper ByRef 0 SendMessage lParam arguments to ByVal 0. Misc other corrections.
- (Bug fix) DbgPrint paramarray should be ByVal 

**Update (v9.2.627, 04 Dec 2025):**
- (Bug fix) IDsObjectPicker interface id incorrect, IID_IDsObjectPicker definition incorrect
- (WinDevLibImpl) Add IMoniker

**Update (v9.2.626, 03 Dec 2025):**
- **BREAKING CHANGES** Work has begun to standardize variable C-style array substitutions and make them able to
 work with tB's ability to turn off array bounds checking per-procedure. Types that used a buffer for a reasonable
 guess at the maximum are unchanged. If a 1-member array was omitted, it's now added. If it used a SAFEARRAY, it 
 will be changed to a single-member array and the SAFEARRAY version will be offered seperately with a `_sa` suffix.\
 This will be ongoing work due to the volume and lack of consistent labeling.
- **BREAKING CHANGE** Due to a recurring and current bug with inability to resolve `ShowWindow` (API)
vs `SHOWWINDOW` (Enum), the latter has been renamed to `eSHOWWINDOW`
- Large expansion of UDTs etc for queries to D3DKMTQueryAdapterInfo and D3DKMTQueryStatistics
- Added custom helpers toPOINT[F] and toSIZE to easily convert an x,y to the UDTs
- Added missing mciapi.h APIs, and macros + delegates
- Misc additions
- (Bug fix) mciGetYieldProc return type incorrect
- (Bug fix) OpenDedicatedMemoryPartition, QueryPartitionInformation are in kernelbase, not kernel32.

**Update (v9.2.624, 19 Nov 2025):**
- Added common ETW MOF structs
- Added helpers DEFINE_GUID, toPOINT[F], toSIZE
- (Bug fix) Two ByVal UDT APIs not version gated.

**Update (v9.2.622, 18 Nov 2025):**
- **MAJOR BREAKING CHANGES** twinBASIC now supports ByVal UDTs and WinDevLib will now also use these in all
 applicable situations. The initial conversion has been completed for all files. All types >8 bytes were 
 easy to identify as these had separate 32/64bit defs; 8 byte types should be complete as all uses of
 LongLong were examined. However for less than 8 bytes, it's possible some were missed if they weren't
 tagged, so reviewing for these will be ongoing and lengthy. Please notify me of any UDTs that should
 now be ByVal that were missed.\
 These changes are version gated, so are only active in tB Beta 896 and newer and the old definitions are
 still active in Beta 895 and earlier.\
 Please report any crashes or related bugs.
- Added custom helper WCHARtoSTR. Converts an Integer arrat of WCHARs to a tB String (BSTR). 
- Misc additions
- (Bug fix) IApplicationDesignModeSettings::IsApplicationViewStateSupported last argument should be ByRef.
- (Bug fix) ID3D12VideoEncoder::GetCodecProfile,GetCodecConfiguration defs incorrect
- (Bug fix) ID2D1Transform::MapInvalidRect definition incorrect for 32bit
- (Bug fix) GdipWarpPath definition incorrect for 32bit

**Update (v9.1.620, 14 Nov 2025):**
- Added ComDB APIs (msports.h, 100% inc. delegates)
- Added some missing functions from errhandlingapi.h to bring coverage to 100%

**Update (v9.1.618, 04 Nov 2025):**
- Additional native APIs, inc dozens of missing types for NtQuerySystemInformation- I believe they're now all present
 through the latest phnt header covering through Win11 25H2
- Numerous arguments made optional for signature compatibility with oleexp.tlb.
- (Bug fix) Direct3DCreate9 definition incorrect
- (Bug fix) D3DPERF_ APIs used String without DeclareWide when LPCWSTR was expected


**Update (v9.1.614, 01 Nov 2025):**
- Added D3D Compiler interfaces (dxcapi.h, 100%)
- Added DsGetDC.h (100%)
- Additional undocumented shell interfaces and APIs
- Additional native APIs
- Additional types/consts for DeviceIoControl commands

**Update (v9.1.612, 30 Oct 2025):**
- Added WebDAV APIs (davclient.h, 100% inc. delegates)
- Additional native APIs
- (Bug fix) ITaskbarList3 missing method

**Update (v9.1.610, 27 Oct 2025):**
- (BREAKING CHANGE) LdrGetDllHandle now uses phnt signature of ByRef DllCharacteristics As Long for 2nd argument
- Additional loader, native, and low level actctx APIs
- (Bug fix) Some Websocket APIs used String for PCSTR* 

**Update (v9.1.608, 26 Oct 2025):**
- Experimental: WDL_QUALIFY compiler const will remove everything except interfaces and coclasses from the global
 namespace and require it to be prefixed with "WinDevLib."
- Added coverage of SubAuth.h (100%, inc delegates)
- (Bug fix) ISecurityInformation::GetSecurity missing argument
- (Bug fix) IEffectivePermission2 incorrect argument and API Standards noncompliance
- (Bug fix) MEMORY_BASIC_INFORMATION extra member in 32bit

**Update (v9.1.607, 16 Oct 2025):**
- (Bug fix) GetEnvironmentStrings[A], GetCommandLine[A], StrCat[A], StrCpyN[A], CharUpper[A], CharLower[A], 
      D3D10GetPixelShaderProfile, D3D10GetVertexShaderProfile, D3D10GetGeometryShaderProfile had String returns
      for non-BSTR strings, causing access violations or incorrect values.
- (WinDevLibImpl) Added Media Foundation PreserveSig notify interfaces. You *should* be able to use the
   versions in WinDevLib main, and indeed IMFTimedTextNotify has PreserveSig commented out and appears to
   work, but just in case I added them.
- (WinDevLibImpl) Removed empty modules since all they did was cause name conflicts.

**Update (v9.1.606, 10 Oct 2025):**
- Added Microsoft Active Accessibility Text Services interfaces/coclasses (MSAAText.h/.idl, TextStor.h/.idl 100%)
- Added many Comctl/dwn/uxtheme overloads for using either String or LongPtr/StrPtr
- Restored version gating around va_list APIs per https://github.com/fafalone/WinDevLib/issues/41
- Remaining _CONTEXT usages changed to CONTEXT.
- Misc Native API additions
- (Bug fix) wvnsprintfW definition incorrect
- (Bug fix) DrawShadowText expects LPCWSTR but used String without DeclareWide (now overloaded to accept either properly)

**Update (v9.1.603, 24 Sep 2025):**
- Some additional process heap APIs
- Misc bug fixes and API standards corrections
- (Bug fix) ICallFrameWalker, D3D10CreateBlob ByVal/ByRef
- (Bug fix) ISearchCatalogManager::GetParameter definition incorrect
- (Bug fix) IViewObject::Draw definition incorrect for x64

**Update (v9.1.602, 24 Sep 2025):**
- Added numerous missing COM APIs/interfaces from objidl.idl, objidlbase.idl and objbase.h
- (Bug fix) Numerous instances of LongPtr that should be As Any and ByVal/ByRef mixups in additions from last release.

**Update (v9.1.600, 23 Sep 2025):**
- Added numerous missing COM APIs/interfaces from objidl.idl, objidlbase.idl and objbase.h
- (Bug fix) CoFileTimeNow PreserveSig(False) overload definition incorrect.
- (Bug fix) Some 'As GUID' arguments escaped replacement with UUID.

**Update (v9.1.596, 21 Sep 2025):**
- Added missing standard shell header tlogstg.h/.idl (100%)
- Added missing standard shell header PathCch.h (100%)
- Added missing standard shell header ScrnSave.h (95%; some constants were highly generic names and skipped)
  Note: ids* constants prefixed with scrnsv_ and placed in enum ScreenSaverIDs.
- Added missing standard shell header appmgmt.h. Note: Some constants with simple, common names had prefixes added. See header region in wdAPI.twin.
- Added missing standard shell header Reconcil.h (100%)
- Added ActiveIMM interfaces (Dimm.h/.idl, 100%)
  
**Update (v9.1.595, 06 Sep 2025):**
- (Bug fix) ID2D1DeviceContext5::CreateSvgDocument missing argument
- (Bug fix/API Standards) Many uses of Currency not replaced with LongLong (where not explicitly Currency in the SDK). In some cases this would have caused improper alignment.

**Update (v9.1.594, 03 Sep 2025):**
- Added Direct3D 8 and DirectPlay interfaces for additional dxvb conversions. I now intend to cover all DXVB equivalent C defs.
- (Bug fix) Duplicated consts MDITILE_* and MDIS_ALLCHILDSTYLES, LOGONID_CURRENT, SERVERNAME_CURRENT, D3D11_DEFAULT_SLOPE_SCALED_DEPTH_BIAS,
      D3D11_DEFAULT_VIEWPORT_MAX_DEPTH, D3D11_DEFAULT_VIEWPORT_MIN_DEPTH, OLEIVERB_PROPERTIES, DISPID_IADCCTL_*, DVB_ST_PID_16/17/18/19/20,
      WINSTATIONNAME_LENGTH, and DOMAIN_LENGTHDOMAIN_LENGTH.
  
**Update (v9.1.592, 29 Aug 2025):**
- (Bug fix) hostent and netent definitions incorrect (https://github.com/fafalone/WinDevLib/issues/40)

**Update (v9.1.591, 27 Aug 2025):**
- (Bug fix) Some DirectDraw interfaces missing correct inheritance
- 
**Update (v9.1.590, 27 Aug 2025):**
- Added SENS APIs/interfaces (SensAPI.h, Sens.h, SensEvts.idl 100%)
- Added GetProcAddress overload (https://github.com/fafalone/WinDevLib/issues/38)
- (Bug fix) SCardUIDlgSelectCard[A,W], GetOpenCardName[A,W] are in scarddlg.dll, not winscard.dll
- (Bug fix) PostMessage[A,W] wParam arg incorrect for x64 (https://github.com/fafalone/WinDevLib/issues/39)

**Update (v9.1.588, 09 Aug 2025):**
- Misc API additions for upcoming project

**Update (v9.1.586, 09 Aug 2025):**
- Added HTTP Server API (http.h, 100% inc. macros)
- Added Image Color Management / Windows Color System APIs (icm.h, wcsplugin.h/.idl, 100%)
- Misc API additions

**Update (v9.1.585, 03 Aug 2025):**
- (Bug fix) New DirectInput interfaces used stdole.GUID

**Update (v9.1.584, 02 Aug 2025):**
- Added DirectInput (dinput.h, 100% inc. macros, delegates and statically exported data)
- Added WMI utility interfaces (WMIUtils.h/.idl, 100%; the system typelib for this is full of unsupported types)
- (Bug fix) Many helper functions used ByRef instead of ByVal for in only args, which causes issues with other functions that call them.

**Update (v9.1.581, 30 Jul 2025):**
- Some new WBEM interfaces used inconvenient LongPtr instead of ByRef Interface
**Update (v9.1.580, 29 Jul 2025):**
- Added WBEM Client COM interfaces (WbemCli.h/.idl, 100%). Note: WDL will not duplicate the WMI Scripting Library, and in most cases you should use that.
- Misc. API additions

**Update (v9.1.578, 29 Jul 2025):**
- Add coverage of COM interceptors (callobj.h, 100%)
- Add coverage of WinNls32.h, ime.h (100%)
- Add coverage of poclass.h (100%)
- Misc. API additions
- (Bug fix) WNetDisconnectDialog name incorrect; WNetRestoreSingleConnectionA does not exist

**Update (v9.1.572, 25 Jul 2025):**
- Added deleted file restore APIs (fmapi.dll)
- Breaking Change: NtCreateToken[Ex] now uses proper LARGE_INTEGER type instead of LongLong.
- Added numerous missing keys from propkey.h added from when modPKEY was initially done with the
   Windows 7 SDK to the latest Windows 11 SDK. 
- Breaking Change: IEnumExplorerCommand::Next now returns HRESULT; Implements version added to WinDevLibImpl. 
- Misc. API additions

**Update (v9.1.570, 15 Jul 2025):**
- **BREAKING CHANGES** 
   - LUID_AND_ATTRIBUTES LUID member is not a pointer so "pLuid" was not only 
       wrong but misleading. Now just Luid to match SDK.
   - TOKEN_OWNER and TOKEN_PRIMARY_GROUP members now use their name rather than type.
- Updated WebView2 definitions to match stable release 1.0.3351.48 
- Added windowsx.h macros for ListBox, ComboBox, and ScrollBar.
- Misc API additions (inc. native api sync and richedit undoc'd)
- (Bug fix) Duplicated constant ST_PLACEHOLDERTEXT 
- (Bug fix) NtCreateToken / NtCreateTokenEx missing ObjectAttributes argument.
  
**Update (v9.1.567, 08 Jul 2025):**
- IDWriteColorGlyphRunEnumerator had its GetCurrentRun method named GetCurrentRun1, which would be confusing when IDWriteColorGlyphRunEnumerator1 was just GetCurrentRun. They're both GetCurrentRun now as they are in SDK. 
- (Bug fix) IFileOperationProgressSink::PostNewItem missing argument.

**Update (v9.1.566, 02 Jul 2025):**
- Added coclasses for ListView subitem controls (using their common CLSID-derived names,
   CBooleanControl for CLSID_CBooleanControl, etc).
- Added DirectShow BDA interfaces not covered by VBx/tB compatible tuner typelib. 
- Some DirectWrite enum values from dwrite.h were missing.
- Added numerous additional PE header types/consts from winnt.h.
- Added undocumented IGlobalOptions/ISecurityOptions and GlobalOptions coclass.
- Misc API additions
- (Bug fix) DWM_TIMING_INFO and DWM_THUMBNAIL_PROPERTIES missing req'd PackingAlignment attrib.

**Update (v9.1.564, 22 Jun 2025):**
- **IMPORTANT:** WinDevLib now requires twinBASIC Beta 814 or newer, *regardless of whether you're
  using anything new.* This is due a longstanding bug concerning the size of packages, and WDL is 
  now large enough that it triggers this bug. 
- (API Standards) **BREAKING CHANGE** :: Shell functions taking pidl arrays were inconsistently
  defined. Some took ByVal and some took ByRef (VarPtr(pidls(0)) vs just pidls(0)). For the sake
  of consistency, correctness, and WDL API standards, SHCreateShellItemArrayFromIDLists, SHCreateDataObject, 
  SHCreateFileDataObject, and IDefaultFolderMenuInitialize::Initialize have now been changed to 
  use the more correct ByRef semantics. Where you passed `VarPtr(pidls(0))` you'll need to change
  that to just `pidls(0)`. oleexp will also change in its next release.
- Added some urlmon.h content that was strongly related to that already included.
- Added all error consts from sherrors.h
- Added META_ metafile function codes missing from current SDK headers (but present in older ones)
- AVISave[A,W] functions no longer [Unimplemented] 
- PROPVARIANT APIs now all take As Any to accomonodate use of `PROPVARIANT` UDT as well as Variant. Most
  inlined APIs do not yet, pending a bug fix in overload resolution. 
- New helpers InitPropVariantFromStringPtr/VariantSetTypePtr for versions of the original that take 
  a LongPtr to a Variant/PROPVARIANT instead. LongPtr for String overloads for InitPropVariantFromString[Ptr].
- For compatibility, IPropertyValue will now use `PROPVARIANT` UDT instead of tB Variant.
- (Bug fix) IPropertyValue::InitValue definition incorrect.

  
**Update (v9.0.562, 13 Jun 2025):**
- Added some remaining DirectShow content (dvdif.h 100%, strmif.h now 100%)
- (Bug fix) STRRET did not account for x64 union padding. 

**Update (v9.0.560, 12 Jun 2025):**
- Added complete coverage of DirectDraw (ddraw.h, ddstream.h 100%)
  - (While highly similar, this is not equivalent to the DX7VB implementation. That uses
    a C++ intermediate that rewrites and translates a lot of stuff; it's not practical
    to reimplement. If anyone finds themselves struggling with a missing helper from that,
    I can help with a reimplementation. Note that other DirectX 7 and 8 technologies won't
    be added in the near term; DirectDraw was added for a DirectShow expansion)
- Added legacy DDraw Video Mixer interfaces (vmr9.h, vmr9.idl, vmrender.idl 100%), Video 
   (amvideo.h 100%), and Video Port interfaces (Dvp.h 100%)
- Major expansion DirectShow coverage (axextend.idl, amvideo.h, amaudio.h, MpegTypes.h, VpConfig.h,
    VpTypes.h, dvdmedia.h, edevdefs.h/xprtdefs.h, amparse.h, vidcap.h/.idl, dmodshow.h/.idl, 
    CameraUIControl.h/.idl, il21dec.h, iwstdec.h 100%)
- Added all DXVA types and interfaces (dxva.h, 100%; DXVA2 and DXVAHD already covered)
- More D3DX coverage (d3dx9xof.h, d3dx9mesh.h, d3dx9shape.h, d3d9xmath.h 100%)
- Added missing evr.h APIs.
- New project flag: WDL_NO_DIRECTX. Excludes directly all DirectX technologies:  
   Media Foundation is considered part of and is tightly linked with it, and is also excluded.  
   WinML is dependent on it and also excluded.  
   Some parts of WIC, TextServices (RichEdit), and WMDM have DirectX interfaces replaced with IUnknown.  
   This is part of a planned series of flags to disable major components you don't need to limit how
   much is in the symbol table for Intellisense. Everything will remain enabled by default* until tB
   supports namespaces properly (far in the future).  
    - * Constants requiring a flag to be enabled now will remain that way.
- WINDEVLIB_LITE flag now also disables GDIP, ETW, WIM, and, XAudio inlines.
- Other flags shortened or modified for consistency:    
   WINDEVLIB_NO_WS_ALIASES -> WDL_NO_WS_ALIASES   
   WINDEVLIB_COMCTL_LIB_DEFINED -> WDL_NO_COMCTL   
   WINDEVLIB_DLGSH -> WDL_DLGSH  
   WINDEVLIB_NOQUADLI -> WDL_NOQUADLI  
   WINDEVLIB_AVOID_INTRINSICS -> WDL_AVOID_INTRINSICS   
   WINDEVLIB_NOLIBS -> WDL_NO_LIBS  
   ADS_DEFINED -> WDL_ADS_DEFINED   
   WINDEVLIB_NO_DELEGATES -> WDL_NO_DELEGATES (still disabled)  
   WINDEVLIB_XAUDIO8 -> WDL_XAUDIO8   
   WINDEVLIB_NOMATH -> WDL_NO_MATH   
- wvnsprintf and wvsprintf reinstated. This requires tB Beta 797 or newer. For the next few months,
   these will be gated off in `#If TWINBASIC_BUILD >= 797` version checks so the minimum for the whole
   project isn't raised, but that will change eventually.
- (Bug fix) A handful of GUID function (IID_, GUID_, etc) were wrongly defined and would return GUID_NULL.
- (Bug fix) Some duplicated enum values.
- (Internal) Changelog/readme markdown files formatted for markdown preview mode now that it's default.  
   Reminder: If you're reading this on the web, you can also view this changelog by navigating to the WDL
   package in the Project Explorer under Packages. This is updated with every new release.

---

For earlier version history, see CHANGELOG.md

