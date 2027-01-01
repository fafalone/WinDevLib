

- Add remaining IENamespaceControl.idl (now 100%)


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
- (Bug fix) MKREDUCE enum, BIND_INTERRUPTABLE, GPS_MASK_VALID, REGSTR_PATH_SPECIAL_FOLDERS, E_NOT_SET, E_NOT_VALID_STATE, E_INSUFFICIENT_BUFFER, E_NOT_SUFFICIENT_BUFFER, E_TIME_SENSITIVE_THREAD, E_NO_TASK_QUEUE, CONNECT_E_NOCONNECTION, STATUS_VOLUME_UPGRADE_NOT_NEEDED, STATUS_VOLUME_UPGRADE_PENDING,  values incorrect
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
- Add pdh.h, pdhmsg.h (previously only minimal coverage, now 100%); add loadperf.h (100%)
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
- (Bug fix) HDLAYOUT both members should be LongPtr.
- (Bug fix) HDN_ notification codes with ANSI/Unicode versions had their undifferentiated versions improperly aliased to ANSI.
- (Bug fix) NMTVASYNCDRAW.pimldp should be LongPtr.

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
For brevity this helper is also available as `TType(Of T)` (e.g. `CType(Of TType(Of Single))(ptr).x`)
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
- (BREAKING CHANGE) For compatibility with existing OpenGL work, void* arguments have been changed from 
ByVal As LongPtr to ByRef As Any, except in cases where it's explicitly asking for a pointer.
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
- Added AMD and NVIDIA vendor-specific OpenGL functions.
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

**Update (v9.2.633, 09 Dec 2025):** 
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
- (Bug fix) New DirectInput interfaces used stdole.GUID.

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
- IDWriteColorGlyphRunEnumerator had its GetCurrentRun method named GetCurrentRun1,
  which would be confusing when IDWriteColorGlyphRunEnumerator1 was just GetCurrentRun.
  They're both GetCurrentRun now as they are in SDK. 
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
  use the more correct ByRef semantics. Where you passed VarPtr(pidls(0)) you'll need to change
  that to just pidls(0). oleexp will also change in its next release.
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

**Update (v8.12.552, 06 Jun 2025):**
- More D3DX coverage (d3dx11.h, d3dx11async.h). 
  - Note: D3DX11 APIs use d3dx11_43.dll, and D3D9X APIs use d3dx9_43.dll. These are the most recent versions,
        but may not be included with Windows 10 and 11 installations. It's recommended you obtain the June 2010
        DirectX SDK for redistributable files you can install. You can also downgrade to installed versions.
        https://www.microsoft.com/en-us/download/details.aspx?id=6812
        https://www.microsoft.com/en-us/download/details.aspx?id=8109
- Added missing constants for IFilter HRESULTs.
- Added NTQuery.h coverage
- Added appnotify.h coverage (100%)
- Added missing WIN32_FILE_ATTRIBUTE_DATA
- Misc API additions
- (Bug fix) IFilter::GetValue definition incorrect.

**Update (v8.12.550, 05 Jun 2025):**
- Added some D3DX coverage (d3dx9core.h, d3d9x.h, d3d9xshader.h, d3d9xtex.h, d3dx11core.h, d3dx11tex.h 100%)
- Added additional Winsock APIs (ws_closesocket from ws2api; then WS2spi.h partial, SpOrder.h 100%)
- Added numerous missing shlwapi aliases and some missing functions.
- Added Filter Manager usermode APIs (fltUserStructures.h, fltUser.h 100%)
- wvsprintf[A,W] didn't make use of ByRef ParamArray args As Any()
- (API Standards) Changed numerous byte array inputs typed as Byte to As Any to conform with standard.
- (API Standards) StrCpy didn't use String.
- (Bug fix) Duplicated constant: FACILITY_HID_ERROR_CODE
- (Bug fix) IAMMediaTypeSample::GetPointer incorrectly returned Byte instead of LongPtr for a double pointer.
- (Bug fix) String overload for StrCmpLogicalW didn't use DeclareWide
- (Bug fix) WSASocket invalid duplicate (Thanks to forliny)
- (Bug fix) COINIT_MULTITHREADED value incorrect (Thanks to forliny)
- (Disabled) wvnsprintf and wvsprintf functions commented out pending tB bugfix

**Update (v8.12.544, 27 May 2025):**
- Added additional Media Foundation interfaces/APIs from wmcontainer.h, ksopmapi.h, opmapi.h (100%)
- Added additional DirectShow interfaces (axcore.idl, now 100%; medparam.h, dmoreg.h 100%)
- (Bug fix) GetMem(Of T) helper generic broken

**Update (v8.12.542, 24 May 2025):**
- Added DXGI debug interfaces/APIs (dxgidebug.h, 100%)
- Added effect processor CLSIDs, MEDIASUBTYPE_ GUIDs, and MFPKEY_ PROPERTYKEYs from wmcodecdsp.h
- Added structs/guids from dxva9typ.h (100%)
- Added some additional undocumented RichEdit constants/enums/types.
- (Bug fix) DCast helper wasn't working with a UDT as the source.
- (Bug fix) MAX_DEINTERLACE_SURFACES value incorrect.

**Update (v8.12.539, 21 May 2025):**
- (Bug fix) Several ByRef As Byte that should be ByRef As LongPtr in Media Foundation interfaces.
- (Bug fix) Numerous ByVal/ByRef mixups in Media Foundation interfaces. 

**Update (v8.12.538, 20 May 2025):**
- Added SmartCard API (winscard.h, winsmcrd.h, SCardErr.h 100% inc delegates etc)
- Added SSL-related APIs from schannel.h (100% including delegates etc)
- Added numerous missing WIC error consts
- Helper generic DCast now includes a safety check that the source type isn't smaller than the destination
  type, and if it is, only copies the number of bytes in the source.
- The following interfaces are clearly meant to be used with Implements but used [PreserveSig]\ 
      IMFTimedTextNotify, IMFMediaSourceExtensionNotify, IMFBufferListNotify, IMFBufferListNotify
      IMFMediaEngineNeedKeyNotify, IMFMediaEngineEMENotify, IMFMediaKeySessionNotify2\ 
   [PreserveSig] was removed but that means they'll likely require v-table swaps or redirects to not crash.
   Tip: You can copy these interfaces to your project and use [RedirectToStaticImplementation] to simplify.
- (Bug fix) MFInitAMMediaTypeFromMFMediaType definition incorrect.
- (Bug fix) New GetMem generic helper used Len instead of LenB.


**Update (v8.12.534, 16 May 2025):**
- Added common control macros for Edit, Button, Tab, DateTime, MonthCal, Static, IPAddress, Animate controls. 
   In all cases, these include the macros from both commctrl.h and windowsx.h.
- Added helper function `GetMem(Of T)` generic to dereference and cast a LongPtr to any type, even intrinsic types.
- Added helper function `DCast(Of T, T2)` (direct cast) to copy `LenB(Of T)` bytes from any type, with no 
   conversion like CInt would do where 65535 would overflow instead of giving -1. Also allows converting to UDTs,
   e.g. If you have ptll As LongLong containing a POINT, Dim pt As POINT = DCast(Of POINT)(ptll)
- Some Tooltip types were only defined by their tag names instead of proper names. Tag names remain for compatibility.
- (Bug fix) Some GET_*_WPARAM helpers would overflow due to use of CLng().

**Update (v8.12.532, 13 May 2025):** 
- Added lcid/LANGID helpers and some additional internationalization APIs
- Added WINDEVLIB_NO_WS_ALIASES compile const to remove ws_ prefix from Winsock functions with short,
 generic names (bind, socket, recv, etc)
- Added keycredmgr.h, 100% all
- Added lzexpand.h, 100% all
- (Bug fix) MappingRecognizeText used MAPPING_ENUM_OPTIONS instead of MAPPING_OPTIONS

**Update (v8.12.530, 10 May 2025):** 
- Basic date/time format APIs from datetimeapi.h were inexplicably not done yet.
- Added Extended Linguistic Services (ELS) APIs from ELSCore.h and ElsSrvc.h, 100% coverage.
- Added D3DX11 General Purpose GPU computing algorithms (d3dcsx.h, 100%)
- Added remaining ETW interfaces/APIs from evntprov.h, relogger.h (100% inc. delegates, macros, and inlines)
- Added DirectManipulation interfaces/etc (directmanipulation.h, 100%)
   Note: This was done assuming "LIFTED_SDK" was not defined. There's some deleted vtable entries, additional
         interfaces, additional coclasses, and entirely different GUIDs for everything if that is defined; the
         meaning is entirely undocumented. Will look into it in the future.
- D2D1 PredeclaredId class from The trick's bas for e.g. D2D1::RectF. Disabled by default, to enable, set WDL_DXHELPERS
   Note: __F functions will be converted to overloads pending a tB bug fix concerning them.
- Added some missing content from lmaccess.h and lmwksta.h to bring coverage to 100%; added LMalert.h, LMaudit.h,
     LMErrlog.h, LMRemUtl.h, LMSvc.h, LMDFS.h 100%, 
- Some netapi32 structs changed from String to LongPtr for consistency with vast majority of others.

**Update (v8.11.528, 08 May 2025):** 
- Added WebAuthN APIs (Windows Hello and other new security tokens; webauthn.h 100%)
- IWICImageEncoder methods now use proper ID2D1Image type. (This is a breaking change against typelibs, but the next
    version of oleexp will use it too)
- PROPVARIANT now uses more convenient 2x/4x Long, renamed pVar/pVar2/etc to harmonize with oleexp (unnamed in SDK)
- (Bug fix) WICImageParameters improperly substituted Long for D2D1_PIXEL_FORMAT (now used).


**Update (v8.11.526, 05 May 2025):** 
- Added Direct3D 10. Was weird having 9, 11, and 12 but not 10.
   100% coverage of d3d10.h, d3d10misc.h, d3d10shader.h, d3d10effects.h, d3d10sdklayers.h, d3d10_1shader.h, d3d10_1.h 
- Added Windows Lockdown Policy APIs (wldp.h, 100% inc. all). Note: VALUENAME enum renamed WLDP_VALUENAME.
- Added Activity Coordinator API ActivityCoordinator.h, ActivityCoordinatorTypes.h - 100% (Win11+)
- (Bug fix) ID2D1Bitmap inherits from ID2D1Image. No consequences besides a warning in some circumstances, since
      ID2D1Image has no methods.
- (Bug fix) Some D3D_PRIMITIVE_TOPOLOGY values incorrect.
- (Bug fix) A number of uxtheme APIs were missing ByVal on LPWSTR arguments.


**Update (v8.10.524, 02 May 2025):** 
- Added XAudio2 interfaces and APIs - xaudio2.h, xaudio2fx.h, x3daudio.h, xapo.h, xapobase.h, hrtfapoapi.h 100%
   IMPORTANT: For Windows 8, define compiler constant WINDEVLIB_XAUDIO8.
   NOTE: Inlined functions included, but the math conversion from C to tB has not yet been verified accurate.
- Misc Native API additions, including NtCurrentTeb implemented by Emit().
- Completed adding known documented CLSID_xxx constants in usuable UUID form for all coclasses.
- Added numerous overloads for compatibility with oleexp.tlb API signatures using [PreserveSig(False)]
  (where the last argument becomes the return)
- CoInitialize/OleInitialize/vbCoInitialize now use Optional ByVal LongPtr for useless reserved argument.
- Added math helpers. Constants from corecrt_math_defines.h;  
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
   Sech, Sech      - Hyperbolic secant  
   Cosech, Cosechf - Hyperbolic cosecant  
   Cotanh, Cotanhf - Hyperbolic cotangent  
   Asinh, Asinhf   - Hyperbolic arcsine  
   Acosh, Acoshf   - Hyperbolic arccosine  
   Atanh, Atanhf   - Hyperbolic arccotangent  
   Asech, Asechf   - Hyperbolic arcsecant  
   Acosech, Acosechf - Hyperbolic arccosecant  
   Acotanh, Acotanh - Hyperbolic arccotangent  
   As with the native trig functions, these are in radians.  
   To disable, define #WINDEVLIB_NOMATH. Note: XAudio2 inlined helper functions unavailable when math disabled.
  - Note: Currently not verified for accuracy; I believe I tested most of these when I wrote them decades ago,
         but can't remember for sure and will need time to re-check them.
- (Bug fix) Certain oleaut32 Var*, and some hlink, functions improperly used String without DeclareWide
- (Bug fix) StrRetToStr[A] incorrect signature, inconsistent use of ByRef/ByVal

**Update (v8.9.520, 27 Apr 2025):** 
- Added Uniscribe API (usp10.h, 100%)/ UDTs harmonized with work by Michael Kaplan and Tanner Helland 
      However the APIs they used have signatures that just stray way too far from the documentation; many ByVal 
      LongPtr arguments are now ByRef. Reminder: vbNullPtr replaces ByVal 0 for skipping an optional UDT. 
- Added coverage of DSAdmin.h. Note: The interfaces for this rely on activeds.tlb. After you add a
  reference to that, add the compiler option WDL_ADS_DEFINED=1.
- Added numerous missing Visual Styles theme constants, vssym32.h 100%
- Added basic Winstation APIs from phnt winsta.h.
- Because they may contain pointers to data stored in a contiguous byte array, MEM_EXTENDED_PARAMETERS arguments have
 been changed to As Any. No change is needed to existing code.
- Misc Native API additions
- (Bug fix) HD_TEXTFILTERW name typo.


**Update (v8.9.518, 23 Apr 2025):** 
- **BREAKING CHANGE** SHCreateShellItemArray will now use the proper definition of ByRef ppidl As LongPtr. Workarounds using
   ByVal VarPtr() should remove that.
- **BREAKING CHANGE** Since tB supports overloads, DirectComposition overloaded methods have had their tags
   (usally _A) removed. Affected interfaces:
   IDCompositionVisual, IDCompositionVisual3, IDCompositionGaussianBlurEffect, IDCompositionBrightnessEffect, 
   IDCompositionColorMatrixEffect, IDCompositionShadowEffect, IDCompositionHueRotationEffect, IDCompositionSaturationEffect,
   IDCompositionLinearTransferEffect, IDCompositionTableTransferEffect, IDCompositionArithmeticCompositeEffect,
   IDCompositionAffineTransform2DEffect, IDCompositionTranslateTransform, IDCompositionScaleTransform, IDCompositionRotateTransform,
   IDCompositionSkewTransform, IDCompositionMatrixTransform, IDCompositionEffectGroup, IDCompositionTranslateTransform3D,
   IDCompositionScaleTransform3D, IDCompositionRotateTransform3D, IDCompositionMatrixTransform3D, IDCompositionRectangleClip,
   ID2D1SvgStrokeDashArray, IDWriteGdiInterop1, IDWriteFontFace4, IDWriteFactory4, IDWriteFontSet1
   Note: ID2D1SvgElement overloads currently left tagged because tB cannot disambiguate 2 of them. 
   Note: This is experimental. Please report any problems. May be reverted if any arise.
- Added missing IDXGIFactory6/7 interfaces from dxgi_6.h
- Added custom UUIDs for system default GDIP encoders: ImageCodecBMP, ImageCodecJPG, ImageCodecGIF, ImageCodecTIF, ImageCodecPNG, 
   and ImageCodecICO. It's still advisable to use the documented way of finding these.
- Added some missing interfaces, enums, and consts from oleidl.h.
- Some imagehlp (dbghelp) APIs with only ANSI versions now use String for input instead of LongPtr
- Misc API additions
- (API Standards) WTSSetUserConfig[A,W] did not follow String/LongPtr convention for buffer arg
- (Bug fix) DXGI_FORMAT missing and incorrect values
- (Bug fix) SELFREG_E_CLASS value incorrect
- (Bug fix) WTSSetUserConfig incorrect alias
- (Bug fix) ByRef/ByVal mixups:
         UiaNavigate, UiaFind, UiaNodeFromPoint, UiaNodeFromFocus
         ISyncMgrHandler::Synchronize
         IDXGIDevice2::ReclaimResources/::OfferResources, IDXGISwapChain::GetFullscreenState, IDXGIDevice::QueryResourceResidency, 
         IDXGIDevice4::OfferResources1/::ReclaimResources1, ID3DXInclude::Open 

**Update (v8.8.516, 15 Apr 2025):** 
- Added all missing MetaFile/ENHMF APIs and structs
- Added numerous other missing gdi32 APIs
- Added missing APIs from coml2api.h, now 100% covered
- Changed As BITMAPINFO args to As Any since this sometimes uses a variable C-style array.
- (Bug fix) EnumEnhMetaFile, DeleteEnhMetaFile returned Boolean (2 bytes) instead of BOOL (4 bytes)
- (Bug fix) ENHMETA_SIGNATURE conditional compilation value wrong 
- (Bug fix) CFSEPCHAR type and value incorrect

**Update (v8.8.513, 31 Mar 2025):**
- winspool.h now covered 100%; added async printer notification ifaces/apis from prnasnot.h (100% coverage)
- (Bug fix) PRINTER_NOTIFY_INFO_DATA, INPUT incorrect union substitution sizes; sorry don't know how I missed them in the 8.8.504 fix.
- (Bug fix) PRINTER_OPTION_FLAGS incorrect and missing values.

**Update (v8.8.512, 26 Mar 2025):**
- Updated WebView2 to 1.0.3124.44 Release SDK
- Added missing 32bit aliases for GetWindowLongPtr[A,W]/SetWindowLongPtr[A,W]/GetClassLongPtr[A,W]/SetClassLongPtr[A,W]
- UNREFERENCED_PARAMETER is now available as a generic; this lets you opt individual variables/arguments out of compiler messages
   about unused variables instead of opting out whole functions.
- Misc minor additions/fixes   
   
**Update (v8.8.511, 20 Mar 2025):** 
- (Bug fix) DirectX 2D arrays updated to match the layout you see with oleexp and other VB6 typelibs. The dimensions are inverted,
            e.g. m(y,x) instead of m(x,y) in VB/tB arrays, in order to get the same memory layout C/C++ expects from a caller of 
            these interfaces/APIs. While VB6's object browser shows it as x,y, when you actually try to use the oleexp.tlb matricies,
            being compiled with C tooling, you'll see the compiler treats it as y,x. 
            So where the TLB has `FLOAT m[3][2]` in the source, the VB6 Object Browser says `m(0 To 2, 0 To 1) As Single`, but then
            `m(2, 1) = 1` will raise a 'Subscript out of range' error, while `m(1, 2) = 1` will work. tB matches this behavior (but
            shows the definition consistently), so this change is to match VB6/oleexp/other typelibs and is easier than remapping
            to the different coordinates.
            This was previously applied to some but not all matricies.
- (Bug fix) ID3D12GraphicsCommandList::OMSetBlendFactor, ID3D11DeviceContext::OMSetBlendState, ID3D11DeviceContext1::ClearView,
            ID3D12GraphicsCommandList::::ClearUnorderedAccessViewUint, ID3D12GraphicsCommandList::::ClearUnorderedAccessViewFloat improperly 
            had a SAFEARRAY. 
            Note: Due to unsupported syntax, the array notation isn't used, but you would pass ArrayOfValues(0).
            
**Update (v8.8.509, 19 Mar 2025):** 
- LOWORD and HIWORD now use assembly functions made from the C macros on x64.
- (Bug fix) IDragSourceHelper IDataObject params missing ByVal, causing crashing.

**Update (v8.8.507, 17 Mar 2025):**
- While tB language features make using them as-is possible, for compatibility with VB6 code, QueryServiceConfig[A,W], EnumDependentServices[A,W], EnumServicesStatus[A,W,Ex,ExA,ExW], QueryServiceLockStatus[A,W] and GetUserObjectSecurity require a buffer for all the strings pointed to by the return type, so must use As Any instead of As the UDT mentioned.
   **NOTE:** This is a breaking change if you were already using the tB-language way; you'd have to add ByVal. No error will be generated, it will just crashing without being changed.
- (Bug fix) ChangeServiceConfig2[A,W], RegisterServiceCtrlHandlerEx[A,W], ReportEvent[A,w], and GetModuleHandle had As Any params marked Optional (unsupported by language) 

**Update (v8.8.506, 15 Mar 2025):**
- Added Performance Counter APIs from perflib.h and winperf.h (100% coverage inc delegates and UseGetLastError)
- Added Xinput APIs. Note: DLL name for Win8+ used. Separate defs for Win7/Vista are provided with the suffic -7, e.g. XInputGetState7
- Large expansion of Setup APIs; SetupAPI.h should now be 100% inc. Delegates.
- Completed updating Direct3D 12 to SDK 10.0.26100.0
- Misc API additions, including additional native APIs.
- (Bug fix) ID3D12GraphicsCommandList10 method definitions incorrect.
- (Bug fix) ChangeWindowMessageFilterEx 'action' was set to the wrong enum, and the right one was missing.
- (Bug fix) InitializeSid missing ByVal
- (Internal) ntdll and kernel32 APIs moved to wdAPINTKernel.twin to reduce size of wdAPI


**Update (v8.8.504, 10 Mar 2025):**
- Added DirectStorage - dstorage.h, dstorageerr.h - 100% coverage (Note: Some versions of Windows may not have DLL preinstalled)
- Added Windows Imaging Interface APIs (wimgapi.h, 100% coverage)
- Completed WinDNS.h coverage (now 100% including macros, delegates, and UseGetLastError)
- Added some missing DirectSound interfaces and constants from dsound.h.
- Added some missing Portable Devices interfaces and coclasses from portabledeviceclassextension.h and portabledevicetypes.h.
- Min/max/etc for Single and Double from float.h
- (Bug fix) DS3D_DEFERRED name typo 
- (Bug fix) Numerous errors when WINDEVLIB_LITE flag set; had been ignoring that since it could only be used by compiling a 
           custom version of the package, but that should change soon.
- (Bug fix) Dozens of union substitutions incorrect due to not always accounting for padding needed before or after the bytes
           making up the union data, or in some cases the size of the union data itself (particularly for x64).

**Update (v8.7.502, 06 Mar 2025):**
- Added 100% coverage of processtopologyapi.h and systemtopologyapi.h
- Added 100% coverage of audiostatemonitorapi.h
- Added improperly excluded vararg functions of oledlg.h, now 100% coverage
- Added some missing items to bring shobjidl.h/.idl, ShlObj_core.h, thumbcache.h/.idl and timezoneapi.h to 100%
- For consistency, GETTEXTEX now uses LongPtr instead of String.
- Renamed MENUPOPUPPOPUPFLAGS to SDK-defined MP_POPUPFLAGS
- Added IShellIconOverlayIdentifier::GetOverlayInfo missing flags
- Continued work to supply usable UUID types for documented CLSID_ constants for coclasses.
- Continued implementation of [UseGetLastError(False)]; applied to all NTSTATUS-returning APIs
- Numerous other misc additions and small fixes 
- (Bug fix) PUNCTUATION name typo; also now uses LongPtr instead of String.
- (Bug fix) SPC_LINK had extra trailing _
- (Bug fix) SpatialAudioObjectRenderStreamActivationParams2 missing packing alignment attrib
- (Bug fix) `boolean` values on IDiscMasterProgressEvents::QueryCancel, IDiscMaster::RecordDisc, and IDiscRecorder::Erase should be Byte
- (Bug fix) PSGetPropertyDescriptionByName definition incorrect
- (Bug fix) IShellLibrary::ResolveFolder name typo
- (Bug fix) PROP_CONTRACT_DELEGATE definition incorrect
- (Bug fix) ICredentialProviderEvents::CredentialsChanged argument type incompatible with x64

**Update (v8.7.500, 28 Feb 2025):**
- Added 100% coverage of msdelta.h
- Added CompressedFolder coclass that creates an instance of the Zip Folder extension; replaces
 CoCreateInstance of {E88DCCE0-B7B3-11d1-A9F0-00AA0060FA31}.
- Added STDIO_BUFFER and related flags per https://github.com/fafalone/WinDevLib/issues/37
- Updated IStorage to make reserved and some other arguments optional for oleexp/olelib compatibility
- Made last argument optional in a number of IEnum*::Next methods where already using [PreserveSig]
- Misc API additions
- NTDLL APIs now use `[UseGetLastError(False)]` since it's always n/a there; going forward I'll be adding
 this attribute as appropriate, but it will be a very long term project as documentation will need to be 
 checked; can't just apply it to anything not returning BOOL.
- (Bug fix) SysAllocString now uses DeclareWide

**Update (v8.7.498, 21 Feb 2025):**
- For Property Get/Lets in TOM (RichEdit) interfaces, the actual typelib uses the more natural Property Get/Let Prop
 vs the SDK which uses GetProp/SetProp; the former is more natural for BASIC so the names are being changed to that
 for usability and oleexp compatibility.
- Added numerous missing tom* constants, including many undocumented ones for Office richedit.
- Like previous tom* constants, I did my best to sort them into enums according to their usage, and all the TOM
 interfaces have been updated to make use of these.
- (Bug fix) ITextRange2 missing GetProperty and SetText2 methods
- (Bug fix) ITextFont2 missing SpaceExtension and UnderlinePositionMode prop get/lets.
- (Bug fix) ITextDocument2::GetClientRect missing Type argument.
- (Bug fix) ITextDocument2::GetEffectColor 2nd param is not retval
- (Bug fix) ITextServices::TxDraw argument pfnContinue incorrect for x64

**Update (v8.7.496, 20 Feb 2025):**
- Added missing functions from ole2.h; now 100% coverage
- Added ATL helpers AtlPixelToHiMetric and AtlHiMetricToPixel (also as PixelToHiMetric and HiMetricToPixel)

**Update (v8.7.494, 19 Feb 2025):**
- Added 100% coverage of lmuse.h/lmuseflg.h, lmrepl.h and lmat.h

**Update (v8.7.493, 17 Feb 2025):**
- Misc minor fixes/adjustments for upcoming project.
**Update (v8.7.492, 17 Feb 2025):**
- Misc minor fixes/adjustments for upcoming project.
- (BREAKING CHANGE) CHARRANGE members renamed to their actual SDK names.
- UIRibbonPropertyHelpers.h helper functions now manually validate PROPERTYKEY inputs.
- Continued work to supply usable UUID types for documented CLSID_ constants for coclasses. 

**Update (v8.7.490, 11 Feb 2025):**
- Added FolderShortcut coclass 
- Added mountmgr.h IOCTLs and structs; macros not covered.
- Added OleTranslateColorPtr to allow the last parameter as ByVal VarPtr in x64
- Additions to Direct3D 12 covering new stuff from SDK 10.0.22621 to 10.0.26000. Incomplete until next release.
- Misc additions and fixes for upcoming project.
- Continued work to supply usable UUID types for documented CLSID_ constants for coclasses. 

**Update (v8.7.487, 06 Feb 2025):**
- Added min/max helper functions as they're in minwindef.h
- Some missing constants for upcoming projects.
- Added Ribbon helper functions from UIRibbonPropertyHelpers.h. Note that while functions are implemented,
 they don't have the PKEY type checking done by all the generic template stuff because of no language support,
 so it's up to the user to ensure the PKEY uses the correct type for the call.
- (Bug fix) UI_HSB macro incorrect
- (Bug fix) SI_NO_TREE_APPLY name typo


**Update (v8.7.486, 02 Feb 2025):**
- Added realtimeapiset.h - 100% coverage
- (Bug fix) FWPM_FILTER0 definition incorrect

**Update (v8.7.485, 16 Jan 2025):**
- All delegate-using UDTs, APIs, and macros disabled again pending fix of tB issues:
   https://github.com/twinbasic/twinbasic/issues/1999 Can't declare Delegates outside of module they're declared in for packages 
   https://github.com/twinbasic/twinbasic/issues/1890 Project compiler constants not applied to packages 
   https://discord.com/channels/927638153546829845/1293249305355747409 Delegates in interfaces in packages thoroughly broken
- Additional bug fixes and improvements to RichEdit interfaces


**Update (v8.7.483, 11 Jan 2025):**
- Began restoring delegates in API functions. By default these will generate a warning if you use LongPtr
 (or Long/LongLong). You can ignore these warnings through project settings or `[IgnoreWarnings(TB0026)]`.
 You may also opt out of the use of delegates entirely by specifying the new compiler option
 WINDEVLIB_NO_DELEGATES = 1  (when fixed). Incomplete until next release.
- Additions to Direct3D 12 covering new stuff from SDK 10.0.22621 to 10.0.26000. Incomplete until next release.
- Added 100% coverage of msime.h, msimeapi.h
- There's disagreement between sources for the names and arguments for several ITextHost2
 members. They've been changed to match the Win10 SDK (10.0.22621) and Win11 SDK (10.0.26000).
 This also applies to WinDevLibImpl.
- (Bug fix) D3D12_VERSIONED_ROOT_SIGNATURE_DESC union member sizes incorrect; since all members
           had equivalent tB types they're now used in place of byte arrays.
- (Bug fix) ITransferAdviseSink ByRef/ByVal and Long/LongPtr bugs
- (Bug fix) IShellItemResources Long/LongPtr bug
- (Bug fix) ITextHost::TxSetScrollPos, TxGetCharFormat, TxGetParaFormat definitions incorrect.
- (Bug fix) RichEdit's SELCHANGE definition incorrect.
- (Bug fix) Because they're mixed up in the SDK defs, some CHARFORMAT[2] dwMask values were in
           the dwEffects enum, and vice versa.

**Update (v8.7.480, 18 Dec 2024):**
- Substantial additional winsock stuff; about 95% of winsock2.h/ws2def.h now covered; 33% of ws2tcpip.h
   **REMINDER:** Due to their short genericnames, all Winsock APIs (ws2_32,dll) starting with a lower
   case letter are prefixed by ws_, e.g. ws_bind for bind.
- Misc additions
- (Bug fix) TOKEN_ALL_ACCESS, PROCESS_ALL_ACCESS values incorrect
- (Bug fix) Many JOBOBJECTINFOCLASS values incorrect
- (Bug fix) SHShowManageLibraryUI takes Unicode but used String without DeclareWide.
- (Bug fix) Some constants for min/max values of types declared improperly or missing.
- (Bug fix) WSAAsyncSelect definition incorrect for x64.
 

**Update (v8.6.476, 12 Dec 2024):**
- Some additional winsock stuff
- Some additional bluetooth stuff (including ws2bth.h, 100%)
- Added all inlined functions from VersionHelpers.h (100% coverage)
    IsWindowsVersionOrGreater has a optional custom argument, NoVersionLie, which returns
    the current Windows version regardless of manifest.
- Some misc defs to bring coverage of minwinbase.h to 100%
- (Bug fix) WideCharToMultiByte definition incorrect.

**Update (v8.6.474, 08 Dec 2024):**
- Added Windows Remote Management APIs (wsman.h, 100% coverage)
- Added Windows Connection Manager APIs (wcmapi.h, 100% coverage)
- Added coverage of Netbios function (nb30.h, 100% coverage)
- Added additional Windows Resource Protection APIs, including undocumented ones to list all protected files on Vista+.
- VS_VERSIONINFO_FIXED_PORTION used 1-based arrays inconsistent with rest of project. Padding1 should not be an array.
 
**Update (v8.6.472, 26 Nov 2024):**
- Added Group Policy APIs/interfaces from GPEdit.h (100% coverage)
- Added InputPanelConfiguration.h 100% coverage
- Added missing WIC interfaces, enums, and GUIDs.
- Added missing event tracing related APIs and defs from wmistr.h and evntcons.h (now both 100% coverage)
- (Bug fix) DeriveCapabilitySidsFromName typo in name; in kernelbase, not kernel32 or advapi32
- (Bug fix) LsaConnectUntrusted, LsaInsertProtectedProcessAddress, LsaRemoveProtectedProcessAddress are in secur32, not advapi32.
- (Bug fix) GetServiceRegistryStateKey, GetServiceDirectory, GetSharedServiceRegistryStateKey, GetSharedServiceDirectory are in sechost, not advapi32

**Update (v8.6.470, 18 Nov 2024):**
- Large expansion of cfgmgr32.h APIs, now 100% coverage
- Added 100% coverage of WinEFS.h
- SHOpenFolderAndSelectItems will now use ByRef apidl As LongPtr in line with the official definition;
   if you previously used VarPtr you must either remove it or change to ByVal VarPtr.
- Added 100% coverage of winstring.h
- (Bug fix) MFP_GET_* functions improperly modified reference counts, leading to use-after-free crashes
- (Bug fix) MSDN lists dialog macros as Sub (void); but the actual SDK macros would retain the return so they 
           should be functions returning the result of the API they wrap.

**Update (v8.6.468, 11 Nov 2024):**
- Added QoS APIs from qos2.h (100% coverage)
- Added QoS Traffic APIs from traffic.h (100% coverage, also for qosobjs.h, qos.h, and qossp.h)
- ServiceType custom enum renamed SystemServiceType to avoid conflict with official-named SERVICETYPE in QoS APIs
- Added some additional Setup APIs


**Update (v8.6.466, 10 Nov 2024):**
- Added Bluetooth LE APIs (bluetoothleapis.h, 100% coverage; bthledef.h 90% -- still need to do macros)
- (Bug fix) FDI and FCI APIs and Delegates are _cdecl.

**Update (v8.6.464, 10 Nov 2024):**
- Added Bluetooth APIs (bluetoothapis.h, 100% coverage; bthsdpdef.h 100%, bthdef.h 90% -- still need to do macros)
- Added File History interfaces and APIs (fhcfg.h, fhsvcctl.h, fhstatus.h, fherrors.h 100%)
- Added some undocumented APIs for immersive colors, dark mode, and SDR/HDR mode and brightness
- Started medium term effort to supply usable UUID types for documented CLSID_ constants for coclasses. Covered
 wdShellCore and wdExplorer so far, the largest set, and also wdAccessible and wdBITS. Previously these weren't 
 provided because the objects could be created with the New keyword, but it's worthwhile to provide these for 
 manual use with CoCreateInstance so other create options can be specified.


**Update (v8.5.462, 09 Nov 2024):**
- All uses of delegates temporarily replaced with LongPtr pending backwards compatibility fix.

**Update (v8.5.461, 09 Nov 2024):**
- Finished coverage of Windows Filtering Platform fwpmu.h (ipsectypes.h and iketypes.h now also 100%); also added IPSec errors.
- Added Cabinet APIs (fdi_fcitypes.h, fdi.h, fci.h 100% coverage)
- Additional callbacks declared as delegates
- Additional work DNS API coverage
- (Bug fix) StrFromTimeIntervalW missing ByVal, aliased version (StrFromTimeInterval) missing

**Update (v8.5.458, 26 Oct 2024):**
- Added missing functions from handleapi.h (now 100% coverage)
- Added private namespace api functions (namespaceapi.h, 100% coverage)
- Misc winbase.h apis not added yet
- (API Standards) [Global]AddAtom, FindAtom, GlobalFindAtom, [Global]GetAtomName used LongPtr instead of String
- (Bug fix) CreatePipe ByVal/ByRef mixup. **IF YOU USED VARPTR AS A WORKAROUND MAKE SURE TO CHANGE IT!**
- (WinDevLibImpl) Added IPerPropertyBrowsing, IOleControl


**Update (v8.5.456, 20 Oct 2024):**
- Changed C-style buffered name args in file info UDTs to use MAX_PATH - 1 instead of MAX_PATH to eliminate excess padding to simplify operations on buffers full of them.
- Fixed MagSetWindowSource misleading argument names.
- Added undocumented antialiasing APIs for magnification.dll
- (Bug fix) FILE_RENAME_INFO definition incorrect


**Update (v8.5.454, 15 Oct 2024):**
**twinBASIC Beta 617 or newer is now required!**
- I've begun replacing specifically defined callbacks with Delegate function pointers. These will allow you to,
 like C/C++, see the prototype for the function you implement for it.
 This will not break existing code, however it may generate a warning about implicit conversion to a Delegate
 if you use a Long(Ptr) variable. You can change the type to the Delegate, or disable the warning.
 This will be an ongoing process and only a small percentage are completed in this initial update.
- Turns out several of us forgot variadic functions are actually supported (in user mode at least)... so now
 AuthzReportSecurityEvent, ShellMessageBox[A,W], and DbgPrint use the proper ByVal ParamArray vargs As Any()
 syntax to support it. These are all ByVal so pass ByRefs as ByVal VarPtr() etc.
- Added DXVA2 monitor APIs (physicalmonitorenumerationapi.h, highlevelmonitorconfigurationapi.h, and lowlevelmonitorconfigurationapi.h; 100% coverage)
- Added missing inlined APIs from evntcons.h
- Added missing winuser.h functions wsprintf/wsvprintf and related.
- (Bug fix) DXVA2CreateDirect3DDeviceManager9 typo in name.
- (Bug fix) GdipEnumerateMetafile* API definition issues
- (Bug fix) GDIP APIs with invalid Optional ByRef As Any arguments
- (Bug fix) RtlCrc64 definition incorrect.

**Update (v8.5.451, 04 Oct 2024):**
- CryptProtectMemory and CryptUnProtectMemory in crypt32 are just forwarders; these now point directly
 at their targets in dpapi.
- (Bug fix) WindowsCreateString[Reference] definitions incorrect.
 
**Update (v8.5.450, 03 Oct 2024):**
***NOTE:*** These bug fixes were identified through scanning for the actual entry points in DLLs.
            About 75% of these bugs are errors in MSDN documentation or the SDK itself.
- Removed some -A variants of functions that do not exist (many erroneously documented by MSDN or the SDK)
- (Bug fix) MapViewOfFile2, LookupAccountSidLocal[A,W] is an inline macro, not dll export.
- (Bug fix) DisconnectWindowsDialog name typo, also exported by ordinal only
- (Bug fix) PssCaptureSnapshot, CreateCursor, CreateDIBPatternBrushPt, PropVariantToUInt16Vector,
           SetupDiSetDeviceRegistryPropertyW, CM_Query_And_Remove_SubTree[A,W], AddPrinterDriverExA,
           ShowHideMenuCtl, GetThemeFilename, BCryptProcessMultiOperations, MFDeserializeAttributesFromStream,
           GdipPathIterNextSubpathPath, GdipSetImageAttributesNoOp, GetComputerObjectName[A,W] name typos
- (Bug fix) TabbedTextOut[A,W] is in user32, not gdi32
- (Bug fix) FreePrintPropertyValue is in spoolss.dll, not winspool.drv
- (Bug fix) GetListBoxInfo is in user32, not comctl32
- (Bug fix) ImageList_CoCreateInstance dll name typo
- (Bug fix) CryptProtectDataNoUI, CryptUnprotectDataNoUI are in dpapi, not crypt32
- (Bug fix) MFCreateAVIMediaSink, MFCreateWAVEMediaSink are in mfsrcsnk.dll, not mf.dll
- (Bug fix) CryptRetrieveObjectByUrl[A,W], CryptInstallCancelRetrieval, CryptUninstallCancelRetrieval,
           CryptCancelAsyncRetrieval, CryptGetObjectUrl, CryptGetTimeValidObject, CryptFlushTimeValidObject are in cryptnet, not crypt32
- (Bug fix) CredPackAuthenticationBuffer[A,W], CredUnPackAuthenticationBuffer[A,W] are in credui, not advapi32
- (Bug fix) [Un]SubscribeServiceChangeNotifications, LsaLookupOpenLocalPolicy, LsaLookupClose, LsaLookupTranslateSids,
           LsaLookupTranslateNames, LsaLookupGetDomainInfo, OpenTraceFrom*, ProcessTraceBufferIncrementReference, 
           ProcessTraceBufferDecrementReference, ProcessTraceAddBufferToBufferStream, CredProtectEx, CredUnprotectEx,
           are in sechost, not advapi32
- (Bug fix) CheckTokenCapability, DeriveCapabilitySidsFromNamed, GetAppContainerAce are kernel32, not advapi32
- (Bug fix) QueryContextAttributesEx[A,W], QueryCredentialsAttributes[A,W] are in sspicli, not secur32
- (Bug fix) LsaRegisterLogonProcess, LsaDeregisterLogonProcess, LsaLogonUser, LsaLookupAuthenticationPackage,
           LsaCallAuthenticationPackage, LsaFreeReturnBuffer, LsaEnumerateLogonSessions, LsaGetLogonSessionData,
           LsaRegisterPolicyChangeNotification, LsaUnregisterPolicyChangeNotification, LsaConnectUntrusted, are in secur32, not advapi32
- (Bug fix) CreateRestrictedToken is in advapi32, not kernel32
- (Bug fix) RegisterWindowMessage, SHCreateDirectoryEx, GetCPInfoEx, GetStartupInfo, FindText, ReplaceText, GetIconInfoEx,
           DrawText, EnumICMProfiles, HttpSendRequest, ChangeAccountPassword missing aliases
- (Bug fix) TerminateProcessOnMemoryExhaustion, GetIntegratedDisplaySize, GetOsManufacturingMode, LoadStringByReference,
           VirtualAlloc2, SetProcessValidCallTargets[ForMappedView], QueryVirtualMemoryInformation, LoadEnclaveImage[A,W],
           CallEnclave, TerminateEnclave, DeleteEnclave, EncodeRemotePointer, DecodeRemotePointer, MapViewOfFileNuma2,
           MapViewOfFile3, UnmapViewOfFile2, SetSystemTimeAdjustmentPrecise, GetSystemTimeAdjustmentPrecise, ImpersonateNamedPipeClient,
           OpenCommPort, GetCommPorts are in kernelbase, not kernel32.
- (Bug fix) GetPerformanceInfo, GetProcessMemoryInfo, InitializeProcessForWsWatch, GetWsChanges[Ex], QueryWorkingSet[Ex],
           GetModuleFileNameEx[A,W], GetProcessImageFileName[A,W], EnumProcesses, EnumProcessModules[Ex], EnumPageFiles[A,W],
           EnumDeviceDrivers, GetDeviceDriverBaseName[A,W], GetMappedFileName[A,W], GetModuleBaseName[A,W], GetModuleInformation,
           are in psapi, not kernel32
- (Bug fix) SHRunControlPanel, SHOpenPropSheetA, SHStartNetConnectionDialogA, RunFileDlg, SHCreateFilter, CheckDiskSpace,
           CopyStreamUI, CreateInfoTipFromItem[2], GetAppPathFromLink, IsElevationRequired, IsSearchEnabled, PathGetPathDisplayName,
           SHGetUserPicturePath[Ex], SHSetUserPicturePath, PathUnExpandEnvStringsForUser[A,W], AssocGetUrlAction,
           SHCreateStreamOnDllResource[W], SHCreateStreamOnModuleResource[W], SHAreIconsEqual, SHGlobalCounterGetValue,
           SHGlobalCounterIncrement, SHGlobalCounterDecrement, ImageList_SetColorTable exported by ordinal only

**Update (v8.4.446, 26 Sep 2024):**
- WebView2 definitions updated to match current stable release 1.0.2792.45
- (Experimental) InterlockedIncrement, InterlockedDecrement and InterlockedExchange are now inline assembly via Emit() 
                instead of in a static library.
                twinBASIC Beta 606 or newer is required for this; using the new TWINBASIC_BUILD compiler constant,
                this feature is only enabled if supported and older versions use the static library version.
- MIXERLINECONTROLS[A,W].dwControlType name changed to dwControlTypeOrID to properly indicate it's a union that can take either.
- Cleared new compiler warnings to maintain strict mode compliance.
- (Bug fix) Several String constants still had escaped slashes (\\), which in VBx and tB incorrectly produced both.
- (Bug fix) PropSheet_ShowWizButtons macro incorrect.
- (Bug fix) MIXERCONTROL[A,W] missing terminating reserved Long, so LenB would be incorrect.
- (Bug fix) ICoreWebView2Profile7 missing method (also breaking ICoreWebView2Profile8)
- TreeView_GetItemRect did not appear to be correct; it may or may not fixed now... it's one of those ridiculous 
   pointer messes like *(*(HTREEITEM))prc where the lParam is used for both item handle and RECT.
   I won't call the bug fixed until some thorough testing.
 
 
**Update (v8.3.444, 11 Sep 2024):**
- Added some missing netapi32 APIs from lmaccess.h
- LPWSTRToStr now sets the pointer to zero when fFree = True to prevent use-after-free crashes.
- Added missing ENDPOINT_HARDWARE_SUPPORT_* values for IAudioEndpointVolume::QueryHardwareSupport
- Buffered AUDIO_VOLUME_NOTIFICATION_DATA for 128 channels instead of 2
- Added some missing oaidl.idl types.
- There was no reason ITypeFactory should extend IUnknownUnrestricted instead of IUnknown
- (API Standards) FindFirstVolume[A], FindNextVolume[A] used LongPtr instead of String.
- (Bug fix) FindNextVolume[A,W] incorrect return type (only impacted x64).
- (Bug fix) IOwnerDataCallback.SetItemPosition takes a ByVal POINT, not ByRef (temp substitution of LongLong used pending proper support for ByVal UDTs)
- (Bug fix) LookupAccountName[A,W] ByVal/ByRef mixup.
- (Bug fix) LookupAccountSidLocal, ConvertStringSidToSid, FindFirstStreamTransacted, GetModuleHandleEx, GlobalGetAtomName, GetDiskFreeSpaceEx, GetSystemDirectory, 
           GetStringTypeEx, GetTempPath2, EnumPropsEx, RegOpenKeyTransacted, RegConnectRegistryEx, SetupDiGetDeviceInterfacePropertyKeys, SetDefaultPrinter,
           AddPrinterDriverEx, DeletePrinterDriverEx, GetPrinterDriver2, DlgDirSelectEx, InternetGetPerSiteCookieDecision incorrect aliases.
           I created a routine to scan for this class of error, so hopefully this kind of mistake should be eliminated now.
- (Bug fix) FindFirstFileExTransacted should be FindFirstFileTransacted.
- (Bug fix) ExpandEnvironmentStringForUser should be ExpandEnvironmentStringsForUser.
- (Bug fix) RegRenameKey does not have A/W variants, only Unicode; these were removed, but this function is now overloaded to allow either String or LongPtr.
IMPORTANT: THIS MAY REQUIRE CODE CHANGES. If you use any of the following and used the workaround of VarPtr(), the VarPtr must now be removed:
- (Bug fix) ITypeComp::Bind last param should be ByRef BINDPTR.

**Update (v8.3.442, 2 Sep 2024):**
- Added missing explicit A/W versions of [Get,Set]WindowLongPtr[A,W] and [Get,Set]ClassLongPtr[A,W].
  Put those and also moved the aliased versions to the Win64 block as they're not exported from the 32bit user32.dll
- Added interface IFileOperation2 (Win10RS4+).
- (API Standards) GetCommandStringFlags (GCS_* values) used ANSI as the unmarked (not -A or -W) version.
- (Bug fix) IPropertyBag2::Read/Write last args should be ByRef.
- (Bug fix) GetCharacterPlacement alias typo
- (Bug fix) COPYFILE2_MESSAGE union placeholder size incorrect for x64. Also renamed 'union' to 'Info', the name of the union.

**Update (v8.3.440, 27 Aug 2024):**
- Misc shell32 and kernel32 API additions.
- SHELLFLAGSTATE was only for use to hold settings; not for use with API.
  This version has been renamed SHELLFLAGSTATEFlags and SHELLFLAGSTATE is now just a single Long
  representing the bitfield suitable for use with SHGetSettings.
- (Bug fix) ID3D11DeviceContext::ClearRenderTargetView/ClearUnorderedAccessViewUint/ClearUnorderedAccessViewFloat, ID3D12GraphicsCommandList::ClearRenderTargetView definitions incorrect.
- (Bug fix) ReadDirectoryChangesA does not exist
- (Bug fix) SHGetSettings definition incorrect.
- (Bug fix) SHChangeNotifyEntry missing packing alignment, leading to wrong size

**Update (v8.3.439, 21 Aug 2024):**
- (Bug fix) While checking BOOL was used where appropriate in MediaFoundation, numerous ByVal args that should be ByRef were uncovered...
           IMPORTANT: THIS MAY REQUIRE CODE CHANGES. If you use any of the following and used the workaround of VarPtr(), the VarPtr must now be removed:
           IMF2DBuffer::IsContiguousFormat, IMFContentEnabler::IsAutomaticSupported, IMFByteStreamCacheControl2::IsBackgroundTransferActive, IMFByteStreamTimeSeek::IsTimeSeekSupported, 
           IMFNetCredential::LoggedOnUser, IMFSSLCertificateManager::GetCertificatePolicy, IMFTrustedOutput::IsFinal, IMFVideoDisplayControl::GetFullscreen, IMFPMediaPlayer::GetMute, 
           IMFRateControl::GetRate, IMFPMediaItem::Has(Audio,Video),GetStreamSelection, IMFMediaEngineEx::GetRealTimeMode,IsProtected, IMFHDCPStatus::Query, IMFMediaEngineOPMInfo::GetOPMInfo, 
           IMFMediaEngineClassFactoryEx::IsTypeSupported, IMFMediaEngineSupportsSourceTransfer::ShouldTransferSource, IMFMediaKeySession2::Load, IMFNetCrossOriginSupport::IsSameOrigin,GetSourceOrigin,
           IMFHttpDownloadRequest::HasNullSourceOrigin,QueryHeader,GetUrl,GetAtEndOfPayload, IMFSensorProfile::IsMediaTypeSupported, IMFSensorProcessActivity::GetStreamingState, 
           IMediaBuffer::GetBufferAndLength, IMFContentEnabler::GetEnableURL,GetEnableData, IMFMetadata::GetLanguage, IMFByteStreamCacheControl2::GetByteRanges, IMFOutputTrustAuthority::SetPolicy, 
           IMFSecureChannel::GetCertificate, IMFSampleProtection::GetProtectionCertificate, IMFSAMIStyle::GetSelectedStyle, IMFSystemId::Setup, IMFMediaEngineAudioEndpointId::GetAudioEndpointId, 
           IMFMediaEngineClassFactory3::CreateMediaKeySystemAccess, IMFExtendedCameraControl::LockPayload, MFEnumDeviceSources, MFSerializePresentationDescriptor, IMFSimpleAudioVolume::GetMute, 
           MFIsContentProtectionDeviceSupported, IAMAsyncReaderTimestampScaling::GetTimestampMode, IAMAudioInputMixer::get_Enable,Mono,Loudness, IUri::IsEqual,HasProperty, 
           IAppVisibility::IsLauncherVisible, IDataObjectAsyncCapability::GetAsyncMode,InOperation, IApplicationAssociationRegistration::QueryAppIsDefault[All], IDCompositionDevice::CheckDeviceState, 
           IOpLockStatus::IsOplockValid,IsOplockBroken, ISearchCrawlScopeManager::IncludedInCrawlScopeEx, ISearchViewChangedSink::OnChange, IInternetSecurityManagerEx2::QueryCustomPolicyEx2,
           WinHttpOpenRequest, ID3D11DeviceContext[1]::(numerous), ID3D11On12Device::ReleaseWrappedResources,AcquireWrappedResources, ID3D12VersionedRootSignatureDeserializer::GetRootSignatureDescAtVersion,
           ID3D12GraphicsCommandList::SetDescriptorHeaps, ID3D12CommandQueue::ExecuteCommandLists, ID3D12Device::MakeResident, ID3D12Device::Evict, ID3D12Device1::SetEventOnMultipleFenceCompletion,SetResidencyPriority
           UiaNodeFromHandle, UiaNodeFromProvider, UiaGetRootNode, UiaHUiaNodeFromVariant, UiaHPatternObjectFromVariant, UiaHTextRangeFromVariant, UiaGetPatternProvider, UiaAddEvent,           
           
- (Bug fix) IMFSampleProtection::InitOutputProtection ppbSeed should be ByRef LongPtr.
- (Bug fix) IMFSourceReader::SetCurrentMediaType dwReserved should be ByVal LongPtr.
- (Bug fix) ID3D11DeviceContext::ClearRenderTargetView/ClearUnorderedAccessViewUint/ClearUnorderedAccessViewFloat use [in] type var[4]; which shouldn't be a safearray.
            Used best guess for workaround; see https://github.com/twinbasic/twinbasic/issues/1892.
- (Bug fix) ID3D12VersionedRootSignatureDeserializer::GetUnconvertedRootSignatureDesc and ID3D12RootSignatureDeserializer::GetRootSignatureDesc should return LongPtr.



**Update (v8.3.437, 20 Aug 2024):**
- Added Native Registry APIs (ntregapi.h, 90%)
- (Bug fix) WOW64_LDT_ENTRY duplicate type
- (API Standards) SHUpdateImage[A] used LongPtr instead of String; added overloads for standards due to common use of pidls instead.


**Update (v8.3.430, 01 Jul 2024):**
- Added HID APIs (hidclass.h, hidusage.h, hidpi.h, hidsdi.h 100%; HidD_ and HidP_ APIs in hid.dll)
- Added WinML interfaces (WinML.h, 100%)
- Added some additional APIs from sysinfoapi.h to bring coverage to 100%
- Added Common Dialog extended error codes from cderr.h (100% coverage)
- New helper function VarTypeEx returns the VarType without filtering flags like VT_BYREF.
- WinDevLib is now strict mode compliant
- (Bug fix) V_ISBYREF, V_ISARRAY, and V_ISVECTOR helper functions relied on VarType which filtered those flags.
- (Bug fix) DispatchMessage[A,W], SendNotifyMessage[A,W] return types incorrect for x64.
- (Bug fix) IMFVideoDisplayControl.GetCurrentImage second argument ByVal/ByRef mixup.
- (Bug fix) ListView_SetItemText macro incorrect.
- (Bug fix) SHSaveLibraryInFolderPath type mismatch.
- Note: ShellScalingApi.h was verified to be 100% covered.


**Update (v8.3.428, 13 Jun 2024):**
- Some additional system info structs to support upcoming project
- PRIVILEGE_SET and TOKEN_PRIVILEGES were intended to be buffered to the max number of privileges, but that was set too low; it's now 45.
- SE_DELEGATE_SESSION_USER_IMPERSONATE_NAME was missing.
- (Bug fix) MAXSIZE_T only defined for 64bit


**Update (v8.3.426, 10 Jun 2024):**
- Completed imagehlp.h/dbghelp.h API coverage, now 100%
   Note: I've tried to implement the unusual alias struct in the header files as faithfully
         as possible, and a great many of these APIs do have aliases, so always consult the
         SDK source and wdAPIDbgHlp.twin in addition to MSDN-- MSDN covers only actual entry points.
- Added a large number of overloads for compatibility with oleexp.tlb APIs that use [PreserveSig(False)]
  to rewrite a last [out] parameter as the return value. This is for compatibility only and will not
  be expanded beyond oleexp APIs using it.
  **IMPORTANT:** Due to this change, WinDevLib now requires twinBASIC Beta 553 or newer.
- Updated DirectML for recent additions (feature set >= 0x6000)
- Added ITipAutoCompleteProvider, ITipAutoCompleteClient, and coclass TipAutoCompleteClient
- Added IObjectWithPackageFullName
- Added coverage of interlockedapi.h (100%)
- Some additional system info structs
- (Bug fix) MkParseDisplayName should not use ANSI conversion.    
- (Bug fix) MFCreateADTMediaSink should be MFCreateADTSMediaSink
- (Bug fix) IMFMediaType.GetMajorType, IQueueCommand methods used stdole.GUID instead of UUID, leading to automation type incompatible errors.
- (Bug fix) IMFMediaEngineEx.GetVideoSwapchainHandle Long instead of LongPtr.
- (Bug fix) SLIST_HEADER definition incorrect.
         
**Update (v8.2.424, 06 Jun 2024):**
- Added INATExternalIPAddressCallback for use with NATUPnP Type Library v1.0 (NATUPNPLib, included with Windows)
- Removed LOWORD(LongLong) and HIWORD(LongLong) overloads due to too many circumstances with ambiguity errors.
- (Bug fix) GetAdaptersAddresses returns variable length data, not a single UDT.

**Update (v8.2.418, 04 Jun 2024):**
- Added UPnP interfaces (upnp.h, upnphost.h, 100%)
- Added Real-time Work Queue (RTWorkQ.h) APIs and interfaces
- (Bug fix) WSAStartup used Integer instead of Long for first arg
- (Bug fix) RtlIpv4StringToAddressEx[A,W] arg 'Strict' should be ByVal
- (Bug fix) IP_ADDRESS_STRING/IP_MASK_STRING and several downstream types definitions incorrect (+/* typo)
- (Bug fix) GetAdaptersInfo returns variable length data, not a single UDT.


**Update (v8.2.413, 02 Jun 2024):**
- Missing common winmm time APIs timeSetEvent/timeKillEvent and related consts
**Update (v8.2.412, 02 Jun 2024):**
- Added Direct3D 9 interfaces (base interfaces courtesy of The trick's Dx9vb type library); d3d9.h, d3d9types.h, d3d9caps.h, d3dx9shader.h
- Added DXVA2, DXVA-HD, and EVR9 interfaces (evr9.h, dxva2api.h, dxvahd.h)
- Added Native WiFi APIs (wlanapi.h, 100%, see wdAPIWLAN.twin for dependent header coverage details)
- Coverage of oleexp's oledlg.inc was entirely missing; added and expanded to include 98% of oledlg.h (currently unsupported vararg APIs pending)
- (Bug fix) Numerous incorrect constants due to << overflowing to zero after exceeding Integer. 
- (Bug fix) IBackgroundCopyJob2.GetReplyFileName, IBackgroundCopyJobHttpOptions.GetCertificateName used String for LPWSTR*

**WinDevLibImpl v1.3.20:** Add Implements-compatible IOleUILinkContainer



**Update (v8.1.409, 25 May 2024):**
- (Bug fix) GDI+ enum values incorrect in PixelOffsetMode, EncoderParameterValueType, SmoothingMode, InterpolationMode, MetafileFrameUnit, and CompositingQuality.

**Update (v8.1.408, 25 May 2024):**
- Began coverage of the Windows Filtering Platform. Initially, enough is declared to set up basic filters, like blocking all traffic from a given process.
- IShellItem2.GetCLSID now uses standardized UUID type instead of UUID.
- Add missing GDI+ startup output and inputex structs and enums
- (Bug fix) GdiplusStartupInput definition incorrect (did not cause runtime errors because size was > minimum, but optional args wouldn't work on x64)
- (Bug fix) IAudioEndpointOffloadStreamMute method arg types incorrect (but likely was harmless)
- (Bug fix) Switch imagehlp to dbghelp in identical parts of editor; DLL exports are not identical. Note: Dbghelp APIs are a work in progress; 40% done.
- (Bug fix) MFMEDIASOURCE_CHARACTERISTICS, MF_SOURCE_READER_FLAG, and MF_SOURCE_READER_CONTROL_FLAG enums all values incorrect.

**Update (v8.0.406, 17 May 2024):**
- (Bug fix) Numerous String/LongPtr bugs and standards issues; see Issue #30.

**Update (v8.0.405, 17 May 2024):**
- (Bug fix) IShellImageDataFactory method names incorrect
- (Bug fix) IShellImageData missing method, breaking 2nd half of interface. Some method names incorrect.

**Update (v8.0.404, 17 May 2024):**
- Added missing constants from shimgdata.h (now 100% covered)
- (Bug fix) URLDownloadToCacheFileW and URLDownloadToFileW still using String arguments.

**Update (v8.0.403, 17 May 2024):**
- (API Standards) URLOpenStream, URLPullStream, URLDownloadToCacheFile, and URLDownloadToFile did not conform to standards, additionally W versions used String without DeclareWide. (Issue #29)

**Update (v8.0.402, 16 May 2024):**
- Added Magnification API (magnification.h, 100% coverage)
- Added Cloud Filter APIs (cfapi.h, 100% coverage). Note: These APIs use overloaded String/LongPtr declares, please report any problems.
- Added Antimalware Scan Interfaces and APIs (amsi.h, 100% coverage). Note: These APIs use overloaded String/LongPtr declares, please report any problems.
- Added tokenbinding.h/dll APIs (100% coverage)
- Added Windows Connect Now interfaces/coclass (WcnApi.h, WcnTypes.h, WcnDevice.h, WcnFunctionDiscoveryKeys.h 100%)
- Added all netapi32 APIs from lmserver.h (100% coverage)
- Added Composite Image APIs (cimfs.h, 100% coverage)
- Added AVI file interfaces and APIs from vfw.h
- Added additional overloads for COM object APIs (e.g. CoMarshalInterThreadInterfaceInStream and CoGetInterfaceAndReleaseStream), to allow using LongPtr in addition to interfaces.
- Added missing WIC proxy functions WICCreateColorContext_Proxy, WICCreateImagingFactory_Proxy, and WICSetEncoderFormat_Proxy. (Issue #25)
- DragQueryFile[A,W] now uses Optional for the last 2 arguments for compatibility with common usage.
- DLLVERSIONINFO member names now match SDK
- IOleInPlaceUIWindow.SetActiveObject now uses LongPtr in place of String for compatibility with OLEGuids
- IOleInPlaceActiveObject now uses PreserveSig to return the HRESULT on all methods for compatibility with OLEGuids.
    The original, Implements-compatible version, is now in WinDevLibImpl.
- (API Standards) CreateFontIndirect now uses LOGFONT instead of LOGFONTW (identical besides name)
- (API Standards) GetIconInfoEx was using ICONINFOEXW instead of (previously missing) ICONINFOEX.
- (API Standards) CryptBinaryToString not marked DeclareWide. (Issue #26)
- (Bug fix) StopTrace and QueryTrace missing aliases (Issue #28)
- (Bug fix) DrawThemeParentBackgroundEx case incorrect
- (Bug fix) GetCurrentThemeName missing ByVal on String argument
- (Bug fix) GetFileVersionInfoA, GetFileVersionInfoSizeA, GetDiskFreeSpaceA incorrectly used W aliases. (Issue #27)
- (Bug fix) RegCreateKey missing DeclareWide (Issue #27)
- (Bug fix) Shell library helper functions incorrectly used Null instead of Nothing.
- (Bug fix) SetFocus missing argument

**Update (v7.10.396, 28 Apr 2024):**
- **MAJOR CHANGE:** IShellIconOverlay will now no longer require using VarPtr() around the index output var.
- Added WIC proxy functions (Issue #22)
- Added iphlpapi ICMP APIs (icmpapi.h, 100%)
- Added additional netapi32 APIs, LMJoin.h, LMMsg.h, 100%; some missing APIs from LMShare.h (100% now hopefully)
- Added missing common API CreateBitmap (Issue #21)
- LVTILEVIEWINFO.SizeTile no longer uses redundant SIZELVT UDT
- First half of imagehlp.h/dbghelp.h added
- (Bug fix) PathIsNetworkPathW/PathFindFileNameW were incorrectly misnamed PathIsNetworkPathA/PathFindFileNameW (creating overloads).
- (Bug fix) BITMAPFILEHEADER definition incorrect (missing non-default packing alignment)
- (Bug fix) ImageEnumerateCertificates definition incorrect (ByRef/ByVal mixup)
- (Bug fix) STORAGE_BUS_TYPE values all off by one.

**Update (v7.9.392, 24 Apr 2024):**
- Added additional security dialog stuff; the Directory Object Picker interfaces/coclass 
  and DsBrowserForContainer API; ObjSel.h, DSClient.h 100%

**Update (v7.9.390, 24 Apr 2024):**
- Large expansion of security APIs, mostly secur32.dll and sspicli.dll, from security.h, minschannel.h, sspi.h, issper16.h, and credssp.h
   All are 100% covered with the exception of kernel-mode only defs in sspi.h.
- Added new helper function for APIs/COM interfaces expecting a ByVal GUID:
   UUIDtoLong(UUID, pl1 As Long, pl2 As Long, pl3 As Long, pl4 As Long)
   UUIDtoLong(UUID, pls() As Long)
- Added VBA-related interfaces from vbinterf.h (100% coverage)
- Adjusted custom buffers on DEV_BROADCAST_* types to not leave padding bytes.
- Added non-aliased versions of RtlMoveMemory, RtlZeroMemory, and RtlFillMemory (Issue #20)
- (Bug fix) LoadIconMetrics enum had incorrect values and is now also renamed 
'          to the proper LI_METRIC name.

**Update (v7.9.386, 19 April 2024):**
- Added complete Virtual Disk Service interfaces and custom coclass VdsLoader
   (vdserr.h, vdscmprv.idl, vsprvcm.idl, vdshwprv.idl, vdscmmn.idl, vdslun.idl, 
    vdssp.idl, vdshp.idl, vdsvd.idl, vds.idl, vdshpcm.idl; (from derivation, also
    vds.h, vdshwprv.h, vdslun.h, vdssys.idl/vdssys.h)-- 100%)
- Added DirectML interfaces (directml.h, 100%)
- Added Restart Manager APIs (restartmanager.h, 100% coverage)
- Added DDE APIs (dde.h, ddeml.h 100%)
- Added some misc missing extremely common APIs.

**Update (v7.8.382, 17 April 2024):**
- Added coverage of all Windows Biometric Framework application APIs (winbio_err.h, winbio_ioctl.h, winbio_types.h, winbio.h 100%)
- Added missing WMDM DRM interfaces/coclass (MS forgot to merge these into the SDK when it abandoned a separate WMDM sdk)
- Some additional defs to bring winsvc.h coverage to 100%
- Add some missing WIC GUIDs
- (Bug fix) SERVICE_REQUIRED_PRIVILEGES_INFO[W] definitions incorrect for 64bit
- (Bug fix) EnumServicesStatusEx, GetServiceDisplayName incorrect alias
- (Bug fix) QueryServiceStatusEx, QueryServiceDynamicInformation, GetServiceRegistryStateKey, GetServiceDirectory, GetSharedServiceDirectory, RegisterServiceCtrlHandler[A,W,Ex,ExA,ExW] definitions incorrect for 64bit (Ex incorrect alias as well)
- (Bug fix) QueryServiceStatusEx incorrect additional overload
- (Bug fix) SECURITY_MAX_SID_SIZE value incorrect

**Update (v7.8.379, 12 April 2024):**
- Large expansion of Direct3D 12 interfaces to cover latest SDK version of d3d12.idl
- Added Direct3D 12 Video interfaces
- Added some missing Direct2D and Direct3D 11 interfaces
- Added Windows Media Device Manager application interfaces (mswmdm.h, 50%- provider interfaces todo)
- Added cert signing APIs from Mssign32.dll (mssign.h, 100%)
- (Bug fix) GdipGetLineColors definition incorrect (Issue #18)
- (Bug fix) GdipDrawImagePointsRect[I] definitions incorrect for 64bit (Issue #19)
- (Bug fix) GdipEnumerateMetafileDestPoint[I] definitions incorrect for 64bit

**Update (v7.7.372, 09 April 2024):**
- Minor additions to bring coverage of shellapi.h to 100%
- Added macros/helpers from mfapi.h and mfplay.idl
- Add missing gdip function GdipDrawImageFX
- (Bug fix) GdipFillClosedCurve2[I] definitions incorrect. (Issue #17)

**Update (v7.7.370, 05 April 2024):**
- Added all Background Intelligent Transfer Service interfaces; 100% coverage of:
 bits.idl, bits1_5.idl, bits2_0.idl, bits2_5.idl, bits3_0.idl, bits4_0.idl, bits5_0.idl,
 bits10_1.idl, bits10_2.idl, bits10_3.idl, bitscfg.idl, bitsmsg.h, qmgr.idl.

**Update (v7.7.360, 04 April 2024):**
- Very large expansion of DirectWrite interfaces; only dwrite.h was covered; added 100%
 coverage of dwrite_1.h, dwrite_2.h, and dwrite_3.h
- Added shdeprecated.h (100% coverage). Many of these are still in undocumented use.
- UserEnv.h expanded to 100% coverage
- Added crypto catalog APIs from mscat.h (100% coverage)
- (API Standards) GetClassInfo[A, ExA, Ex] did not conform to API standards. For compatibility,
                 this has been resolved by adding overloads.
- CreateProfile does not have A/W variants. I have *zero* idea where I found otherwise, and with
 differently named arguments... no search results anywhere. Weird.
- Add DWRITE_RENDERING_MODE missing values
                 
**Update (v7.7.350, 31 Mar 2024):**
- Large expansion of mfapi.h coverage; all APIs and GUIDs are covered, only missing the macros
- processenv.h coverage now 100%
- avrt.h 100% coverage in prep. for mfapi.h (limited current coverage)
- Added 100% cover of netioapi.h
- GetEnvironmentStrings now redirects to GetEnvironmentStringsW, per SDK.
- Added security center interfaces from iwscapi.h and APIs from wscapi.h (both 100% covered)
- Added WINDEVLIB_NOLIBS compiler option, completely disabling static library use (intended
 mainly to be able to test with tB Beta 423 or earlier)
- (Bug fix) SetCurrentDirectory[W] definitions incorrect.
- (Bug fix) Certain obscure PE header types missing alternate alignment attribute
- (Bug fix) GetNamedPipeClientComputerName[A.W] definitions incorrect
- (Bug fix) GetNamedPipeHandleState[A,W] definitions incorrect


**Update (v7.7.345, 26 Mar 2024):**
- Added tdh.dll event trace helper APIs (tdh.h; all APIs/types complete but macros not yet added)
- Added some additional native APIs.
- FlushViewOfFile was missing.
- (Bug fix) IMAGE_OPTIONAL_HEADER64 had an extra member and pointer member incorrectly declared as
           LongPtr, making the UDT offsets incorrect when handling a 64bit PE from a 32bit build.
- (Bug fix) The extra member mentioned above *is* in the 32bit version; so the build-linked verson
           (IMAGE_OPTIONAL_HEADER) had to have a conditional added.

**Update (v7.7.343, 22 Mar 2024):**
- (Bug fix) Coclass ActCtx conflicted with type ACTCTX; the former has been renamed CActCtx.
- (Bug fix) ReleaseActCtx had typo in name.

**Update (v7.7.342, 21 Mar 2024):**
- **MAJOR CHANGE:** The common used enum SHGDN_Flags has been renamed SHGDNF, the proper name per SDK.
- **MAJOR CHANGE:** The common used enum SVGIO_Flags has been renamed SVGIO, the proper name per SDK.
- **MAJOR CHANGE:** The common used enum SVSI_Flags has been renamed SVSIF, the proper name per SDK.
- Updated WebView2 to match current stable release 1.0.2365.46
- Filled out KUSER_SHARED_DATA more.
- (Bug fix) NET_ADDRESS_INFO union substitute sized incorrectly.


**Update (v7.7.341, 16 Mar 2024):**
- **MAJOR CHANGE:** The commonly used enum SFGAO_Flags has been renamed SFGAOF, in accordance with a
                   previously overlooked official name for the enum: `typedef ULONG SFGAOF;`
                   It is safe (as far as this package knows) to do a find/replace all for this.
                   Also added missing value SFGAO_PLACEHOLDER.
- For code portability, over the coming weeks and months I'll be replacing `DeclareWide` with `Declare`.
  This will only be done on functions where it doesn't matter; where no arguments or arg UDT members
  are `String`. It will still be used where it matters (especially in A/W functions without the A/W)
- Added missing winmm video/animation consts and structs
- Added helper function InitVariantFromIDList (undocumented inline helper)
- Added interfaces IWebBrowserEventsService, IWebBrowserEventsUrlService (WebEvnts.idl, 100%)
- Added interfaces ILaunchUIContext, ILaunchUIContextProvider
- Added numerous shell related GUIDs
- Added some missing property key related enums from propkey.h (should be 100% now)
- Some enums for shell automation have officially associated IIDs; added these with new EnumId attrib
- Added some missing registry constants and enum associations
- Added SDK helper macros ISLBUTTON, ISMBUTTON, ISRBUTTON, ISDBLCLICK
- EnumWindows, EnumChildWindows, and EnumTaskWindows APIs were inexplicably missing.
- (API Standards) GetAltTabInfo did not conform to WinDevLib API standards (LongPtr instead of String) 
- (API Standards) GetKeyboardLayoutName did not conform to WinDevLib API standards (LongPtr instead of String) 
- (API Standards) ShutdownBlockReasonQuery was inconsistent with ShutdownBlockReasonCreate for String vs LongPtr.
- (API Standards) CreateDesktop[A,ExA,Ex] did not use appropriate `DEVMODE[A,W]` variants.
- (API Standards) RegCreateKey[A,W,ExA,ExW] did not use SECURITY_ATTRIBUTES instead of ByVal LongPtr.
- (API Standards) RegConnectRegistry[A, ExA] did not use String types
- (Bug fix) OpenDesktopA incorrectly used `DeclareWide`
- (Bug fix) FOLDERTYPEID_ GUIDs were not properly defined as Static
- (Bug fix) RegCreateKey, RegConnectRegistryExA definitions incorrect 
- (Bug fix) RegCreateKeyTransacted definition incorrect (wrong alias)
- (Bug fix) Some winmm UDTs lacked required PackingAlignment attribute
- (Bug fix) WAVEFORMAT[EX,EXTENSIBLE] lacked required PackingAlignment attribute

**Update (v7.6.334, 08 Mar 2024):**
- Added 100% coverage of winsafer.h
- Expanded power API coverage; powerbase.h, powersetting.h, powrprof.h 100%.

**Update (v7.6.332, 06 Mar 2024):**
- NamespaceTreeControl default changed to INamespaceTreeControl2
- Added inline helper SDK macros FreeIDListArray[Full|Child], SetContractDelegateWindow
- (Bug fix) INameSpaceTreeControlEvents::OnGetTooltip should be ByVal pszTip
- (Bug fix) MSGBOXPARAMS[A,W], MSGBOXDATA defs incorrect for x64.

**Update (v7.6.330, 04 Mar 2024):**
- Added some additional sync APIs; synchapi.h coverage now 100%.
- IObjectCollection now uses proper types (IUnknown and IObjectArray)
- (Bug fix) IsBadStringPtr missing alias 
- (Bug fix) GetTimeZoneInformationForYear definition incorrect (used Long instead of Integer; no change needed, would work either way)
- (Bug fix) HIMC/HIMCC types for IME APIs were incorrectly Long instead of LongPtr; this was only true on early Windows versions

**Update (v7.6.325, 29 Feb 2024):**
- Suppress new tB warnings for msvbvm60 DLL redirects (this info is still noted in the descriptions for each API)
- (Bug fix) DF_ALLOWOTHERACCOUNTHOOK value incorrect

**Update (v7.6.324, 27 Feb 2024):**
- Added additional Variant/PROPVARIANT helpers; propvarutil.h now 100% covered
- Additional DirectX As Any->proper type
- Substantial improvement to Task Scheduler 2.0 interfaces (intellisense, Boolean instead of Integer where appropriate, descriptions)
- (Bug fix) InitVariantFromString was not a dll export (replaced by macro)
- (Bug fix) VariantToFileTimeArray and VariantToFileTimeArrayAlloc don't exist
- (Bug fix) IScheduledWorkItem missing 3 methods and GetRunTimes, SetCreator methods incorrect.
- (Bug fix) ITaskSettings missing Compatibility Let/Get methods.
- (Bug fix) ITaskSettings3 missing CreateMaintenanceSettings method
- (Name change) ISchedulingAgent was apparently renamed ITaskScheduler by Windows 2000; coclass SchedulingAgent to CTaskScheduler.
               Further, IEnumWorkItems was IEnumTasks before that; why olelib was inconsistent here, I don't know.
               Since the SDK still defines these as aliases, WinDevLib now includes both names for all 3.
- (Name change) TASK_RUNLEVEL corrected to more appropriate TASK_RUNLEVEL_TYPE


**Update (v7.6.322, 24 Feb 2024):**
- Added DSA and DPA APIs (dpa_dsa.h, 100% coverage including macros)
- Further compat updates for The trick's typelibs:
   -IDWriteFontFileLoader.CreateStreamFromKey last arg now retval.
   -ID2D1RenderTarget many arguments now optional, with correct default values where appropriate
   -IWICBitmap.Lock last arg now retval
- ID2D1Factory and ID2D1Geometry had many As Any arguments switched to their proper types
- Added SizeToLongLong helper function
- (Bug fix) PointFToLongLong helper function incorrect.   
- (Bug fix) ID2D1RenderTarget::CreateBitmap definition incompatible with 64bit

**Update (v7.6.320, 20 Feb 2024):**
- Added IPrintDocumentPackage* interfaces and coclasses (DocumentTarget.idl, 100%)
- Added un/under-documented MRU APIs from comctl32
- For compatibility with The trick's D2D and WIC typelibs:
   -D2D1_MATRIX_ types are now flat; the D2D alias versions remain the same, switch to these if you were using the previous defs.
   -ID2D1Effect data arguments are now As Any (no change needed)
   -Some arguments now optional (no change needed)
      NOTE: Unlike VB6, twinBASIC supports ByVal Nothing to pass a null pointer to a ByRef interface/object method.
   -ID2D1DeviceContext::CreateEffect last param now return value
   -IWICBitmapDecoder::GetFrame last param now return value
- Many Direct2D/DirectWrite types were changed from As Any to their real UDT, since tB supports vbNullPtr to pass the optional null.
   While this reduces compatibility with The trick's TLBs (and oleexp), the extra info and intellisense benefits are worth it.
- (Bug fix) PathRemoveBackslashW incorrectly used String.
- (Bug fix) LookupPrivilegeValue[A] used LongPtr instead of String.
- (Bug fix) PointToLongLong ambiguous overloads; new PointFToLongLong for POINTF.
- (Bug fix) All Direct2D effects CLSID functions incorrect (returning UUID_NULL)
- (Bug fix) IDWriteLocalizedStrings, IDWriteTextFormat, IDWriteTextLayout, IDWriteLocalFontFileLoader string arguments improperly ByRef
- (Bug fix) IDWriteInlineObject, IDWriteTextRenderer, and IDWritePixelSnapping argument clientDrawingContext should be ByVal LongPtr.
- (Bug fix) Several DirectWrite font UDTs had plocalename members incorrectly defined as Long, making them incompatible with 64bit


**Update (v7.6.312, 10 Feb 2024):**
- Added IAccessControl/IAuditControl interfaces
- Added numerous missing propsys APIs; propsys.h coverage now 100%
- Added a few missing registry functions, also previously excluded deprecated ones-- winreg.h coverage is now 100.
- GetProcessMemoryInfo now uses As Any so PROCESS_MEMORY_COUNTERS and PROCESS_MEMORY_COUNTERS_EX2 can also be used.
- Added System Restore APIs from SrRestorePtApi.h (100%). IMPORTANT: Event types have been prefixed with SRPT_ due to common name conflicts (e.g. it has BACKUP, RESTORE, etc, that are now SRPT_BACKUP, SRPT_RESTORE, etc)
- Added Compressor APIs from compressapi.h (100%). IMPORTANT: Compress and Decompress have been renamed CompressorCompress and CompressorDecompress, respectively, due to the short name conflict potential.
- (Internal) Moved crypto APIs to their own file, wdAPICrypto.twin. Internet APIs moved to new module wdAPIInternet with wdInternet.twin. DEVPKEY and MiscGUID regions moved to wdDefs.twin. wdAPI.twin was becoming unmanageable and running into performance issues; it was up to 65k lines before this reorganization.
- Implemented all basic Interlocked* APIs. These are implemented primarily as static libraries: Only a few of these are exported by the Windows API, and only on x86.
 To handle this, I've included my Interlocked64 project as a static library. I've also produced a 32bit version to handle all the inline/instrinsic ones besides the basics.
 If you wish to avoid static linking these obj files (while using the APIs), specify the compiler flag:
 #WINDEVLIB_AVOID_INTRINSICS
 This uses the kernel32 versions *where available*: You're limited to InterlockedIncrement, InterlockedDecrement, InterlockedExchange[Add], and InterlockedCompareExchange[64].
 Using any besides those 6 will trigger the static library to be included.
 NOTE: TEMPORARY: Due to editing instability, a default alternative of ONLY the kernel32s are set-- for use in Beta 423. See wdInterlocked.twin.
- Added addtional error codes
- Added cards.dll APIs for 32bit only (no 64bit build exists)
 
**Update (v7.5.310, 26 Jan 2024):**
- Massive expansion of crypt APIs; coverage of wincrypt.h, dpapi.h (crypto data protection) and mssip.h now 100%
- Coverage of wintrust.h is now 99%; all but a couple of difficult to decipher macros and a byte sequence the order needs to be verified for.
- Coverage of memoryapi.h is now 100% (excluding APIs only available to Store Apps)
- Added UserNotification2 coclass; oleexp had this with a default of IUserNotification2, and while WinDevLib had UserNotification as a coclass, it had IUserNotification as a default without listing 2. Added 2 and the additional coclass.
- EVENT_FILTER_EVENT_ID is now buffered to the maximum number of IDs. This allows using it directly, at the expense of not being able to use LenB for size.
- Virtual* memory functions now use ByVal addresses instead of ByRef As Any; 99% of code uses this definition.
- (Bug fix) CertFreeCertificateContext definition incompatible with x64
- (Bug fix) SwapVTableEntry helper not working with old defs


**Update (v7.4.308, 20 Jan 2024):**
- Added interface IAttachmentExecute and coclass AttachmentServices.
- Added interface IStorageProviderBanners, and coclass StorageProviderBanners.
- Substantial expanson of crypto APIs; bcrypt.h, ncrypt.h, and ncryptprotect.h all now have 100% coverage, and wincrypt.h coverage has doubled (though still has quite a bit to go)
- Crypto provider enum Crypt_Providers (dwProvType) renamed to CryptProviders to resolve conflict with SDK-defined CRYPT_PROVIDERS type.
- Numerous missing IShellMenu related consts/types; fixed incorrect intellisense associations.
- (Bug fix) MEMORYSTATUS definition incorrect (incompatible with 64bit). The associated API should not be used however, as it has problems with >4GB RAM. Use GlobalMemoryStatusEx.


**Update (v7.3.306, 17 Jan 2024):**
- Some additional crypto APIs.
- Added undocumented TaskDialogIndirect button flags (Abort, Ignore, Continue, Retry, Help) and renamed the enum to the proper SDK-defined name (replace TDBUTTONS with TASKDIALOG_COMMON_BUTTON_FLAGS)
- Added x,y option to PointToLongLong helper.
- Added some missing GDI defs and macros.
- (Bug fix) Numerous duplicated enum values undetected last time.

**Update (v7.3.304, 15 Jan 2024):**
- Added legacy Sync Manager interfaces/coclasses (mobsync.h, 100%)
- Added process snapshot APIs (ProcessSnapshot.h, 100% coverage)
- Added all consts (grouped as enums where possible) from propkey.h
- Added new property keys from propkey.h
- Added some missing STR_ binding strings.
- Small additions to get shellapi.h coverage to 100%
- Added undocumented interfaces IInfoBarMessage, IInfoBarHost, and IBrowserProgressSessionProvider (for the popup banner menus in NSEs)
- Added undocumented interfaces IShellFolder3, IFilterItem, IItemFilter
- Added undocumented interfaces IScope, IScopeItem (NSE filtering)
- (Bug fix) LockWorkStation incorrect case.
- (Bug fix) SHFILEOPSTRUCT[A,W] definition incorrect for x86


**Update (v7.2.301, 10 Jan 2024):** Bug fix: Numerous duplicated enum values.

**Update (v7.2.300, 09 Jan 2024):**:
- Added wincred advapi32.dll APIs; wincred.h, 100% coverage
- Completed adding WinHttp APIs, winhttp.h coverage now 100% (note: The WinHttp interface/coclass is )
- Added remaining websocket.dll APIs, websocket.h coverage now 100%
- Added pointer encode/decodes functions (and kernel32's Beep): utilapiset.h 100% coverage
- A few missing WinInet APIs
- Around 100 additional HRESULT error constants w/ descriptions.
- Base WinRT IInspectable and some initialization APIs and HSTRING APIs added.
- (Bug fix) All ERROR_DS_x constants were wrong. ICM ERROR_x constants were wrong.

**Update (v7.2.289, 06 Jan 2024):** Bug fix: InternetConnect definition incorrect.

**Update (v7.2.288, 06 Jan 2024):**
- Added Photo Acquisition interfaces and coclasses (photoacquire.h, 100%)
- Added accessibility APIs from oleacc.dll (oleacc.h now 100% coverage). Really thought these were already added; there's a bug in oleexp where most are missing from that too despite presence in source.
- Added inline Library helper functions from ShObjIdl_core.h; also some additional shell32.dll APIs.
- Added SDDL language string constants; coverage of sddl.h now 100%.
- Additional advapi32.dll security APIs, to bring coverage of securitybaseapi.h to 100%.
- Added 100% coverage of dssec.h.
- Cleaned up PROCESS_BASIC_INFORMATION
- (Bug fix) LogonUserEx[A,W] definitions incorrect.
- (Bug fix) CreateWellKnownSid definition incorrect.
- (Bug fix) GetSidIdentifierAuthority definition likely incorrect.
- (Bug fix) SHChangeUpdateImageIDList missing 1-byte packing attribute.
- (Bug fix) A couple setup APIs missing 32bit 1-byte packing attribute.


**Update (v7.1.286, 02 Jan 2024):**
- Added initial coverage of Lsa* APIs from advapi32.dll/NTSecAPI.h/LSALookup.h/ntlsa.h
- WIC: Converted LongPtr buffer arguments to As Any, for more flexibility in what can be supplied.
- WIC: Converted all ByVal VarPtr(WICRect) LongPtr's to ByRef WICRect.
- (Bug fix) IWICBitmapSourceTransform::CopyPixels definition incorrect.
- (WinDevLibImpl) Added Implements-compatible WIC interfaces for custom codec creation.

**Update (v7.0.283, 01 Jan 2024):**
- Improved enum associations/formatting for WIC.
- Added numerous missing GUIDs from wincodecsdk.h
- (Bug fix) IWICPalette, IWICFormatConverter, IWICBitmapDecoderInfo, IWICPixelFormatInfo2, IWICMetadataReaderInfo, IWICMetadataHandlerInfo, IWICBitmapCodecInfo, IWICComponentInfo, WICMapGuidToShortName, WICMapSchemaToName had numerous ByVal/ByRef mixups.


**Update (v7.0.282, 01 Jan 2024):**
- Added all variable conversion and arithmetic helpers from oleauto.h; coverage of that header now 100% (of supported by language). 
- Additional GUIDs and error consts from olectl.h to bring that header's coverage to 100%.
- VARCMP enum renamed VARCMPRES to avoid conflict with VarCmp API.
- Added missing flags for VariantChangeType[Ex]
- SHFileOperation and SHFILEOPSTRUCT did not conform to API standards. Struct names were incorrect; the operations aborted member was incorrectly defined as Boolean, but the padding bytes prevented it from failing the entire function.
- SysAllocStringByteLen now use ByVal As Any, since either a String or LongPtr would be ByVal.
- (Bug fix) SysAllocString definition incorrect (Long instead of LongPtr, impacting 64bit)
- (Bug fix) SysFreeString definition incorrect (ByRef instead of ByVal)
- (Bug fix) SysReAllocStringLen should use DeclareWide
- (Bug fix) LHashValOfName is a macro, not an export; now implemented properly.
- (Bug fix) FORMATETC used a Long for CLIPFORMAT, which is incorrect.
- (MAJOR BUG FIX) IStream was missing UnlockRegion. This impacted numerous derived interfaces, throwing off their vtables, completely breaking them.

**Update (v7.0.280, 28 Dec 2023):**
- INDEXTOOVERLAYMASK was inexplicably missing; also added inverse, OVERLAYMASKTOINDEX.
- Additional setup APIs-- newdev.h, 100% coverage, and additional cfgmgr32 APIs.
- Additional kernel32 APIs-- processthreadsapi.h now has 100% coverage
- (Bug fix) SetupDiGetClassDevsW did not conform to WinDevLib API standards.
- (Bug fix) Some SetupAPI defs did not have the required 1-byte packing on 32bit
- (Bug fix) NMLVKEYDOWN and NMTVKEYDOWN did not have required packing alignment

**Update (v7.0.277, 21 Dec 2023):**
- Added customer caller for AuthzReportSecurityEvent (experimental).
- (Bug fix) SHEmptyRecycleBinW, PathRemoveBackslash, PathSkipRoot, CreateMailslot did not conform to API standards
- (Bug fix) All SHReg* APIs missing W variants
- (Bug fix) PathAddExtension, PathAddRoot, EnumSystemLanguageGroups, LoadCursorFromFile, waveInGetErrorText definitions incorrect (misplaced alias)
- (Bug fix) PathIsDirectoryA/W, PdhAddEnglishCounterA definitions incorrect (invalid alias)
- (Bug fix) GetLogicalDriveStringsA definition incorrect (DeclareWide on ANSI)
- (Bug fix) Missing DeclareWide:
    Get/SetComputerName[Ex]
    All THelp32.h APIs
    SHUpdateImage
    ShellNotify_Icon
    WaveIn/OutDevCaps
    HttpQueryInfo


**Update (v7.0.276, 20 Dec 2023):**
- Added cryptui.dll APIs (cryptuiapi.h, 100% coverage)
- Some additional SetupAPI and Cfgmgr32 defs, as well as devmgr.dll APIs documented and not (show device manager, prop pages, problem wizard, etc)
- More inexplicably missing shell32 APIs
- Additional APIs from ShellScalingAPI.h (now 100% coverage)
- (Bug fix) Duplicated DEVPROP_TYPE_* values.
- (Bug fix) GetExplicitEntriesFromAcl definition incorrect (misplaced Alias)
- (Bug fix) Wow64RevertWow64FsRedirection lacked explicit ByVal modifier.
- (Bug fix) Get/SetProcessDpiAwareness definitions incorrect.




**Update (v7.0.272, 17 Dec 2023):**

***tbShellLib is now WinDevLib - Windows Development Library for twinBASIC***

***MAJOR CHANGES***
*LARGE_INTEGER*
I've been considering these for a long time, and decided to pull the trigger before tB goes 1.0. 

The LARGE_INTEGER type is defined  in C as:

```
typedef union _LARGE_INTEGER {
    struct {
        DWORD LowPart;
        LONG HighPart;
    } DUMMYSTRUCTNAME;
    struct {
        DWORD LowPart;
        LONG HighPart;
    } u;
    LONGLONG QuadPart;
} LARGE_INTEGER;
```

The Windows API, from user to native to kernel, all recognize the QuadPart member and apply 8-byte packing rules.
VB6 and VBA (except 64bit) lack a LongLong type, so programmers have traditionally used the LowPart/HighPart option.
This *does not* trigger 8 byte packing rules, and while problems from this are rare in 32bit mode, they're quite common
in 64bit mode. As a result of this, WinDevLib has up until now kept the traditional definition for LARGE_INTEGER and 
instead substituted a QLARGE_INTEGER or ULARGE_INTEGER in it's own definitions.
This will now change. The original plan was to wait for union support which would allow both while still triggering
the 8 byte alignment rules, but that has recently been confirmed as a post-1.0 feature. When that is added, the old
option will be added back in.
LARGE_INTEGER now by default uses QuadPart, and all QLARGE_INTEGER have been changed to LARGE_INTEGER.

Reminder: This does greatly simplify things; you can remove all conversions to Currency and related multiply/divide 
          by 10,000. Also, note that if you use your own local definition, WinDevLib does not supercede it for your
          own code. It is strongly recommended to switch away from Currency when doing 64bit updates.

A compiler flag is available to restore the old definition (but not the use of QLARGE_INTEGER in WinDevLib defs):
WINDEVLIB_NOQUADLI

*SendMessage and PostMessage*
These will now conform to the same API standards as all other functions; the undenominated (without A or W suffix)
will now point to SendMessageW and PostMessageW and use DeclareWide. Note that these have never affected the target
itself, it's always just modified how String arguments are interpreted. 99% of usage of these will not be impacted
by this, since you'll still be able to use String and not nee to modify the result for ANSI/Unicode conversion.
PostMessage already used DeclareWide, which was perhaps causing unexpected issues in the edge cases.

**Addtional changes:**
- Added interface IActCtx and coclass ActCtx.
- Missing WH_ enum values and associated types for SetWindowsHookEx
- Numerous missing VK_* virtual key codes
- Missing WM_* wParam enums.
- Several service APIs did not conform to WinDevLib API standards with respect to A/W/DeclareWide UDT naming.
- Added a lot of additional user32 content.
- Added variable min/max constants from limits.h (100% coverage)
- Redid FILEDESCRIPTOR[A,W] to use proper FILETIME types and Integer for WCHAR instead of 2x Byte.
- Added several types associated with clipboard formats.
- Added unsigned variable helper functions (thanks to Krool for these): UnsignedAdd, CUIntToInt, CIntToUInt, CULngToLng, and CLngToULng. CULngToLng has an override between the original Double and LongLong, CLngToULng does too but rewrites the output into an argument since tB can't overload purely based on function return type.
- Added gesture angle macros GID_ROTATE_ANGLE_TO_ARGUMENT/GID_ROTATE_ANGLE_FROM_ARGUMENT
- Added hundreds of additional NTSTATUS values.
- Added overloads to LOWORD and HIWORD to handle LongLong directly.
- winuser.h now has 100% coverage of language-supported definitions (10.0.25309 SDK); the largest header to date with this distinction with over 16000 lines in the original.
- (Bug fix) LBItemFromPt was marked Private.
- (Bug fix) RealGetWindowClass definition incorrect (invalid alias).
- (Bug fix) Duplicated constant: CCHILDREN_SCROLLBAR
- (Bug fix) PostThreadMessage definition incorrect and did not meet API standards.
- (Bug fix) InsertMenuItem[A,W] definitions technically incorrect although not causing an error. Also did not conform to API standards.
- (Bug fix) PostThreadMessage definition incorrect.
- (Bug fix) PostMessageA incorrectly had DeclareWide.
- (Bug fix) ILCreateFromPathEx was removed as it's not exported from shell32 either by name or ordinal.
- (Bug fix) ILCloneChild, ILCloneFull, ILIsAligned, ILIsChild, ILIsEmpty, ILNext, and ILSkip are only macros; they were declared as shell32.dll functions. Some of these were aliases and modified as appropriate, the rest were implemented as functions.
- (Bug fix) ILLoadFromStream is exported by ordinal only.
- (Bug fix, WinDevLibImpl) IPersistFile method definition incorrect.


**Update (v6.6.269):**
- Added helper function GetNtErrorString that gets strings for NTSTATUS values. GetSystemErrorString already exists for HRESULT.
- SHLimitInputEdit didn't have the ByVal attribute included, making it easy to not realize it's then required when called.
- CreateSymbolicLink API inexplicable missing.
- LIMITINPUTSTRUCT has been renamed to the original, correct name LIMITINPUT. The original documentation and demos have made this change too with the recently released universal compatibility update.

**Update (v6.6.268, 11 Dec 2023):**
- Added UI Animation interfaces and coclasses
- Added Radio Manager interfaces and some undocumented coclasses to use them. Added undocumented interface IRadioManager with coclass RadioManagementAPI: This controls 'Airplane mode' on newer Windows.
- Added IThumbnailStreamCache and coclass ThumbnailStreamCache. Note: Due to simple name potential conflicts, flags prefixed with TSC_. A ByVal SIZE is replaced with ByVal LongLong; copy into one.
- Added additional event trace APIs; coverage of evntrace.h is now 100%.
- Additional BCrypt APIs sufficient for basic public key crypto implementations.
- Added additional language settings APIs from WinNls.h; coverage is near or at 100% now.
- Added remaining transaction manager APIs; coverage of ktmw32.h is now 100%.
- Added all remaining .ini/win.ini file APIs.
- Added misc other APIs.
- Added memcpy alias for RtlMoveMemory (in addition to CopyMemory and MoveMemory)
- Several event trace APIs and transaction API improperly used 'As GUID', which is undefined in tbShellLib and will refer to the unsupported stdole GUID.
- Reworked the way the REASON_CONTEXT union was set up; the old version would likely not work as implied.
- (Bug fix) KSIDENTIFIER union size incorrect.

**Update (v6.5.263, 06 Dec 2023):**
- Added numerous missing shell32 APIs.
- Some additional kernel32 APIs, bringing coverage of fileapi.h to 100%.
- Added numerous IOCTL_DISK_* constants and associated UDTs.
- Converted some ListView-related consts to enums to use with their associated UDTs.
- Added missing name mappings structs for SHFileOperation.
- (Bug fix) BITMAPFILEHEADER, DISK_EXTENT, VOLUME_DISK_EXTENT, and STORAGE_PROPERTY_QUERY typed improperly marked Private.
- (Bug fix) STORAGE_PROPERTY_QUERY definition incorrect
- (Bug fix) SCSI_PASS_THROUGH_BUFFERED24 definition incorrect.
- (Bug fix) GetVolumeInformationByHandle definition incorrect.
- (Bug fix) ReadFile did not conform to tbShellLib API conventions (ByVal As Any instead of OVERLAPPED)


**Update (v6.5.260, 04 Dec 2023):**
- Added all authz APIs/consts/types from authz.h; note that AuthzReportSecurityEvent is currently unsupported by the language. However, it internally calls AuthzReportSecurityEventFromParams.
- Added many missing shlwapi APIs; URL flags enum missing values
- Updated shlwapi "Is" functions to use BOOL instead of Long where that way in sdk.
- Completed all currently known PROCESSINFOCLASS structs for NtQueryInformationProcess.
- Added custom enums for PROCESS_MITIGATION_* structs
- (Bug fix) SHGetThreadRef/SHSetThreadRef definitions incorrect
- (Bug fix) SHMessageBoxCheck definition incorrect
- (Bug fix) Path[Un]QuoteSpaces definitions incorrect

**Update (v6.4.258), 28 Nov 2023):**
- Large number of additional advapi security APIs (AccCtrl.h and AclAPI.h, 100% coverage)
- Additional crypto APIs
- (Bug fix) Missing FindFirstFileEx flag FIND_FIRST_EX_ON_DISK_ENTRIES_ONLY.

**Update (v6.4.257), 26 Nov 2023):** GdipGetImageEncoders/GdipGetImageDecoders definitions "incorrect" for unclear reasons... Documentation indicates it's an array of ImageCodecInfo, which does not contain any C-style arrays, but there's a mismatch between the byte size and number of structs * sizeof. Changed to As Any to allow byte buffers in addition to oversized ImageCodecInfo buffers.
**Update (v6.4.256, 25 Nov 2023):**
- Added inexplicably missing basic versioning and sysinfo APIs from kernel32.
- Added ListView subitem control undocumented CLSIDs.
- Additional sys info classes (NtQuerySystemInformation).
- Misc. API additions.
- (Bug fix) GetAtomName[A,W] and GlobalGetAtomName[A,W] definitions incorrect.
- (Bug fix) Multiple ole32 functions incorrectly passing ANSI strings.
- (Bug fix) ListView_GetItemText was thoroughly broken.
- (Bug fix) GetSystemDirectory definition incorrect.
- (Bug fix) EnumPrintersA definition incorrect; GetPrinter, SetPrinter, and GetJob definitions technically incorrect but no impact unless you had redefined associated UDTs.
- (Bug fix) UNICODE_STRING members renamed to their proper SDK names. I realize this is a substantial breaking change but it's a minor adjustment and I feel it's important to be faithful to the SDK.

**Update (v6.3.253, 17 Nov 2023):**
- Additional crypto APIs (both classic and nextgen)
- Added GetSystemErrorString helper function to look up system error messages.
- (Bug fix) FormatMessage did not follow W/DeclareWideString convention; last param not ByVal.
- (Bug fix) RtlDestroyHeap has but one p.
- (Bug fix) CoCreateInstance overloads not playing nice. Only a single form available now.

**Update (v6.3.252, 11 Nov 2023):**
- Expanded bcrypt coverage
- Added RegisterDeviceChangeNotification and the numerous assorted consts/types (dbt.h, 100% coverage)
- Added DISP_E_* and TYPE_E_* error messages w/ descriptions. Added additional errors and descriptions for several original oleexp error sets.
- The WBIDM enum that was full of IDM_* values has had the values changed to WBIDM_*. IDM_ is the standard prefix for menu resources, so these would often conflict with projects not using the same resource id, and the ids here are for Win9x legacy content.
- All the fairly useless system info UDTs and an actually useful one, SYSTEM_PROCESS_ID_INFORMATION was missing.
- Additional shell32 APIs
- (Bug fix) Helper function NT_SUCCESS was improperly Private
- (Bug fix) SetupDiGetClassDevPropertySheets[W] definitions incorrect


**Update (v6.3.250, 5 Nov 2023):**
- Added Credential Provider interfaces from credentialprovider.h
- Added missing TlHelp32.h APIs/structs, now covered 100%. 
- Added several types/enums related to things already in project.
- (Bug fix) Duplicate of NETRESOURCE type. Project was subsequently analyzed for further duplicated types, and 4 other bugs in this class were eliminated.
- (Bug fix) No base PEB type defined.
- (NOTICE) OpenGL is being deferred until twinBASIC has Alias support (planned).

**Update (v6.3.240):**
- Added interfaces IComputerAccounts, IEnumAccounts, IComputerAccountNotify, and IProfileNotify with coclasses LocalUserAccounts, LocalGroups, LoggedOnAccounts, ProfileAccounts, UserAccounts, and ProfileNotificationHandler. Also added numerous PROPERTYKEYs associated with this functionality.
- Added a limited set of Winsock APIs. Note that with the exception of WSA* APIs, the short, generic names have been prefixed with ws_.
- Misc API additions including undocumented shell32 APIs, and additional ntdll APIs.
- Additional PE file structs
- (Bug fix) Several WebView2 interface had incompatible Property Get defs for ByVal UDT workarounds.


**Update (v6.2.238):**
- Added a limited set of winhttp APIs
- Added misc APIs for recent projects
- (Bug fix) RegQueryValueEx/RegQueryValueExW/RegQueryValueExA definitions incorrect.

**Update (v6.2.237):** Missing consts for upcoming project.

**Update (v6.2.234):**
- Added additional file info structs, exe header structs, and ntdll APIs
- (Bug fix) Some Disk Quota interface enums had incorrect names and in some cases values.

**Update (v6.2.232):** 
- Added gdi32 Color Management (ICM) APIs. 
- Additional sysinfo UDTs. 
- TypeHints for NT functions missing them.

**Update (v6.2.230):** 
- Added Windows Networking (WNet) APIs (winnetwk.h, 100% coverage (mpr.dll))
- Major expansion of internationalization API coverage from winnls.h.
- Added numerous missing common User32 functions.
- Misc bug fixes, inc. InsertMenuItem entry-point not found, missing menu alternates (W or A variations)
- Added overloads for a number of functions, if you have any trouble with the following, please file a bug report:
CoUnMarshalIface

IsValidLocaleName
EnumDateFormatsExEx
EnumCalendarInfoExEx

GetSystemDefaultLocaleName
GetCurrencyFormatEx
GetNumberFormatEx
GetCalendarInfoEx

SetUserGeoName

GetThreadPreferredUILanguages
SetThreadPreferredUILanguages
SetProcessPreferredUILanguages
GetProcessPreferredUILanguages

LocaleNameToLCID

GetDurationFormat
GetDurationFormatEx

GetLocaleInfoEx
ResolveLocaleName

GetNLSVersion
GetNLSVersionEx

ToUnicode

LoadBitmap[A,W]

ModifyMenu
InsertMenu

StgMakeUniqueName

SHEvaluateSystemCommandTemplate
SHIsFileAvailableOffline
SHSetLocalizedName
SHGetLocalizedName
SHRemoveLocalizedName

GetClassInfo[A, Ex, ExA]

RmAddFilter
RmRemoveFilter


**Update (v6.1.229):** Bug fix: A number of APIs had missing 'As <type>` statements, which were upgraded to errors. tB had previosly not caught these.

**Update (v6.1.228):**
- Completed imm32 APIs
- Added Job Object APIs
- Completed Virtual Disk APIs (virtdisk.h, 100% coverage)
- Many missing gdi32.dll APIs
- Misc APIs, inc. some power APIs
- All UDTs for NtQueryInformationFile (through current Win11)
- Bug fix: GDI object enum duplicate
- Bug fix: Some incorrect UDTs


**Update (v6.0.220):** 
- Added Network List Manager interfaces and coclass NetworkListManager.
- Added WININET APis (wininet.h, 99% coverage-- autoproxy defs unsupported by language)
- Added all APIs from iphlpapi.h (IP Helper; network stats); netioapi.h not included. Will be in future release.
- Added all Console APIs (wincon.h/wincontypes.h/consoleapi[, 2,3].h) and Comm APIs. WinEvent APIs and consts.
- FileDeviceTypes has been renamed DEVICE_TYPE, per usage in km
- Added most UDTs for GetFileInformationByHandle and native equivalents.
- Added Vista+ Thread Pool APIs, including inlined ones (threadpoolapiset.h, 100% coverage)
- Added Windows 10+ Secure Enclave APIs (enclaveapi.h, 100% coverage)
- dlgs.h, part of windows.h, has been added *AS AN OPTIONAL EXTENSION* due to anticipated naming conflicts with common names like 'lst1'. Add the compiler constant `TB_SHELLLIB_DLGH = 1` to include these. 
- Bug fix: Numerous UDTs with LARGE_INTEGER changed to QLARGE_INTEGER where the lack of 8-byte QuadPart was throwing alignment off. Note that in the future, tB will have union support, at which point LARGE_INTEGER will be changed to one, and all QLARGE_INTEGER replaced.

**Update (v5.3.214):** Added all DWM APIs from dwmapi.h. Added undoc'd shell app manager interfaces/coclasses. Added CPL applet defs. Misc API additions and bugfixes.

**Update (v5.2.210-212):** Additional APIs for upcoming project release.

**Update (v5.2.208, 30 Aug 2023):** Substantial API additions; inc. SystemParametersInfo structs/enums, display config, raw input, missing dialog stuff. Additional standard helper macros found in Windows headers.

**Update (5.1.207):** 
- Added PropSheet macros
- Set PROPSHEETPAGE to V4 by default
- Add missing PropSheet consts
- Bug fix: PROPSHEETHEADER definitions incorrect
- Bug fix: PostMessage API not 64bit compatible
- Bug fix: Several ListView macros not 64bit compatible

**Update (5.1.206):** 
- Updated WebView2 to match 1.0.1901.177. 
- Completed all advapi32 registry functions.
- Expanded Media Foundation APIs.
- Bug fix: Property Sheet callback enums were missing values and improperly organized.
- Misc bug fixes and additions to APIs.

**Update (v5.0.203):** Bug fix: D3DMATRIX layout with 2d array was incorrect.

**Update (v5.0.201):** 
- Added some missing DirectShow media stream interfaces. 
- Complete coverage of winmm API sets for wave, midi, time, sound, mmio, joystick, mci, aux, and mixer.
- Complete coverage of printer and print spooler APIs from winspool.
- Major expansion of security-related APIs
- Added D3D compiler APIs and effects interfaces; 
- Added basic DirectSound interfaces/apis.
- Bug fix: ShowWindow relocated to slShellCore.twin to avoid amibiguity with SHOWWINDOW enum.
- Bug fix: Misc. bug fixes to APIs.

**Update (v4.16.193):** Small API update for upcoming project; some resource loading APIs were missing.

**Update (v4.16.191):** Bug fix: Multiple instances of errors for auto-declaring Variants, Bug fix: `GetClipboardData` incorrectly returned a Long (should be LongPtr).

**Update (v4.16.190):** Critical bug fix: TB_SHELLLIB_LITE mode was broken. Added additional DirectX errors w/ desciprtions. Added initial D3D compiler apis, note that by default, these direct to d3dcompiler_47.dll, however you can specify compiler flag D3D_COMPILER = 44, 45, and 46 to use those.

**Update (v4.15.188):** Added SAFEARRAY APIs for manual operations on them and some more TypeLib-related APIs.

**Update (v4.14.185):** Bug fix: lstrcmp, lstrcmpi, and lstrcat declarations were incorrect. Some additional [ TypeHint ] attributes add.

**Update (v4.14.184):** Added SxS Assembly interfaces and APIs. Added MAKEINTRESOURCE macro. Added additional error messages. Made TaskDialogIndirect returns Optional per MSDN.

**Update (v4.14.182):** Added missing kernel32 string functions. Added SUCCEEDED helper function.

**Update (v4.14.181):** Bug fix: CHARFORMAT2[A|W] was incorrectly declared.

**Update (v4.14.180):** Much more extensive coverage of PROPVARIANT and Variant helpers for supported VB types (use changetype first to use them with unsigned et al).

**Update (v4.14.178):** Added partial Virtual Disk APIs and unsigned PROPVARIANT helpers.

**Update (v4.13.177):** Bug fix: Helper function UI_HSB had a syntax error.

**Update (v4.13.175):** Ribbon UI IIDs were missing.

**Update (v4.13.174):** Added caret APIs. Bug fix: Certain DirectWrite interfaces had members incompatible with x64. *IMPORTANT:* Having a single format for both 32 and 64bit breaks compatibility with the 32bit-only version. Previously `DWRITE_TEXT_RANGE` arguments were passed as two separate arguments, you'll now need to copy them to a single LongLong to pass.

**Update (v4.12.172):** User info APIs added.

**Update (v4.12.171):** No change; version number incremented to test package manager.

**Update (v4.12.170):** Bug fix: IOleInPlaceSite::Scroll scrollExtant should be ByVal. Added common error consts w/ descriptions.

**Update (v4.12.166):**
- Added HTMLHelp APIs and misc ones that should be grouped with existing sets.

- New option: tbShellLib now has a 'Lite mode' designed to increase performance for users who typically define APIs themselves. In this mode, all API definitions in slAPI and slAPIComCtl are excluded, as are all misc API enums/types/consts in slDefs, and mPKEY.

- To use Lite mode, go to your project settings, go to 'Project: Conditional compilation constants', ensure it's checked to enable, and add `TB_SHELLLIB_LITE = 1`.

**Update (v4.11.164):** Added Sensor APIs and Location APIs, including all related GUIDs/PKEYs from sensors.h. Added some APIs that belong with the previously added ones; major additions are likely over for now. Misc bugfixes to APIs.

**Update (v4.10.160):** Added IStorageProviderHandler and IStorageProviderPropertyHandler. Substantial updates to API sets.

**Update (v4.9.154):** Updated WebView2 interface set to latest stable release, v1.0.1774.30. Added additional APIs, focusing on Setup APIs, NTDLL, and data protection APIs. 

**Update (v4.8.147):** The OPENFILENAME[A,W] definitions were, inexplicably, still incorrect even though I thought I modified them when I made the issue for the pending fix.

**Update (v4.8.146):** The Common Controls API set did not conform to the project API standards at all; sometimes even within a single control's definitions. Be mindful if you've been using untagged aliases of A/W here. Numerous other small bug fixes. Many additional APIs.

**Update (v4.7.144):** Numerous bug fixes, including changing all olepro32.dll APIs to oleaut32, as the former doesn't exist in 64bit Windows and the functions have been exported by the latter since Win2k. Also added another large batch of APIs, with a focus on GDI drawing.

**Update (v4.6.142):** Some improvements/fixes to certain argument types in DirectX ifaces. Added a large number of font and text APIs in preparation for an upcoming project.

**Update (v4.6.139):** Bug fix: DirectComposition uses numerous overloaded methods; it's apparently an undocumented compiler behavior that these appear in reverse order from their declarations in the v-table, so the order had to be swapped for all overloads. These are currently uniquely named rather than taking advantage of tB's overloading supporting until I hear back from Wayne about the internals of support/implementation for it.

**Update (v4.6.138):** Several bug fixes, added misc commonly used APIs so far overlooked, and a number of additional APIs, focusing on registery, setup apis, and display settings apis.

**Update (v4.6.134): Critical bug fix:** A second `WM_USER` was accidentally made Public, which would cause numerous ambiguity and constant expression errors in any project using it or a constant derived from it. Also added keyboard APIs and some misc common ones that had been overlooked.

**Update (v4.6.132):** Numerous bug fixes related to string handling (ByRef LongPtrs that should have been ByVal), added another large batch of APIs.

**Update (v4.5.130):** Some minor bug fixes, added IInputPaneAnimationCoordinator, added another batch of APIs (focused on GDI, thread synchronization, and activation contexts). 

**Update (v4.5.128):** A number of DirectX interfaces were incompatible with x64 due to ByVal UDTs; these were imported from VB6 declares as e.g. 2 ByVal Longs for a point, but that won't work on x64 because of an 8 byte stack alignment. To keep codebases simple, points now use a single LongLong for *both* 32 and 64 bit. You declare a LongLong to pass, then use CopyMemory to copy your D2D1_POINT_F or other type into it. Also added some more APIs.

**Update (v4.5.126):** Added DirectComposition Presentation Manager interfaces, added additional APIs (focused on window management and file i/o), some minor bugfixes.

**Update (v4.4.124):** Important bug fixes and additional APIs (GDI printing and window transparency).

**Update (v4.4.122):**

- Critical bug fix for new tB builds (correctly) flagging Optional UDTs as errors. 

- Added UI Ribbon interfaces, coclasses, and PKEYs. (UIRibbon.h).

- Added interface IContextCallback with coclass ContextSwitcher (and related APIs).


**Update (v4.3.120):** 

- Added Disk Quota interfaces IDiskQuotaControl (with coclass DiskQuotaControl), IDiskQuotaUser, IDiskQuotaUserBatch, IEnumDiskQuotaUsers, and IDiskQuotaEvents.

- Bug fixes for certain `Optional` issues

- Added missing Direct2D flag to enable color fonts

- Expanded APIs focusing on subclassing, file mapping, memory management, and NT objects.

**Update (v4.3.114):** Important bug fixes for CreateThread ([#14](https://github.com/fafalone/tbShellLib/issues/14)), other bug fixes including IDataObject::DAdvise sink arg, and additional APIs.

**Update (v4.3.112):** Added some base OLE/COM interfaces I feel were substantial oversights from both olelib and oleexp; IDataAdviseHolder, IOleAdviseHolder, IDropSourceNotify, IEnterpriseDropTarget, and IContinue.

**Update (v4.3.102):** 

- Added some missing base OLE/COM interfaces: IQuickActivate, IAdviseSinkEx, IPointerInactive, IOleUndoManager, IEnumOleUndoUnits, IOleParentUndoUnit, IOleUndoUnit, IViewObjectEx, IOleInPlaceSiteWindowless, IOleInPlaceSiteEx, IOleInPlaceObjectWindowless.

- Additional APIs, focused on desktop/winstation APIs and DPI awareness APIs.

**Update (v4.2.98):** Numerous new APIs; some minor bugfixes.

**Update (v4.2.96):** Added missing Core Audio interfaces/GUIDs. Significant API coverage expansion.

**Update (v4.1.94):** Added Packaging API interfaces (msopc.idl). Added Netaddress control defs (newer version of old IP address control, msctls_netaddress; the old one, SysIPAddress32, is still there).

**Update (v4.0.93, 01 Apr 2023):** `Currency` in new interfaces changed to `LongLong`. 

**Update (v4.0.92):** 

- Completed Media Foundation interfaces up through the most recent Windows 11 SDK. This includes the capture engine and other entirely new feature sets.

- Added CoreAudio Spatial Audio interfaces (newer Win10 versions/Win11 only)

- Added IPropertyPage[2] and IPropertyPageSite interfaces.

- Added ISimpleFrameSite interface

- Bug fix: AUDCLNT_RETURNCODES were all incorrect.

**Update (v3.12.88):** Added misc. interfaces IDelayedPropertyStoreFactory, IStorageProviderCopyHook, IDesktopGadget/Coclass DesktopGadget, IQueryCodePage, IStreamUnbufferedInfo, IUserAccountChangeCallback, IOpenSearchSource, IDestinationStreamFactory, ICreateProcessInputs, and ICreatingProcess. Continued adding APIs and Media Foundation interfaces.

**Update (v3.11.84, v3.11.86):** Additional APIs and Media Foundation stuff.

**Update (V3.11.82):** Additional API expansion for upcoming projects. Added Media Foundation / D3D12 sync interfaces/GUIDs. Added Media Foundation Capture Engine interfaces/GUIDs. Realized I actually have a ton more Media Foundation stuff not yet included. 

**Update (v3.10.80):** Additional API expansion for upcoming projects.

**Update (v3.10.72):** Added a number of important APIs for upcoming projects. Added EP_* GUIDs for IExplorerPaneVisibility, added some missing SID_ guids.
**tbShellLib (v1.2.7):** Added IMessageFilter. **NOTE: tbShellLibImpl IS NOW WORKING!** I hadn't realized the old VSCode plugin was continually refusing to save settings, thus ignoring the setting to disable the autoprettifying that didn't understand interfaces and thus ran together the declares, making them invalid. This has been fixed in 1.2.7.

**Update (v3.9.70):** Reworked APIs to be more consistent when there's A/W versions. For most of these APIs, tbShellLib offers 3 versions: An explicit A version, an explicit W version, and an undecorated version that uses `DeclareWide` and `String` that's an alias for the W version. Some of the more advanced/newer APIs don't have the ANSI version declared. For APIs from oleexp/olelib without A/W but accepting strings, they've been left as `LongPtr`, but new ones added will use String. Also continued to add new APIs.

**Update (v3.8.66):**

- Added IActiveScript and all related ActiveX Script Host / Engine interfaces

- Added IDispatchEx interface and related interfaces IDispError, IVariantChangeType, IProvideRuntimeContext, IObjectIdentity, and ICanHandleException

- Added IFileSearchBand, coclass FileSearchBand

- Corrected some Direct3D type names that got caught up in an autoreplace unintentionally.

- Misc bug fixes (Long->LongPtr, APIs pointing to wrong A/W version, missing A/W versions)

- Continued expanding API coverage.

**Update (v3.7.62):** Added all remaining missing oleexp interfaces simply for completeness and not needing to qualify 'contains everything in oleexp'. IHostDialog/coclass HostDialog seemed like a major omission from those legacy interfaces so added it. Continued to substantially expand API coverage.

**Update (v3.6.56):** Numerous bug fixes to IPinnedList[2,3], including their names: IPinnedListVista->IPinnedList, IPinnedList->IPinnedList2, IPinnedList10->IPinnedList3, to be more consistent with all other sources. Please do not abuse these interfaces: Never pin without permission. Added IWinEventHandler, IFolderBandPriv, and IAccessibleObject; added coclass TaskBand, and added numerous missing IIDs.

**Update (v3.6.54):** Some items were Private that should have been Public; put SW_Flags back to SHOWWINDOW now that bug is resolved for compatibility purposes (SHOWWINDOW is in oleexp). To use this, twinBASIC Beta 269 or newer is needed. Misc bug fixes.

**Update (v3.6.52):**

- By popular request to expand the API coverage, tbShellLib now has had tbComCtlLib merged into it. You can exclude these definitions with the TB_COMCTL_LIB_DEFINED compiler constant. 

- Substantially expanded general API coverage.

- Misc bugfixes including renaming SHOWWINDOW enum to SW_Flags to work around a tB bug. 

**Update (v3.5.48):**

- Added accessibility UI Automation interfaces and APIs. 

- --NOTE: This API had a number of *very* generically named enums, like FillMode and ToggleState; these have been prefixed with Uia_ to avoid conflicts. In most cases, the actual members were left   alone, with the exception of LiveSetting (renamed Uia_LiveSetting), which had Off, Polite, and Assertive; these have been prefixed with Uia_ as well.
  
- --NOTE: IUIAutomation, IUIAutomationProxyFactoryMapping, IUIAutomationAndCondition and IUIAutomationOrCondition have members that use a SAFEARRAY of IUIAutomationCondition... MKTYPLIB does not support this so these return a pointer you'll need to dereference.

- The package now includes a common helper function for interfaces: SwapVTableEntry, updated for use in both 32bit and 64bit mode.

- Added misc interfaces ICurrentWorkingDirectory, IPropertyKeyStore, ISortColumnArray, and IBannerNotificationHandler

- Added IHandlerInfo2, IDeskBar, IDeskBarClient amd IShellFolderBand

- Began expanding general API coverage

**Update (v3.4.46, 09 Mar 2023):** Added all GDIPlus APIs and all Common Dialog APIs.

**Update (v3.3.41):** Bug fix: IExplorerBrowserEvents::NavigationFailed was misspelled.

**Update (v3.3.40):**
- Inexplicably, the IDeskBand, IDockingWindow, IDockingWindowFrame, and IDockingWindowSite interfaces were missing.

- Added ITrayBand, IDeskBand2, IDeskBandInfo, IBandHost, and IBandSite interfaces, IMenuBand, and coclasses TrayDeskBand, TrayBandSiteServices, and AddressBand.

- Added IRegTreeItem interface

- Added IPrintDialogCallback/IPrintDialogServices interfaces.

- Bug fix: Certain DirectWrite interface members had ByRef Long for strings where they should have had ByVal.

- Bug fix: SHELLSTATE had an extra member on the end (shouldn't have impacted use, but if MS changed the API to look for an exact size it would be an issue).

- Bug fix: Attempted to correct INameSpaceTreeControlEvents context menu crashing.

- Bug fix: INameSpaceTreeCustomDraw::ItemPrePaint was missing members.


**Update (v3.2.30):** Several Speech API interfaces were missing. Also, began using BOOL type as as enum with CFALSE (0) and CTRUE (1) members. I'll be slowly working on changing all the Long items that are actually BOOL to this over the coming months.

**Update (v3.2.24):** Numerous bugfixes to Speech API interfaces.

**Update (v3.2.22):** Missed some WebView2 interfaces that should have LongPtr instead of String; changed all String args to LongPtr just to be safe.

**Update (v3.2.20):** Bug fix: [out] LPWSTR* and [in] LPWSTR for Implements interfaces in WebView2 args changed to LongPtr. IEnumVARIANT was missed; added. 

**tbShellLibImpl (v1.2.6):** Also was missing `Implements` version of IEnumVARIANT.


**Update (v3.2.16):** Added WebView2 (EXPERIMENTAL). Added IObjectProvider, IEnumObjects, and IIOCancelInformation interfaces.

**Update (v3.1.14, 20 Feb 2023):** Added Microsoft Speech APIs v5.4. Added IHttpNegotiate3.

**Update (v3.0.13, 17 Feb 2023):**
- Added missing PROPSHEETHEADER and PROPSHEETHEADER_V2 types and PropSheet/PropSheetW APIs. Also corrected wrong values for PSN_TRANSLATEACCELERATOR/PSN_QUERYINITIALFOCUS.

- Began adding back in some Optionals in DirectX interfaces which weren't supported by MKTYPLIB so weren't in oleexp, where the tB code was generated from.

- (Bug fix) StringFromGUID2 now uses a Long instead of LPWSTR since the latter was not working.

- (Bug fix) D3D11CreateDevice and D3D11CreateDeviceAndSwapChain were declared incorrectly for 64bit compatibility (Softare param should be LongPtr).

**Update (v3.0.10, 16 Feb 2023):** Added all missing Direct2D interfaces/types/enums and corrected bugs in slDirectX.

**Update (v2.9.90):** EXPERIMENTAL: Added Direct3D 11 and 12.

**Update (v2.9.85):** 

- Bug fix: ITypeInfo::AddressOfMember returned Long instead of LongPtr ([#11](https://github.com/fafalone/tbShellLib/issues/11)); ICreateTypeLib2 incorrectly extended IUnknown instead of ICreateTypeLib, and other misc bugfixes.

- Added objidl.idl interfaces IAdviseSink2, IClientSecurity, IServerSecurity, IMallocSpy, IClassActivator, IProgressNotify, IStdMarshalInfo, IExternalConnection and IThumbnailExtractor (w/coclass ThumbnailFCNHandler).

- Added undocmented hardware enum interfaces/coclasses.

**Update (v2.9.81):** Bug fix: ITypeLib::GetTypeInfoCount and several others never had `[ PreserveSig ]` restored after support was added.

**Update (v2.9.80):** Substantially expanded Media Foundation set, also now includes all related GUIDs defined in mfidl.idl. Fixed incorrect IID for ITypeInfo/IID_ITypeInfo. 

**Update (v2.8.76):** Added basic Media Foundation interfaces from oleexp that were missing up until now. **(v2.8.78):** Fixed missing PtrSafe attributes and SwapVTable type errors.

**Update (v2.8.75):** Added DXGI and DirectComposition interfaces (experimental).

**Update (v2.7.70):** Shell automation intefaces using VARIANT_BOOL have been changed to Boolean to be more correct than Integer (the underlying typedef is `short`, which is why is was Integer at first).

**Update (v2.7.66):**

- HIGHLY EXPERIMENTAL: Added DirectWrite and Direct2D interfaces via merging d2dvb.tlb/dwvb.tlb by [@Thetrik](https://github.com/thetrik) with oleexp, then copying out of tB's typelib browser. I've done an initial review to find pointer types, but may have missed some, and the defs are extremely VB-hostile and even more MKTYPLIB hostile so there may be function prototype issues. These are all in slDirectX.twin if you wanted to remove it from a build.

- Added Windowless RichEdit interfaces (ITextServices[2], ITextHost[2], IRicheditUiaOverrides)

- Bug fix: CreateTypeLib definition incorrect ([#8](https://github.com/fafalone/tbShellLib/issues/8))

- (tbShellLibImpl) Updated to v1.1.4- added `Implements` compatible versions of ITextHost[2]. WARNING: The signatures are incorrect as `[ PreserveSig ]` is not optional. You will need to swap the vtable entries to a correct prototype. These are provided merely to get around the invalid signature compiler error.

**Update (v2.6.64):** IWebBrowserApp managed to escape all the replacements I ran to add `[ OleAutomation(False) ]`

**Update (tbShellLibImpl v1.0.3):** Updated internal tbShellLib reference.

**Update (v2.6.62):** Corrected remaining hex literals that would be interpreted incorrectly.


**Update (v2.6.60):**

- **IMPORTANT:** tbShellLib now requires [twinBASIC Beta 239 or newer](https://github.com/twinbasic/twinbasic/releases). This is due to the requirement to use the new `[ OleAutomation(False) ]` attribute in order for interfaces to be used in compiled Active-X controls. All tbShellLib interfaces have been marked this way. This should not impact regular usage or UserControl usage; if it does, please create an issue.

- Completed Text Object Model interfaces as of Win10 (TOM.h).

- Added interfaces IObjectWithAppUserModelID, IObjectWithProgID, IObjectWithCancelEvent, IObjectWithSelection, and IObjectWithBackReferences. 

- Added interface IRemoteComputer

- Added interface IUpdateIDList

- Added interfaces IAccessibilityDockingService and IAccessibilityDockingServiceCallback with coclass AccessibilityDockingService

- Bug fix: [#7](https://github.com/fafalone/tbShellLib/issues/7) FILE_ATTRIBUTE_PINNED incorrectly defined


**Update (v2.5.56):**

- Added Sync Manager interfaces and coclasses (SyncMgr.h), including undocumented ITransferConfirmation/coclass TransferConfirmationUI.

- Added interfaces IPersistSerializedPropStorage, IPersistSerializedPropStorage2, and IPropertySystemChangeNotify

- Added missing propsys coclasses CLSID_InMemoryPropertyStore, CLSID_InMemoryPropertyStoreMarshalByValue, CLSID_PropertySystem

- Added IListViewVista interface (Vista-only version of IListView)

- Added IPinnedList with variants IPinnedListVista (Windows Vista) and IPinnedList10 (Windows 10 build 1809 and newer). Also added IStartMenuPin, ITrayNotify and INotificationCB. These are undocumented taskbar interfaces for programmatically pinning items to the start menu and taskbar. Added TaskbandPin, TrayNotify, and StartMenuPin coclasses (the last one is officially documented for the IStartMenuPinnedList interface with remove pin only, but it implements the undocumented pinning interfaces too and those have been added to the supported list). 

- Bug fix: Numerous enum values defined incorrectly as &H8000, causing sign issues in bitwise operations and downstream issues from that,

- --

Update (tbShellLibImpl v1.0.2): CRITICAL BUG FIX: IFolderView was missing GetDefaultSpacing, breaking any use of it and IFolderView2.

Update (v2.4.49): IShellView::TranslateAccelerator was incorrectly named IShellView::TranslateAcceleratorSB.

**Update (v2.4.48, 26 Jan 2023):** 

- CRITICAL BUG FIX: IFolderView was missing GetDefaultSpacing, breaking any use of it and IFolderView2.

- Bug fix: IsEqualIID API declare was not marked PtrSafe.

- IServiceProvider did not use PreserveSig in the original oleexp, so that has been changed to match here, for use with Implements.

- Added IShellUIHelper[2,3,4,5,6,7,8,9], IShellFavoritesNameSpace, IShellNameSpace, IScriptErrorList and related coclasses.

- Added IDesktopWallpaper with coclass DesktopWallpaper

- Added IAppVisibility and IAppVisibilityEvents

- Added coclass AppStartupLink

- Added IApplicationActivationManager with coclass ApplicationActivationManager

- Added IContactManagerInterop, IAppActivationUIInfo, IHandlerActivationHost, IHandlerInfo, ILaunchSourceAppUserModelId, ILaunchTargetViewSizePreference, ILaunchSourceViewSizePreference, ILaunchTargetMonitor, IApplicationDesignModeSettings, IApplicationDesignModeSettings2, IExecuteCommandApplicationHostEnvironment, IPackageDebugSettings, IPackageDebugSettings2, IPackageExecutionStateChangeNotification, IDataObjectProvider, IDataTransferManagerInterop.
- Added coclasses for above: PackageDebugSettings, SuspensionDependencyManager, ApplicationDesignModeSettings


**tbShellLibImpl (v1.0)**: tbShellLib for Implements initial release. This does not cover all of oleexpimp.tlb because there's no need for an out only vs in, out distinction which many had as the only difference.

**Update (v2.3.44):** ICategoryProvider and ICategorizer had BSTR instead of LPWSTR (LongPtr) arguments.

**Update (v2.3.40):** Fixes for SHGetPathFromIDList[W] and IVirtualDesktopManager::IsWindowOnCurrentVirtualDesktop.

**Update (v2.3.38, 17 Dec 2022):** ICategorizer::GetCategory had apidl argument incorrectly defined as ByVal.

**Update (v2.3.35):** IShellIconOverlay had incorrect pIndex params in both methods. This didn't effect 32bit projects as pointers were the same size as the index. 

**Update (v2.3.32):** Fixed GWL_* duplicate error and LARGE_INTEGER restored to hipart/lowpart for compatibility; ULARGE_INTEGER still uses quadpart if desired.

**Update (v2.3.30):** Fixed CM_COLUMNINFO bug since it was causing SetColumnInfo to trigger an automation error.

**Update (v2.3.26):** Minor bug fixes.

**Update (v2.2.24):** Added IWebBrowser2 interface I thought was already there.

**Update (v2.1.24):** twinBASIC now supports in-project `CoClass` syntax! All coclasses from oleexp have been added (I think, if you find one missing please create an issue), and can once again be used with the New keyword. The prior sCLSID constants have been left in. Also greatly expanded the API declare coverage to match what was in oleexp, though a few DLLs are still pending. Finally, tbShellLib now declares an compiler constant, `TB_SHELLLIB_DEFINED`, to help avoid conflicts with other projects (chiefly, my upcoming Common Controls 64-bit compatible library). *tbShellLib now requires twinBASIC Beta 167 or newer*.

**Major Update (v2.0.20):**  The project has reached it's initial goal of implementing all but the most obsolete oleexp.tlb interfaces. In addition, with similar exception of a small set of highly obsolete items, the API coverage is now available. Note that this was subject to extensive cleanup; native-language declares can't use the last param as retval on APIs, so all of those were converted, and TLB APIs pass Strings as BSTR, while native language passes ANSI strings, so there's currently a mix of either using LongPtr or tB's DeclareWide for BSTR/LPWSTR support (if it says String you can use a String without StrPtr). 

Update (v1.9.17): Extensive new interface additions; all remaining oleexp additions have been added including WIC and NetCon, and the majority of remaining original olelib interfaces have been added as well. 

Update (v1.2.10): twinBASIC now supports [ PreserveSig ] as an attribute to have HRESULT values as a function return instead of only available via Err.LastHResult; tbShellLib now has this implemented wherever it is in oleexp. Like in VB, this means they're not Implements compatible, and at some point in the next few weeks, there will also be a tbShellLibImpl as a counterpart to oleexpimp.tlb. This update also adds all DirectShow interfaces (and mDirectShow.bas), most remaining oleexp interfaces, and several additional olelib interfaces.

Update (v1.1.8): Added class factory/typelib interfaces from olelib plus oleexp extensions; added manipulation.idl stuff (internial scrolling), and a few misc others.

Update (v1.1.6): Added a small number of interfaces I shouldn't have left out of the first major release... IShellExtInit, IShellExtPropPage (and related structs/apis), IQueryAssociations, IItemNameLimits, IObjectWithSite, a few others. 

Initial release: v1.0.1: 26 Sept 2022