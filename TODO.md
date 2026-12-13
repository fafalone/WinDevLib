Known omissions where a priority update neccessitated not finishing 
before release, or waiting on feature support:


- **AUDIT STATUS**\
WinDevLib is currently in the process of having AI do a full bugs audit
file by file, this lists all files and whether it has been audited yet:
```
wdAccessible.twin - COMPLETE
wdActiveIMM.twin - COMPLETE
wdAD.twin - COMPLETE
wdAMSI.twin - COMPLETE
wdAPI.twin - COMPLETE
wdAPIBio.twin - COMPLETE
wdAPIBluetooth.twin - COMPLETE
wdAPICld.twin - COMPLETE
wdAPIComCtl.twin - COMPLETE (pass 2)
wdAPICrypto.twin - COMPLETE
wdAPIDbgHlp.twin - COMPLETE
wdAPIFlt.twin - COMPLETE
wdAPIHID.twin - COMPLETE
wdAPIInterlocked.twin - COMPLETE
wdAPIKS.twin - COMPLETE
wdAPINTKernel.twin - COMPLETE
wdAPISdkddkver.twin - COMPLETE
wdAPISL.twin - COMPLETE
wdAPIWFP.twin - COMPLETE
wdAPIWIM.twin - COMPLETE
wdAPIWLAN.twin - COMPLETE
wdAppModel.twin - COMPLETE
wdAppX.twin - COMPLETE
wdBITS.twin - COMPLETE
wdCodecAPI.twin - COMPLETE
wdCOM.twin - COMPLETE
wdCoreAudio.twin - COMPLETE
wdCredProv.twin - COMPLETE
wdD3D.twin - COMPLETE
wdD3D10.twin - COMPLETE
wdD3D12Video.twin - COMPLETE
wdD3D8.twin - COMPLETE
wdD3D9.twin - COMPLETE
wdDefs.twin - COMPLETE
wdDeprecated.twin - COMPLETE
wdDevices.twin - COMPLETE
wdDirectDraw.twin - COMPLETE
wdDirectInput.twin - COMPLETE
wdDirectManip.twin - COMPLETE
wdDirectML.twin - COMPLETE
wdDirectPlay.twin - COMPLETE
wdDirectShow.twin - COMPLETE
wdDirectX.twin - COMPLETE
wdDiskQuota.twin - COMPLETE
wdDMusic.twin - COMPLETE
wdDragDropConst.twin - COMPLETE
wdDShowBDA.twin - COMPLETE
wdDSound.twin - COMPLETE
wdDStorage.twin - COMPLETE
wdDXVA.twin - COMPLETE
wdETW.twin - COMPLETE
wdExplorer.twin - COMPLETE
wdFileHist.twin - COMPLETE
wdGDIP.twin - COMPLETE
wdGL.twin - COMPLETE
wdGP.twin - COMPLETE
wdHelpers.twin - COMPLETE
wdICM.twin - COMPLETE
wdIID.twin - COMPLETE
wdIMAPI.twin - COMPLETE
wdImgUtil.twin - COMPLETE
wdInternet.twin - COMPLETE
wdInterop.twin - COMPLETE
wdIOCTL.twin - COMPLETE
wdLegacy.twin - COMPLETE
wdManipulations.twin - COMPLETE
wdMF.twin - COMPLETE
wdMIME.twin - COMPLETE
wdMSIME.twin - COMPLETE
wdNetcon.twin - COMPLETE
wdOLE.twin - COMPLETE
wdOPC.twin - COMPLETE
wdPhotoAcq.twin - COMPLETE
wdPKEY.twin - COMPLETE
wdPrintNotify.twin - COMPLETE
wdRadio.twin - COMPLETE
wdRTWorkQ.twin - COMPLETE
wdScript.twin - COMPLETE
wdSearch.twin - COMPLETE
wdSecurity.twin - COMPLETE
wdSensors.twin - COMPLETE
wdShellCore.twin - COMPLETE (pass 2)
wdShellObj.twin - COMPLETE
wdShellUndoc.twin - COMPLETE
wdSpeech.twin - COMPLETE
wdSpellCheck.twin - COMPLETE
wdSQL.twin - COMPLETE
wdStaticWrappers.twin - COMPLETE
wdSyncMgr.twin - COMPLETE
wdTablet.twin - COMPLETE
wdTaskScheduler.twin - COMPLETE
wdTelephony.twin - COMPLETE
wdTransactions.twin - COMPLETE
wdTypedef.twin - COMPLETE
wdTypelib.twin - COMPLETE
wdUIAnimation.twin - COMPLETE
wdUIRibbon.twin - COMPLETE
wdUPNP.twin - COMPLETE
wdVDS.twin - COMPLETE
wdVFW.twin - COMPLETE
wdWBEM.twin - COMPLETE
wdWCN.twin - COMPLETE
wdWebservices.twin
wdWebView2.twin - COMPLETE
wdWIC.twin - COMPLETE
wdWinML.twin - COMPLETE
wdWinRTBase.twin - COMPLETE
wdWMDM.twin - COMPLETE
wdWPC.twin - COMPLETE
wdWSC.twin - COMPLETE
wdWsMan.twin - COMPLETE
wdWTS.twin - COMPLETE
wdXACT.twin - COMPLETE
wdXAudio.twin - COMPLETE
wdXML.twin - COMPLETE
wdXPS.twin - COMPLETE
```

- as soon as derived interface dupe method name bug fixed, search wdDirectX for 5( 6( etc

- missing content from wdInternet and wdAPICrypto audit; Long for BOOL and missing content from wdSearch etc audit

- non-error tasks in audit review for wdAPI

- PssNt* apis from ntpsapi

- The driver command-access map macros (L4497–4718): BEGIN_WPD_COMMAND_ACCESS_MAP, END_WPD_COMMAND_ACCESS_MAP, WPD_COMMAND_ACCESS_ENTRY, WPD_COMMAND_ACCESS_PROPERTY_ENTRY, DECLARE_WPD_STANDARD_COMMAND_ACCESS_ENTRIES, DECLARE_IS_COMMAND_IN_WPD_COMMAND_ACCESS_MAP, IS_COMMAND_IN_WPD_COMMAND_ACCESS_MAP, DECLARE_VERIFY_WPD_COMMAND_ACCESS and VERIFY_WPD_COMMAND_ACCESS. They build static C++ tables and inline functions.

- GLUnurbsObj and other alias-of-alias restoration

- comsvcs.h

- dshow macros from audit report

- update webauthn

- investigate calling convention where missing in audit report

- add latest d3d12 agility sdk content  wdD3D_missing.txt

' EUS FOR EVENT_TRACE

- fusion.h/.idl - some content already in from winsxs.h

- ALIASFIX replace when bug fixed
 

- vswriter.h

- MrmResourceIndexer.h
 -      interactioncontext.h
 - gamingtcui.h
 
 - Fix pTimeBase optional byref longlong when passing nullptr allowed
 
- POWER_INFORMATION_INTERNAL_*

- rtmv2.h -- check RTM_ macro implementations, unimplemented macros
 

- dsparse.h, ntdsapi.h, dsrole.h, dsquery.h
 
- CDecl check: WTSEnableChildSessions, WTSIsChildSessionsEnabled and WTSGetChildSessionId
   (headers omit WINAPI or similar, but almost certainly an error like 99% of these)

- finish winsplp.h

- msi.h

- webservices.h

- mdmlocalmanagement

-   ws2tcpip mstcipip.h inlined funcs;

- When Implements for [PreserveSig] is supported, uncomment attr on IAdviseSink[2,Ex], IDWriteFontDownloadListener

- When ByVal for SAFEARRAY is supported, change wdAccessible, wdTabet and wdTaskScheduler types (search "* As ") 

- IN6_IS_ADDR_ inlined funcs in ws2ipdef.h

- Change SHCOLUMN* wsz arguments to Integer when Integer()<->String is fixed.

- Updated Interlocked with missing content from audit (note: InterlockedExchangeAdd16, InterlockedCompareExchange8 likely outside scope)

- Non-inlined d3dx math APIs

- Check SymGetSetHomeDirectory SymSrvGetFileIndexInfo
- d3d8 flag args

- Verify dinput static lib replacements

- copy  new NT APIs to tbKMode.

- Variant/PROPVARIANT overloads / As Any to overload, pending tB bug fix

- Finish D2D1 helper class pending overload class bug fix
 
- ntlsa delegates

- delegates for SUPPORT_FUNCTIONS_50/60

- BUG FIX PENDING: Overloaded interface vtable order vs source, reverse after patch:
IDCompositionVisual, IDCompositionVisual3, IDCompositionGaussianBlurEffect, IDCompositionBrightnessEffect, 
IDCompositionColorMatrixEffect, IDCompositionShadowEffect, IDCompositionHueRotationEffect, IDCompositionSaturationEffect,
IDCompositionLinearTransferEffect, IDCompositionTableTransferEffect, IDCompositionArithmeticCompositeEffect,
IDCompositionAffineTransform2DEffect, IDCompositionTranslateTransform, IDCompositionScaleTransform, IDCompositionRotateTransform,
IDCompositionSkewTransform, IDCompositionMatrixTransform, IDCompositionEffectGroup, IDCompositionTranslateTransform3D,
IDCompositionScaleTransform3D, IDCompositionRotateTransform3D, IDCompositionMatrixTransform3D, IDCompositionRectangleClip,
IDCompositionDynamicTexture
ID2D1SvgStrokeDashArray, IDWriteGdiInterop1, IDWriteFontFace4, IDWriteFactory4, IDWriteFontSet1
Note: ID2D1SvgElement overloads currently left tagged because tB cannot disambiguate 2 of them. 

- Implements/PreserveSig support IMFTimedTextNotify,IMFMediaSourceExtensionNotify,IMFBufferListNotify,IMFBufferListNotify
IMFMediaEngineNeedKeyNotify,IMFMediaEngineEMENotify,IMFMediaKeySessionNotify2


- Dispinterfaces pending support:
    DWebBrowserEvents[2], DShellNameSpaceEvents DShellWindowsEvents
    _ISpeechRecoContextEvents, _ISpeechVoiceEvents
dispinterface XMLDOMDocumentEvents 



- POLID_ guids only partially complete

- winbio_adapter.h
 
- vfw.h/vfsmsg/vfwext (AVIFil32 done; other sections under consideration)
  
- SQLoledb/oledb.h/.idl

- test IsVariantString / IsPropVariantString

- Tablet interfaces (waiting on dispinterface support)

- ndfapi.h

- When enum descriptions supported, convert NErr_ netapi32 error values to enum for APIs

- NT reg VR differencing

- bluetooth btdef.h macros

- Convert additional static lib stuff to Emit()

- Put   delegates back
 

- Macros\
 
- advpub.h

- d3d9xmath.h; D3DX10 (base D3D10 covered; X is from the DX SDK, not Windows Platform SDK). D3DX11 already done. No 12.

- ID3D12GraphicsCommandList::OMSetBlendFactor, ID3D11DeviceContext::OMSetBlendState, ID3D11DeviceContext1::ClearView,
 ID3D12GraphicsCommandList::::ClearUnorderedAccessViewUint, ID3D12GraphicsCommandList::::ClearUnorderedAccessViewFloat
   et al adjust when tB has syntax support for [in] type t[x] syntax.

- d3d compiler functions that mix ansi and unicode will need per-argument attributes when they become available   

- Create coverage list by header. (WORK IN PROGRESS: So long as this list is in todo.md it's incomplete--numerous other headers are covered.)
Excluded from completed %:
    - Definitions unsupported by the tB language with no reasonable substitute.
    - Definitions disabled by conditional compilation with version flags for XP and earlier, non-Windows platforms, or kernel mode only.
Basic Coverage: excludes macros, callbacks->delegates, ANSI APIs (though most are covered), and other headers from #include statements.\
Anything else missing is a bug and a report should be filed
Verified 100% basic coverage (for SDK 10.0.22621.0 minimum, most for 10.0.26100.0);  
    winuser.h,UtilApiSet.h,processtopologyapi.h,msdelta.h,handleapi.h,cfgmgr32.h,ole2.h,avrt.h,KnownFolders.h,keycredmgr.h,mcx.h,windef.h,winver.h,dlgs.h,
    realtimeapiset.h,msime.h,msimeapi.h,ws2atm.h,ws2ipdef.h,ws2tcpip.h,ws2bth.h,VersionHelpers.h,minwinbase.h,wsman.h,wcmapi.h,nb30.h,GPEdit.h,InputPanelConfiguration.h,commoncontrols.h,commoncontrols.idl,
    WinEFS.h,winstring.h,qos2.h,traffic.h,qosobjs.h,qos.h,qossp.h,bluetoothleapis.h,bluetoothapis.h,bthsdpdef.h,fhcfg.h,fhsvcctl.h,fhstatus.h,fherrors.h,
    fwpmu.h,ipsectypes.h,iketypes.h,fdi_fcitypes.h,fdi.h,fci.h,namespaceapi.h,physicalmonitorenumerationapi.h,highlevelmonitorconfigurationapi.h,combaseapi.h,
    lowlevelmonitorconfigurationapi.h,wmistr.h,evntcons.h,wincodec.h,wincodec.idl,wincodecsdk.h,wincodecsdk.idl,WinML.h,sysinfoapi.h,cderr.h,commctrl.h,
    ShellScalingApi.h,imagehlp.h,dbghelp.h,interlockedapi.h,upnp.h,upnp.idl,upnphost.h,upnphost.idl,RTWorkQ.h,wlanapi.h,magnification.h,threadpoolapiset.h,
    cfapi.h,amsi.h,tokenbinding.h,WcnApi.h,WcnTypes.h,WcnDevice.h,WcnFunctionDiscoveryKeys.h,lmserver.h,cimfs.h,icmpapi.h,LMJoin.h,LMMsg.h,LMShare.h,
    ObjSel.h,DSClient.h,security.h,minschannel.h,sspi.h,issper16.h,credssp.h,vbinterf.h,vdserr.h,vdscmprv.idl,vsprvcm.idl,vdshwprv.idl,vdscmmn.idl,
    vdslun.idl,vdssp.idl,vdshp.idl,vdsvd.idl,vds.idl,vdshpcm.idl,vds.h,vdshwprv.h,vdslun.h,vdssys.h,directml.h,restartmanager.h,dde.h,ddeml.h,zmouse.h,
    winbio_err.h,winbio_ioctl.h,winbio_types.h,winbio.h,winsvc.h,mssign.h,shellapi.h,bits.idl,bits1_5.idl,bits2_0.idl,bits2_5.idl,bits3_0.idl,bits4_0.idl,
    bits5_0.h,bits10_1.h,bits10_2.h,bits10_3.h,bitscfg.h,qmgr.h,bits2_0.h,bits2_5.h,bits3_0.h,bits4_0.h,bits5_0.idl,bits10_1.idl,bits10_2.idl,bits10_3.idl,
    bitscfg.h,qmgr.h,bitsmsg.h,dwrite.h,dwrite_1.h,dwrite_2.h,dwrite_3.h,shdeprecated.h,UserEnv.h,mscat.h,processenv.h,netioapi.h,iwscapi.h,wscapi.h,http.h,
    WebEvnts.idl,WebEvnts.h,propkey.h,propkeydef.h,winsafer.h,powerbase.h,powersetting.h,powrprof.h,synchapi.h,dpa_dsa.h,DocumentTarget.idl,DocumentTarget.h,
    propsys.h,SrRestorePtApi.h,compressapi.h,wincrypt.h,dpapi.h,mssip.h,memoryapi.h,wintrust.h,bcrypt.h,ncrypt.h,ncryptprotect.h,mobsync.h,ProcessSnapshot.h,
    wincred.h,winhttp.h,websocket.h,photoacquire.h,oleacc.h,sddl.h,securitybaseapi.h,dssec.h,oleauto.h,olectl.h,newdev.h,processthreadsapi.h,virtdisk.h,
    cryptuiapi.h,limits.h,evntrace.h,evntprov.h,relogger.h,relogger.idl,WinNls.h,WinNls32.h,ktmtypes.h,ktmw32.h,fileapi.h,AccCtrl.h,AclAPI.h,dbt.h,TlHelp32.h,winnetwk.h,
    enclaveapi.h,wincon.h,wincontypes.h,consoleapi.h,consoleapi2.h,consoleapi3.h,winreg.h,lsalookup.h,adtgen.h,authz.h,cfg.h,sfc.h,secext.h,AudioAPOTypes.h,
    audioclient.h,audioclient.idl,audioclientactivationparams.h,audioendpoints.h,audioendpoints.idl,audioenginebaseapo.h,audioenginebaseapo.idl,
    audioengineendpoint.h,audioengineendpoint.idl,audiomediatype.h,audiomediatype.idl,audiostatemonitorapi.h,audiopolicy.h,audiopolicy.idl,audiosessiontypes.h,
    devicetopology.h,devicetopology.idl,endpointvolume.h,mmdeviceapi.h,spatialaudioclient.h,spatialaudiohrtf.h,spatialaudiometadata.h,l2cmn.h,wlantypes.h,
    ndis\ObjectHeader.h,eaptypes.h,gdiplusflat.h,GdiplusImaging.h,imapi.h,manipulations.h,manipulations.idl,propsys.h,propsys.idl,spellcheck.h,spellcheck.idl,spellcheckprovider.h,
    spellcheckprovider.idl,structuredquerycondition.h,structuredquerycondition.idl,threadpoollegacyapiset.h,thumbcache.h,thumbcache.idl,thumbnailstreamcache.h,
    thumbnailstreamcache.idl,timezoneapi.h,TOM.h,tdh.h,winres.h,UIRibbon.h,UIRibbon.idl,UIRibbonKeydef.h,UIRibbonPropertyHelpers.h,UIAutomationClient.h,
    UIAutomationClient.idl,UIAutomationCore.h,UIAutomationCore.idl,UIAnimation.h,UIAnimation.idl,shtypes.h,shtypes.idl,TextServ.h,servprov.h,ServProv.Idl,
    shappmgr.h,shappmgr.idl,shobjidl.h,ShObjIdl.idl,shlobj.h*,richedit.h,richole.h,shimgdata.h,uxtheme.h,mmsystem.h,mmsyscom.h,mciapi.h,mmiscapi.h,mmiscapi2.h,playsoundapi.h,
    mmeapi.h,timeapi.h,joystickapi.h,commdlg.h,cderr.h,prsht.h,prsht.idl,comctrl.h,ShlObj_core.h,ShObjidl_core.h,ShObjidl_core.idl,credentialprovider.h,
    credentialprovider.idl,aclui.h,RadioMgr.h,RadioMgr.idl,PortableDevice.h,PortableDeviceAPI.h,PortableDeviceAPI.idl,portabledeviceclassextension.h,
    portabledeviceclassextension.idl,portabledevicetypes.h,portabledevicetypes.idl,dsound.h,WinDNS.h,dstorage.h,dstorageerr.h,wininet.h,propapi.h,psapi.h,
    propidl.h,propidl.idl,propidlbase.h,propidlbase.idl,propsys.idl,propsys.h,propvarutil.h,Xinput.h,winperf.h,perflib.h,spapidef.h,devpropdef.h,devpkey.h,
    devguid.h,setupapi.h,prnasnot.h,winspool.h,libloaderapi.h,libloaderapi2.h,ioapiset.h,wingdi.h,coml2api.h,evr9.h,dxgi.h,dxgi.idl,dxgi1_2.h,dxgi1_2.idl,
    dxgi1_3.h,dxgi1_3.idl,dxgi1_4.h,dxgi1_4.idl,dxgi1_5.h,dxgi1_5.idl,dxgi1_6.h,dxgi1_6.idl,dxgi1_7.h,dxgi1_7.idl,DXGI_Messages.h,dxgitype.h,dxgitype.idl,dxgicommon.h,dxgicommon.idl,dxgidebug.h,
    ntlsa.h,vsstyle.h,vssym32.h,usp10.h,xapo.h,xapofx.h,xaudio2.h,xaudio2fx.h,x3daudio.h,hrtfapoapi.h,WpdShellExtension.h,WpdMtpExtensions.h,evr.h,evr.idl,d3d11.h,d3d11.idl,
    d3d11_2.h,d3d11_2.idl,d3d11_3.h,d3d11_3.idl,d3d11_4.h,d3d11_4.idl,d3d11on12.h,d3d11on12.idl,d3d11sdklayers.h,d3d11sdklayers.idl,d3d11shadertracing.h,d3d11shader.h,d2d1.h,d2d1_1.h,d2d1_2.h,d2d1_3.h,d2d1effectauthor.h,d2d1effectauthor_1.h,d2d1effects.h,d2dbasetypes.h,
    d2d1effects_1.h,d2d1effects_2.h,d2d1svg.h,d3dcommon.h,d3dcommon.idl,d3d10.h,d3d10.idl,d3d10misc.h,d3d10shader.h,d3d10effects.h,
    d2derr.h,d3d10sdklayers.h,d3d10sdklayers.idl,d3d10_1shader.h,d3d10_1.h,d3d10_1.idl,d3dcsx.h,presentation.idl,presentationtypes.h,presentationtypes.idl,wldp.h,webauthn.h,webauthnplugin.h,
    ActivityCoordinator.h,ActivityCoordinatorTypes.h,ActivScp.h,ActivScp.idl,atacct.h,lm.h,lmcons.h,lmaccess.h,lmalert.h,lmapibuf.h,lmat.h,lmaudit.h,lmconfig.h,
    lmerrlog.h,lmjoin.h,lmmsg.h,lmremutl.h,lmrepl.h,lmserver.h,lmshare.h,lmsname.h,lmstats.h,lmsvc.h,lmuse.h,lmuseflg.h,lmwksta.h,lmerr.h,lmdfs.h,poclass.h,
    datetimeapi.h,ElsCore.h,ElsSrvc.h,Gb18030.h,stringsetapi.h,ime.h,imm.h,tcpestats.h,tcpmib.h,mprapidef.h,ipifcons.h,ifdef.h,nldef.h,ipmib.h,iprtrmib.h,
    ipexport.h,iptypes.h,iphlpapi.h,winsmcrd.h,SCardErr.h,winscard.h,schannel.h,axcore.idl,devenum.idl,axextendedenums.h,mediaerr.h,dxva.h,dxva9typ.h,dxva2api.h,
    dxva2api.idl,dxvahd.h,dxvahd.idl,dxva2trace.h,dxva2SWDev.h,icodecapi.h,wmcontainer.h,medparam.h,medparam.idl,mediaobj.h,mediaobj.idl,dmoreg.h,ksopmapi.h,opmapi.h,opmapi.idl,
    d3dx9core.h,d3d9x.h,d3dx9anim.h,d3d9xshader.h,d3d9xtex.h,d3dx9xof.h,d3dx9mesh.h,d3dx9shape.h,d3dx11core.h,d3dx11tex.h,d3dx11async.h,d3d12compatibility.h,d3d12compatibility.idl,
    d3d12shader.h,d3d12video.h,d3d12video.idl,d3d12.h,d3d12.idl,D3D12MarkerApiEnums.idl,d3d12compiler.h,d3d12compiler.idl,
    fltUserStructures.h,fltUser.h,SpOrder.h,Filter.h,Filterr.h,NTQuery.h,apiquery2.h,appnotify.h,DeleteBrowsingHistory.h,DeleteBrowsingHistory.idl,
    cpl.h,cplext.h,ddraw.h,ddstream.h,ddstream.idl,vmr9.h,vmr9.idl,vmrender.idl,amvideo.h,Dvp.h,uuids.h,amaudio.h,evcode.h,dyngraph.idl,dvdmedia.h,edevdefs.h,qnetwork.h,
    xprtdefs.h,axextend.idl,amparse.h,vidcap.h,vidcap.idl,videoacc.h,videoacc.idl,dmodshow.h,dmodshow.idl,CameraUIControl.h,CameraUIControl.idl,austream.h,austream.idl,il21dec.h,
    iwstdec.h,dvdif.h,strmif.h,strmif.idl,control.h,control.idl,amstream.h,amstream.idl,amva.h,sherrors.h,bcp47mrm.h,regbag.h,regbag.idl,wimgapi.h,lsalookupi.h,
    bdatypes.h,bdaiface_enums.h,bdaiface.h,bdaiface.idl,mpeg2structs.h,Mpeg2Structs.idl,Mpeg2Bits.h,Mpeg2Data.h,Mpeg2Data.idl,Mpeg2PsiParser.idl,AtscPsipParser.h,
    callobj.h,callobj.idl,WbemCli.h,WbemCli.idl,WMIUtils.h,WMIUtils.idl,dinput.h,icm.h,wcsplugin.h,wcsplugin.idl,jobapi.h,jobapi2.h,mixerocx.h,mixerocx.idl,
    SensAPI.h,Sens.h,SensEvts.idl,OleDlg.h,dplay8.h,dpaddr.h,dplobby8.h,dpnathlp.h,dvoice.h,d3d8.h,d3d8types.h,d3d8caps.h,dxcapi.h,dcompanimation.h,dcomptypes.h,dcomp.h,
    tlogstg.h,tlogstg.idl,PathCch.h,appmgmt.h,Dimm.h,Dimm.idl,Reconcil.h,objbase.h,objidlbase.h,objidlbase.idl,MSAAText.h,MSAAText.idl,TextStor.h,TextStor.idl,
    SubAuth.h,davclient.h,DsGetDC.h,errhandlingapi.h,msports.h,objsafe.h,objsafe.idl,winternl.h,AppxPackaging.h,AppxPackaging.idl,XmlDom.idl,wofapi.h,ntddvdeo.h,
    ntddvol.h,hidclass.h,hidusage.h,hidpi.h,hidsdi.h,ntenclv.h,winenclave.h,winenclaveapi.h,ioringapi.h,ntioring_x.h,urlmon.h,urlmon.idl,
    gl.h,glu.h,DocObj.h,DocObj.idl,slpublic.h,slerror.h,sliddefs.h,fwpstypes.h,htiface.h,htiface.idl,htiframe.h,htiframe.idl,dmort.h,
    odbcinst.h,sqltypes.h,sql.h,sqlext.h,sqlucode.h,minidumpapiset.h,coguid.h,ime_cmodes.h,compstui.h,NTSecAPI.h,CertPolEng.h,
    dls1.h,dls2.h,dmerror.h,dmdls.h,dmusbuff.h,dmusicc.h,dmusicf.h,dmplugin.h,dmusici.h,dmksctrl.h,dmusics.h,d3d12compiler.h/d3d12compiler.idl
    xact3.h,xact3wb.h,xma2defs.h,audiodefs.h,xact3d3.h,dxfile.h,dxdiag.h,dxmini.h,dxcore.h,
    d3dx10.h,d3dx10core.h,d3dx10tex.h,d3dx10async.h,d3dx10mesh.h,d3d9on12.h,codecapi.h,vfwmsgs.h,errors.h,licenseprotection.h,rtlsupportapi.h,wct.h,xolehlp.h,
    enclaveium.h,bthioctl.h,bthledef.h,bthdef.h,muiload.h,StorageProvider.h,StorageProvider.idl,ExDisp.h,ExDisp.idl,ExDispid.h,
    mstcipip.h, mimeole.idl, MimeInfo.h,MimeInfo.idl and mimedisp.h, msoeapi.idl, imnact.idl, colordlg.h,gamingtcui.h, gameux.h,winevt.h,wslapi.h,
    emptyvc.h,emptyvc.idl,wpc.h, wpcapi.h, wpcevent.h, DhcpCSdk.h, Dhcpv6cSdk.h, tcpioctl.h,madcapcl.h,msacm.h,msacmdlg.h,pdh.h, pdhmsg.h, loadperf.h,
    WinFax.h,tapi.h,mq.h,naptypes.h,mgm.h,ras.h, rasdlg.h, rasshost.h, raseapif.h,  mprerror.h, raserror.h,IEDial.h,IEDial.idl,winineti.h,
    mprapi.h, mprapidef.h, ipxconst.h, ipxrip.h, ipxsap.h, ipxtfflt.h, ipxrtdef.h, routprot.h, RTInfo.h, stm.h,ondemandconnrouthelper.h,wnvapi.h,
    gnssdriver.h, winsnmp.h, certbcli.h,mmreg.h,tvout.h,dhcpsapi.h,ksmedia.h,ks.h,diskguid.h,xmllite.h,xmllite.idl,cryptxml.h,cryptdlg.h,
    xpsdigitalsignature.h, xpsdigitalsignature.idl, xpsobjectmodel.h, xpsobjectmodel.idl, xpsobjectmodel_1.h, xpsobjectmodel_1.idl, xpsobjectmodel_2.h, xpsobjectmodel_2.idl,prntvpt.h,
    mfapi.h, mfcaptureengine.h, mfcaptureengine.idl, mfcontentdecryptionmodule.h, mfcontentdecryptionmodule.idl, mfd3d12.h,mfd3d12.idl,mferror.h, 
    appmodel.h,minappmodel.h,regstr.h,MSStkPPg.h,processmodel.h,profileapi.h,ctxcall.h,ctxcall.idl,sapi.h,sapi.idl,sperror.h
    
Coverage in the 90%+ range  winbase.h, oleidl.h, oaidl.h, ocidl.h, ocidl.idl, ,objidl.h,objidl.idl,presentation.h,ScrnSave.h

Substantial coverage  winnt.h,immdev.h,winioctl.h,WS2spi.h,winerror.h,WindowsSearchErrors.h,windowsx.h,

Minimal coverage
    windot11.h,peninputpanel.h,xapobase.h,wmcodecdsp.h,d3dkmdt.h,d3dukmdt.h,d3dkmthk.h,fwpsu.h,vfw.h
    
Zero or near-zero coverage  (all other files)

 