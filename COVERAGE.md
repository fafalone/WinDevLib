## Windows Development Library for twinBASIC - API Coverage

This is a partial list of the current API coverage of WinDevLib.\
This is not a complete list and numerous minor features are covered or part of what is listed as 'general purpose'.

### Broad overview of feature coverage 

- Shell interfaces and APIs including shell automation and Property System
- COM and OLE foundations including type library interfaces
- General purpose APIs from common system DLLs like user32, kernel32, gdi32, ole32, oleaut32, etc.
- General purpose Native APIs from ntdll.
- Common Controls APIs and Common Dialog APIs; UI Ribbon; UI Animation
- DirectX, current and legacy: Direct3D 8-12, D3DX9-11, DXGI, Direct2D, DirectWrite, DirectComposition, DirectML, DirectStorage, DirectManipulation, DXVA/DXVA2/DXVA-HD, DirectDraw, DirectShow, DirectSound, DirectInput, DirectMusic, and DirectPlay.
- OpenGL, including full coverage beyond the Windows SDK through v4.6 with ARB, EXT, and vendor-specific functions.
- Windows Media Foundation
- CoreAudio/WASAPI, XAudio2, XACT3
- XInput
- Windows Imaging Component (WIC), GDIPlus
- WINMM.dll multimedia, timer, and joystick APIs
- Microsoft Speech API
- Image Color Management / Windows Color System API
- Windows cryptography and certificate APIs, including both older APIs like crypt32.dll and CNG APIs bcrypt and ncrypt.
- Security-related APIs like LSA and Authz
- Accessibility, UI Automation, and IME
- Configuration Manager and SetupAPI; WIM; Software Licensing; Package Manager (OPC)
- Radio Manager, Sensor and Location APIs, Bluetooth APIs, Portable Devices API
- Windows Media Device Manager 
- Windows Filtering Platform 
- WebView2
- Internet APIs including Winsock, WinInet, WinHttp, WinDNS, WNet, HTTP server, DHCP, IPHLPAPI, websocket, urlmon, hlink, traffic management, WLAN, and various system COM interfaces.
- Local network APIs (netapi32)
- Active Directory 
- Human Interface Device APIs (HID)
- Winspool
- XPS Documents / Printing
- Debug APIs (dbghlp, imagehlp)
- Task Scheduler (1.0, 2.0)
- Background Intelligent Transfer Service (BITS)
- Virtual Disk Service (VDS)
- Low-level SQL APIs
- Windows Terminal Services
- Low-level WMI
- ActiveScript; Uniscribe
- Windows Biometric Framework
- SmartCard APIs
- Event Tracing for Windows (ETW)
- Event Logging
- Group Policy
- Filter Manager
- Cloud filter APIs
- UPNP Automation
- Windows Remote Management (WSMAN) low-level API
- Windows Parental Controls, Ratings
- Performance Counters
- Telephony and Fax APIs, Remote Access (RAS), SNMP, MQ
- Routing APIs (MPR)
- Kernel Streaming (KS) User-mode features
- WinML
- OLE Database and ActiveX Data Connectors

### SDK Header Coverage

  **This is a work in progress and not complete!** Additional headers may be covered but not listed.

  **Note:** Header file list is from the Windows 11 26000 SDK. Some header files are from other SDKs like the DirectX SDKs or other Microsoft SDKs or publications.

- Verified 100% basic coverage (for SDK 10.0.22621.0 minimum,  most for 10.0.26100.0);  
Excluded from completed %:
    - Definitions unsupported by the tB language with no reasonable substitute.  
    - Definitions disabled by conditional compilation with version flags for XP and earlier,  non-Windows platforms,  or kernel mode only.

  Basic Coverage: excludes macros,  callbacks->delegates,  ANSI APIs (though most of these three are covered),  and other headers from #include statements.\
  Anything else missing is a bug and a report should be filed\

  |  |  |  |  |  |
  | --- | --- | --- | --- | --- |
  | `AccCtrl.h` | `D3D12MarkerApiEnums.idl` | `handleapi.h` | `nldef.h` | `tcpmib.h` |
  | `AclAPI.h` | `d3d12shader.h` | `hidclass.h` | `ntddtape.h` | `tdh.h` |
  | `aclui.h` | `d3d12video.h` | `hidpi.h` | `ntddvdeo.h` | `TextServ.h` |
  | `ActivityCoordinator.h` | `d3d12video.idl` | `hidsdi.h` | `ntddvol.h` | `TextStor.h` |
  | `ActivityCoordinatorTypes.h` | `d3dcommon.h` | `hidusage.h` | `ntenclv.h` | `TextStor.idl` |
  | `ActivScp.h` | `d3dcommon.idl` | `highlevelmonitorconfigurationapi.h` | `ntioring_x.h` | `threadpoolapiset.h` |
  | `ActivScp.idl` | `d3dcsx.h` | `hrtfapoapi.h` | `ntlsa.h` | `threadpoollegacyapiset.h` |
  | `adtgen.h` | `d3dx9anim.h` | `htiface.h` | `NTQuery.h` | `thumbcache.h` |
  | `amaudio.h` | `d3dx9core.h` | `htiface.idl` | `NTSecAPI.h` | `thumbcache.idl` |
  | `amparse.h` | `d3dx9mesh.h` | `htiframe.h` | `objbase.h` | `thumbnailstreamcache.h` |
  | `amsi.h` | `d3dx9shape.h` | `htiframe.idl` | `objidlbase.h` | `thumbnailstreamcache.idl` |
  | `amstream.h` | `d3dx9xof.h` | `http.h` | `objidlbase.idl` | `timeapi.h` |
  | `amstream.idl` | `d3dx10.h` | `icm.h` | `objsafe.h` | `timezoneapi.h` |
  | `amva.h` | `d3dx10async.h` | `icmpapi.h` | `objsafe.idl` | `TlHelp32.h` |
  | `amvideo.h` | `d3dx10core.h` | `icodecapi.h` | `ObjSel.h` | `tlogstg.h` |
  | `apiquery2.h` | `d3dx10mesh.h` | `IEDial.h` | `ocmm.h` | `tlogstg.idl` |
  | `appmgmt.h` | `d3dx10tex.h` | `IEDial.idl` | `ocmm.idl` | `tokenbinding.h` |
  | `appmodel.h` | `d3dx11async.h` | `IENamespaceControl.idl` | `odbcinst.h` | `TOM.h` |
  | `appnotify.h` | `d3dx11core.h` | `ifdef.h` | `ole2.h` | `traffic.h` |
  | `AppxPackaging.h` | `d3dx11tex.h` | `il21dec.h` | `oleacc.h` | `tvout.h` |
  | `AppxPackaging.idl` | `davclnt.h` | `imagehlp.h` | `oleauto.h` | `UIAnimation.h` |
  | `atacct.h` | `dbghelp.h` | `imapi.h` | `olectl.h` | `UIAnimation.idl` |
  | `AtscPsipParser.h` | `dbt.h` | `imapierror.h` | `oledb.h` | `UIAutomationClient.h` |
  | `audevcod.h` | `dcomp.h` | `ime_cmodes.h` | `oledberr.h` | `UIAutomationClient.idl` |
  | `AudioAPOTypes.h` | `dcompanimation.h` | `ime.h` | `OleDlg.h` | `UIAutomationCore.h` |
  | `audioclient.h` | `dcomptypes.h` | `imgutil.h` | `ondemandconnroutehelper.h` | `UIAutomationCore.idl` |
  | `audioclient.idl` | `dde.h` | `imgutil.idl` | `opcbase.idl` | `UIRibbon.h` |
  | `audioclientactivationparams.h` | `ddeml.h` | `imm.h` | `opcdigitalsignature.idl` | `UIRibbon.idl` |
  | `audiodefs.h` | `ddraw.h` | `imnact.idl` | `opcobjectmodel.idl` | `UIRibbonKeydef.h` |
  | `audioendpoints.h` | `ddstream.h` | `InputPanelConfiguration.h` | `opcparturi.idl` | `UIRibbonPropertyHelpers.h` |
  | `audioendpoints.idl` | `ddstream.idl` | `interlockedapi.h` | `opmapi.h` | `upnp.h` |
  | `audioenginebaseapo.h` | `DeleteBrowsingHistory.h` | `ioapiset.h` | `opmapi.idl` | `upnp.idl` |
  | `audioenginebaseapo.idl` | `DeleteBrowsingHistory.idl` | `ioringapi.h` | `PathCch.h` | `upnphost.h` |
  | `audioengineendpoint.h` | `devenum.idl` | `ipexport.h` | `pdh.h` | `upnphost.idl` |
  | `audioengineendpoint.idl` | `devguid.h` | `iphlpapi.h` | `pdhmsg.h` | `urlaccsdk.idl` |
  | `audioengineextensionapo.h` | `devicetopology.h` | `ipifcons.h` | `perflib.h` | `urlmon.h` |
  | `audioengineextensionapo.idl` | `devicetopology.idl` | `ipmib.h` | `photoacquire.h` | `urlmon.idl` |
  | `audiomediatype.h` | `devpkey.h` | `iprtrmib.h` | `physicalmonitorenumerationapi.h` | `UserEnv.h` |
  | `audiomediatype.idl` | `devpropdef.h` | `ipsectypes.h` | `playsoundapi.h` | `usp10.h` |
  | `audiopolicy.h` | `DhcpCSdk.h` | `iptypes.h` | `poclass.h` | `UtilApiSet.h` |
  | `audiopolicy.idl` | `dhcpsapi.h` | `ipxconst.h` | `PortableDevice.h` | `uuids.h` |
  | `audiosessiontypes.h` | `Dhcpv6cSdk.h` | `ipxrip.h` | `PortableDeviceAPI.h` | `uxtheme.h` |
  | `audiostatemonitorapi.h` | `Dimm.h` | `ipxrtdef.h` | `PortableDeviceAPI.idl` | `vbinterf.h` |
  | `austream.h` | `Dimm.idl` | `ipxsap.h` | `portabledeviceclassextension.h` | `vds.h` |
  | `austream.idl` | `dinput.h` | `ipxtfflt.h` | `portabledeviceclassextension.idl` | `vds.idl` |
  | `authz.h` | `directml.h` | `issper16.h` | `portabledevicetypes.h` | `vdscmmn.idl` |
  | `avrt.h` | `diskguid.h` | `iwscapi.h` | `portabledevicetypes.idl` | `vdscmprv.idl` |
  | `axcore.idl` | `dlgs.h` | `iwstdec.h` | `powerbase.h` | `vdserr.h` |
  | `axextend.idl` | `dls1.h` | `jobapi.h` | `powersetting.h` | `vdshp.idl` |
  | `axextendedenums.h` | `dls2.h` | `jobapi2.h` | `powrprof.h` | `vdshpcm.idl` |
  | `bcp47mrm.h` | `dmdls.h` | `joystickapi.h` | `presentation.idl` | `vdshwprv.h` |
  | `bcrypt.h` | `dmerror.h` | `keycredmgr.h` | `presentationtypes.h` | `vdshwprv.idl` |
  | `bdaiface_enums.h` | `dmksctrl.h` | `KnownFolders.h` | `presentationtypes.idl` | `vdslun.h` |
  | `bdaiface.h` | `dmodshow.h` | `ks.h` | `prntvpt.h` | `vdslun.idl` |
  | `bdaiface.idl` | `dmodshow.idl` | `ksguid.h` | `processenv.h` | `vdssp.idl` |
  | `bdatypes.h` | `dmoreg.h` | `ksmedia.h` | `processmodel.h` | `vdssys.h` |
  | `bits.idl` | `dmort.h` | `ksopmapi.h` | `ProcessSnapshot.h` | `vdsvd.idl` |
  | `bits1_5.idl` | `dmplugin.h` | `ksproxy.h` | `processthreadsapi.h` | `VersionHelpers.h` |
  | `bits2_0.h` | `dmusbuff.h` | `ktmtypes.h` | `processtopologyapi.h` | `vfwmsgs.h` |
  | `bits2_0.idl` | `dmusicc.h` | `ktmw32.h` | `profileapi.h` | `vidcap.h` |
  | `bits2_5.h` | `dmusicf.h` | `l2cmn.h` | `propapi.h` | `vidcap.idl` |
  | `bits2_5.idl` | `dmusici.h` | `libloaderapi.h` | `propidl.h` | `videoacc.h` |
  | `bits3_0.h` | `dmusics.h` | `libloaderapi2.h` | `propidl.idl` | `videoacc.idl` |
  | `bits3_0.idl` | `DocObj.h` | `licenseprotection.h` | `propidlbase.h` | `virtdisk.h` |
  | `bits4_0.h` | `DocObj.idl` | `limits.h` | `propidlbase.idl` | `vmr9.h` |
  | `bits4_0.idl` | `DocumentTarget.h` | `lm.h` | `propkey.h` | `vmr9.idl` |
  | `bits5_0.h` | `DocumentTarget.idl` | `lmaccess.h` | `propkeydef.h` | `vmrender.idl` |
  | `bits5_0.idl` | `dpa_dsa.h` | `lmalert.h` | `propsys.h` | `vpconfig.h` |
  | `bits10_1.h` | `dpaddr.h` | `lmapibuf.h` | `propsys.idl` | `vpnotify.h` |
  | `bits10_1.idl` | `dpapi.h` | `lmat.h` | `propvarutil.h` | `VpType.h` |
  | `bits10_2.h` | `dplay8.h` | `lmaudit.h` | `prsht.h` | `vsprvcm.idl` |
  | `bits10_2.idl` | `dplobby8.h` | `lmconfig.h` | `prsht.idl` | `vsstyle.h` |
  | `bits10_3.h` | `dpnathlp.h` | `lmcons.h` | `psapi.h` | `vssym32.h` |
  | `bits10_3.idl` | `DSAdmin.h` | `lmdfs.h` | `qmgr.h` | `WbemCli.h` |
  | `bitscfg.h` | `dsclient.h` | `lmerr.h` | `qnetwork.h` | `WbemCli.idl` |
  | `bitsmsg.h` | `DsGetDC.h` | `lmerrlog.h` | `qos.h` | `WcmApi.h` |
  | `bluetoothapis.h` | `dsound.h` | `lmjoin.h` | `qos2.h` | `WcnApi.h` |
  | `bluetoothleapis.h` | `dssec.h` | `LMJoin.h` | `qosobjs.h` | `WcnDevice.h` |
  | `bthdef.h` | `dstorage.h` | `lmmsg.h` | `qossp.h` | `WcnFunctionDiscoveryKeys.h` |
  | `bthioctl.h` | `dstorageerr.h` | `LMMsg.h` | `RadioMgr.h` | `WcnTypes.h` |
  | `bthledef.h` | `dvcieetopology.h` | `lmremutl.h` | `RadioMgr.idl` | `wcsplugin.h` |
  | `bthsdpdef.h` | `DVDevCod.h` | `lmrepl.h` | `ras.h` | `wcsplugin.idl` |
  | `callobj.h` | `dvdif.h` | `lmserver.h` | `rasdlg.h` | `wct.h` |
  | `callobj.idl` | `dvdmedia.h` | `LMServer.h` | `raseapif.h` | `webauthn.h` |
  | `CameraUIControl.h` | `dvoice.h` | `lmshare.h` | `raserror.h` | `webauthnplugin.h` |
  | `CameraUIControl.idl` | `Dvp.h` | `LMShare.h` | `rasshost.h` | `WebEvnts.h` |
  | `cderr.h` | `dwrite_1.h` | `lmsname.h` | `ratings.h` | `WebEvnts.idl` |
  | `certbcli.h` | `dwrite_2.h` | `lmstats.h` | `realtimeapiset.h` | `websocket.h` |
  | `CertPolEng.h` | `dwrite_3.h` | `lmsvc.h` | `Reconcil.h` | `wimgapi.h` |
  | `cfapi.h` | `dwrite.h` | `lmuse.h` | `regbag.h` | `winbio_err.h` |
  | `cfg.h` | `dxcapi.h` | `lmuseflg.h` | `regbag.idl` | `winbio_ioctl.h` |
  | `cfgmgr32.h` | `dxcore.h` | `lmwksta.h` | `regstr.h` | `winbio_types.h` |
  | `cimfs.h` | `dxdiag.h` | `loadperf.h` | `relogger.h` | `WinBio.h` |
  | `codecapi.h` | `dxfile.h` | `lsalookup.h` | `relogger.idl` | `wincodec.h` |
  | `coguid.h` | `DXGI_Messages.h` | `lsalookupi.h` | `restartmanager.h` | `wincodec.idl` |
  | `colordlg.h` | `dxgi.h` | `madcapcl.h` | `richedit.h` | `wincodecsdk.h` |
  | `combaseapi.h` | `dxgi.idl` | `magnification.h` | `richole.h` | `wincodecsdk.idl` |
  | `comctrl.h` | `dxgi1_2.h` | `manipulations.h` | `routprot.h` | `wincon.h` |
  | `coml2api.h` | `dxgi1_2.idl` | `manipulations.idl` | `RTInfo.h` | `wincontypes.h` |
  | `commctrl.h` | `dxgi1_3.h` | `mciapi.h` | `rtlsupportapi.h` | `wincred.h` |
  | `commdlg.h` | `dxgi1_3.idl` | `mcx.h` | `rtmv2.h` | `wincrypt.h` |
  | `commoncontrols.h` | `dxgi1_4.h` | `mediaerr.h` | `RTWorkQ.h` | `windef.h` |
  | `commoncontrols.idl` | `dxgi1_4.idl` | `mediaobj.h` | `sapi.h` | `WinDNS.h` |
  | `compressapi.h` | `dxgi1_5.h` | `mediaobj.idl` | `sapi.idl` | `windnsdef.h` |
  | `compstui.h` | `dxgi1_5.idl` | `medparam.h` | `SCardErr.h` | `WinEFS.h` |
  | `consoleapi.h` | `dxgi1_6.h` | `medparam.idl` | `schannel.h` | `winevt.h` |
  | `consoleapi2.h` | `dxgi1_6.idl` | `memoryapi.h` | `sddl.h` | `WinFax.h` |
  | `consoleapi3.h` | `dxgi1_7.h` | `mgm.h` | `sdkddkver.h` | `wingdi.h` |
  | `control.h` | `dxgi1_7.idl` | `mgmtapi.h` | `SearchLanguageSupport.idl` | `winhttp.h` |
  | `control.idl` | `dxgicommon.h` | `mimedisp.h` | `secext.h` | `wininet.h` |
  | `cpl.h` | `dxgicommon.idl` | `MimeInfo.h` | `security.h` | `winineti.h` |
  | `cplext.h` | `dxgidebug.h` | `MimeInfo.idl` | `securitybaseapi.h` | `WinML.h` |
  | `credentialprovider.h` | `dxgitype.h` | `mimeole.idl` | `Sens.h` | `winnetwk.h` |
  | `credentialprovider.idl` | `dxgitype.idl` | `minappmodel.h` | `SensAPI.h` | `WinNls.h` |
  | `credssp.h` | `dxmini.h` | `minidumpapiset.h` | `SensEvts.idl` | `WinNls32.h` |
  | `cryptdlg.h` | `dxva.h` | `minschannel.h` | `servprov.h` | `winperf.h` |
  | `cryptuiapi.h` | `dxva2api.h` | `minwinbase.h` | `ServProv.Idl` | `winreg.h` |
  | `cryptxml.h` | `dxva2api.idl` | `mixerocx.h` | `setupapi.h` | `winres.h` |
  | `ctxtcall.h` | `dxva2SWDev.h` | `mixerocx.idl` | `sfc.h` | `winsafer.h` |
  | `ctxtcall.idl` | `dxva2trace.h` | `mmddk.h` | `shappmgr.h` | `winscard.h` |
  | `d2d1_1.h` | `dxva9typ.h` | `mmdeviceapi.h` | `shappmgr.idl` | `winsmcrd.h` |
  | `d2d1_2.h` | `dxvahd.h` | `mmeapi.h` | `shdeprecated.h` | `WinSnmp.h` |
  | `d2d1_3.h` | `dxvahd.idl` | `mmiscapi2.h` | `shellapi.h` | `winspool.h` |
  | `d2d1.h` | `dyngraph.idl` | `mmreg.h` | `ShellScalingApi.h` | `winstring.h` |
  | `d2d1effectauthor_1.h` | `eaptypes.h` | `mmstream.h` | `sherrors.h` | `winternl.h` |
  | `d2d1effectauthor.h` | `edevdefs.h` | `mmsyscom.h` | `shimgdata.h` | `wintrust.h` |
  | `d2d1effects_1.h` | `ElsCore.h` | `mmsystem.h` | `ShlObj_core.h` | `winuser.h` |
  | `d2d1effects_2.h` | `ElsSrvc.h` | `mobsync.h` | `shlobj.h*` | `winver.h` |
  | `d2d1effects.h` | `emptyvc.h` | `mountmgr.h` | `ShObjidl_core.h` | `wlanapi.h` |
  | `d2dbasetypes.h` | `emptyvc.idl` | `mpconfig.h` | `ShObjidl_core.idl` | `wlantypes.h` |
  | `d2derr.h` | `enclaveapi.h` | `Mpeg2Bits.h` | `shobjidl.h` | `wldp.h` |
  | `d3d8.h` | `enclaveium.h` | `Mpeg2Data.h` | `ShObjIdl.idl` | `wmcontainer.h` |
  | `d3d8caps.h` | `endpointvolume.h` | `Mpeg2Data.idl` | `shtypes.h` | `wmistr.h` |
  | `d3d8types.h` | `errhandlingapi.h` | `Mpeg2PsiParser.idl` | `shtypes.idl` | `WMIUtils.h` |
  | `d3d9.h` | `errors.h` | `mpeg2structs.h` | `slerror.h` | `WMIUtils.idl` |
  | `d3d9caps.h` | `evcode.h` | `Mpeg2Structs.idl` | `sliddefs.h` | `wnvapi.h` |
  | `d3d9helper.h` | `evntcons.h` | `MpegType.h` | `slpublic.h` | `wofapi.h` |
  | `d3d9on12.h` | `evntprov.h` | `mprapi.h` | `snmp.h` | `wpc.h` |
  | `d3d9types.h` | `evntrace.h` | `mprapidef.h` | `spapidef.h` | `wpcapi.h` |
  | `d3d9x.h` | `evr.h` | `mprerror.h` | `spatialaudioclient.h` | `wpcevent.h` |
  | `d3d9xshader.h` | `evr.idl` | `mq.h` | `spatialaudiohrtf.h` | `ws2atm.h` |
  | `d3d9xtex.h` | `evr9.h` | `MSAAText.h` | `spatialaudiometadata.h` | `ws2bth.h` |
  | `d3d10_1.h` | `ExDisp.h` | `MSAAText.idl` | `spellcheck.h` | `ws2def.h` |
  | `d3d10_1.idl` | `ExDisp.idl` | `msacm.h` | `spellcheck.idl` | `ws2ipdef.h` |
  | `d3d10_1shader.h` | `ExDispid.h` | `msacmdlg.h` | `spellcheckprovider.h` | `ws2tcpip.h` |
  | `d3d10.h` | `fci.h` | `mscat.h` | `spellcheckprovider.idl` | `wscapi.h` |
  | `d3d10.idl` | `fdi_fcitypes.h` | `msdatsrc.h` | `sperror.h` | `wslapi.h` |
  | `d3d10effects.h` | `fdi.h` | `msdelta.h` | `SpOrder.h` | `wsman.h` |
  | `d3d10misc.h` | `fhcfg.h` | `mshtmcid.h` | `sql.h` | `x3daudio.h` |
  | `d3d10sdklayers.h` | `fherrors.h` | `mshtmhst.h` | `sqlext.h` | `xact3.h` |
  | `d3d10sdklayers.idl` | `fhstatus.h` | `mshtmhst.idl` | `sqltypes.h` | `xact3d3.h` |
  | `d3d10shader.h` | `fhsvcctl.h` | `msime.h` | `sqlucode.h` | `xact3wb.h` |
  | `d3d11_2.h` | `fileapi.h` | `msimeapi.h` | `SrRestorePtApi.h` | `xapo.h` |
  | `d3d11_2.idl` | `Filter.h` | `msoeapi.idl` | `sspi.h` | `xapofx.h` |
  | `d3d11_3.h` | `filtereg.idl` | `msopc.h` | `stm.h` | `xaudio2.h` |
  | `d3d11_3.idl` | `Filterr.h` | `msopc.idl` | `StorageProvider.h` | `xaudio2fx.h` |
  | `d3d11_4.h` | `fltUser.h` | `msports.h` | `StorageProvider.idl` | `XInput.h` |
  | `d3d11_4.idl` | `fltUserStructures.h` | `mssign.h` | `stringsetapi.h` | `xma2defs.h` |
  | `d3d11.h` | `fwpmtypes.h` | `mssip.h` | `strmif.h` | `XmlDom.idl` |
  | `d3d11.idl` | `fwpmtypes.idl` | `MSStkPPg.h` | `strmif.idl` | `xmllite.h` |
  | `d3d11on12.h` | `fwpmu.h` | `mstask.h` | `structuredquery.h` | `xmllite.idl` |
  | `d3d11on12.idl` | `fwpstypes.h` | `mstask.idl` | `structuredquery.idl` | `xolehlp.h` |
  | `d3d11sdklayers.h` | `fwpvi.h` | `mstcpip.h` | `structuredquerycondition.h` | `xprtdefs.h` |
  | `d3d11sdklayers.idl` | `gameux.h` | `muiload.h` | `structuredquerycondition.idl` | `xpsdigitalsignature.h` |
  | `d3d11shader.h` | `gamingtcui.h` | `naptypes.h` | `SubAuth.h` | `xpsdigitalsignature.idl` |
  | `d3d11shadertracing.h` | `Gb18030.h` | `naptypes.idl` | `synchapi.h` | `xpsobjectmodel_1.h` |
  | `d3d12.h` | `gdiplusflat.h` | `nb30.h` | `sysinfoapi.h` | `xpsobjectmodel_1.idl` |
  | `d3d12.idl` | `GdiplusImaging.h` | `ncrypt.h` | `tapi.h` | `xpsobjectmodel_2.h` |
  | `d3d12compatibility.h` | `gl.h` | `ncryptprotect.h` | `taskschd.h` | `xpsobjectmodel_2.idl` |
  | `d3d12compatibility.idl` | `glu.h` | `ndis\ObjectHeader.h` | `tbs.h` | `xpsobjectmodel.h` |
  | `d3d12compiler.h` | `gnssdriver.h` | `netioapi.h` | `tcpestats.h` | `xpsobjectmodel.idl` |
  | `d3d12compiler.idl` | `GPEdit.h` | `newdev.h` | `tcpioctl.h` | `zmouse.h` |
  
  
  
- Coverage in the 90%+ range\
winbase.h,  oleidl.h,  oaidl.h,  ocidl.h,  ocidl.idl,  , objidl.h, objidl.idl, presentation.h, ScrnSave.h, winsock.h

- Substantial coverage\
  winnt.h, immdev.h, winioctl.h, WS2spi.h, winerror.h, WindowsSearchErrors.h, windowsx.h, 

- Minimal coverage\
windot11.h, peninputpanel.h, xapobase.h, wmcodecdsp.h, d3dkmdt.h, d3dukmdt.h, d3dkmthk.h, fwpsu.h, vfw.h

  
## Future Coverage and Coverage Requests

WinDevLib will continue to be expanded, this is in no way a final list. If there's specific APIs/interfaces you'd like to see added, you can request it by creating an issue in the project repository, and they'll be added on a priority basis. Requested APIs must be from the Windows SDK or another Microsoft SDK that refers to built in features or commonly added official features. Windows Runtime (WinRT) APIs/interfaces will not be added to WinDevLib- VBForums/tB Discord user VanGoghGaming publishes a WinRT package, you should use that and direct WinRT requests to him. 

Contributions are also welcome. They must be within the scope described above and conform to WinDevLib standards. For more information see [CONTRIBUTING.md](./CONTRIBUTING.md)
