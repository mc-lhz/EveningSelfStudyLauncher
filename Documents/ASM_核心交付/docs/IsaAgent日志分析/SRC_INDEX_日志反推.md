# IsaAgent 源码结构索引（日志反推）

> 来源：`IsaAgent.bin` / `IsaAgent.bin.bak` 共 20 份日志（2025-08-12 → 2026-11-24）
> 日志格式：`级别 时间 pid(tid) [模块] 源文件(函数:行号) 消息`
> 共 **982** 个唯一源码位置，覆盖 **35** 个模块

| 模块 | 唯一位置数 | 调用次数 |
|---|---:|---:|
| `IsaManage.dll` | 187 | 677053 |
| `ZtpModuleFunc.dll` | 46 | 435338 |
| `IsaHelp.exe` | 347 | 369056 |
| `LcfTerminalVist.dll` | 5 | 205318 |
| `IsaSvcProtectServer.exe` | 13 | 60222 |
| `LcfDebugHelp.dll` | 35 | 59304 |
| `AsmDot1xClient.dll` | 18 | 43799 |
| `IsaDriver.dll` | 13 | 39696 |
| `LcfAssetMangage.dll` | 63 | 32231 |
| `LcfCriticalResourceProtect.dll` | 23 | 26102 |
| `LcfAssistant.dll` | 32 | 25949 |
| `ThirdLinkageModule.dll` | 16 | 22639 |
| `ConnOut.dll` | 13 | 22453 |
| `UAM.dll` | 22 | 17229 |
| `LcfBusinessServerProtection.dll` | 13 | 15704 |
| `LcfHostFirewall.dll` | 11 | 13011 |
| `SecurityProtection.dll` | 8 | 6010 |
| `LcfSoftAccessControlGateway.dll` | 6 | 4733 |
| `LcfRunTimeCheck.dll` | 9 | 4683 |
| `AsmAuthClient.dll` | 17 | 3155 |
| `LcfProcessWarden.dll` | 16 | 2806 |
| `MsacCheckWiFi.dll` | 5 | 2525 |
| `LcfFirewallPolicy.dll` | 4 | 2402 |
| `LcfProbeAgent.dll` | 3 | 1956 |
| `LcfPersistentSecurityCheck.dll` | 4 | 1953 |
| `LcfSoftMsgDistribute.dll` | 3 | 1894 |
| `LcfGrayUpdate.dll` | 3 | 1836 |
| `LcfRemoteTerminal.dll` | 2 | 1619 |
| `LcfUpdateDot1xModule.dll` | 2 | 1320 |
| `MsacFileApi.dll` | 4 | 1018 |
| `LcfGatwayMacBind.dll` | 1 | 968 |
| `LcfP2PSeedTask.exe` | 1 | 527 |
| `AsmAnalyzeTool.exe` | 29 | 39 |
| `AsmUnzip.exe` | 3 | 24 |
| `IsaSetup.exe` | 5 | 5 |

## IsaManage.dll（187 处）

| 次数 | 源文件(函数:行) |
|---:|---|
| 113236 | `IsaNetwork.c(SendSvrPacket:711)` |
| 113112 | `IsaNetwork.c(PacketDispatch:1089)` |
| 48875 | `If_WebCall.c(CallOneModuleFunc:149)` |
| 48583 | `If_WebCall.c(IsiWebCall:659)` |
| 28049 | `If_WebCall.c(IsiWebCall:770)` |
| 26115 | `IsaNetwork.c(SendWebPacket:656)` |
| 23305 | `IsaNetwork.c(PacketDispatch:1096)` |
| 21452 | `IsaFuncLoad.c(LoadFuncModule:541)` |
| 20477 | `If_PolicyMgr.c(TimeUpdateThread:552)` |
| 17238 | `If_Tray.c(IsiDelTrayMenu:885)` |
| 14262 | `IsaNetwork.c(WebReqstAgtThread:1151)` |
| 14241 | `If_WebCall.c(IsiWebCall:772)` |
| 13845 | `If_PolicyMgr.c(IsiAddPolicy:284)` |
| 13566 | `f:\git\cutil-win\src\cutil_socket.c(cutil_socket_connect_timeout_IPv4Ex:484)` |
| 11965 | `IsaFuncLoad.c(LoadAllFuncProc:219)` |
| 11884 | `IsaNetwork.c(WebReqstAgtThread:1187)` |
| 11836 | `If_Tray.c(IsiAddTrayMenuEx:815)` |
| 10366 | `If_PolicyMgr.c(lock_RefreshPolicyItemOption:756)` |
| 8186 | `If_Tray.c(IsiSetTrayMenu_EventName:970)` |
| 5261 | `IsaNetwork.c(HeartTestThread:1524)` |
| 4990 | `If_Packet.c(IsiSendEx:68)` |
| 4862 | `If_Packet.c(IsiGetSvrConnInfo:281)` |
| 4706 | `IsaFuncLoad.c(LoadAllFuncProc:199)` |
| 4497 | `If_DASC_Detect.cpp(ThreadDASCDetect:161)` |
| 3735 | `TrackSignal.c(SetTrackSignal:132)` |
| 3669 | `IsaFuncLoad.c(LoadAllFuncProc:149)` |
| 3461 | `If_FileTransfer.c(P2PServiceStart:1682)` |
| 3431 | `If_FileTransfer.c(FileTransferThread:1158)` |
| 2979 | `IsaFuncLoad.c(IsiAddIsfRecv:689)` |
| 2893 | `IsaFuncLoad.c(LoadAllFuncProc:129)` |
| 2866 | `IsaNetwork.c(WebReqstAgtThread:1191)` |
| 2334 | `If_Tray.c(IsiSetTrayMenu_CallBack:1092)` |
| 2203 | `If_Tray.c(IsMenuHaveHide:773)` |
| 2159 | `If_Langue.c(IsiGetLangue:117)` |
| 1925 | `IsaFuncLoad.c(LoadAllFuncProc:91)` |
| 1789 | `If_PolicyMgr.c(lock_RefreshAllPolicyOption:819)` |
| 1738 | `If_Tray.c(IsiSetTrayMenu_Execute:1032)` |
| 1649 | `DllMain.cpp(DllMain:41)` |
| 1524 | `If_TaskMgr.cpp(ProcTaskDispatch:1510)` |
| 1444 | `If_PolicyMgr.c(GetAgentPolicyList:1002)` |
| 1385 | `If_PolicyMgr.c(GetAgentPolicyList:1038)` |
| 1376 | `IsaNetwork.c(StartSvrConnect:447)` |
| 1148 | `If_Tray.c(IsiSetTrayMenu_Icon:1195)` |
| 1111 | `If_Tray.c(IsiSetTrayIcon_Icon:499)` |
| 1108 | `If_Tray.c(IsiSetTrayIcon_Tip:569)` |
| 1083 | `If_PolicyMgr.c(CheckGrayUpdateTaskIsChanged:1698)` |
| 1080 | `If_DASC_Detect.cpp(DetectDASCIpByHttpEx:230)` |
| 1042 | `IsaNetwork.c(InitNetwork:123)` |
| 1023 | `IsaNetwork.c(TalkToReply:959)` |
| 1020 | `IsaNetwork.c(HeartTestThread:1530)` |
| 1016 | `If_Tray.c(IsiSetTrayMessage_CallBack:2188)` |
| 1006 | `f:\git\cutil-win\src\cutil_network.c(cutil_network_AsmUdpRequest_IPv6:673)` |
| 1005 | `f:\git\cutil-win\src\cutil_network.c(cutil_network_Ping6Test:466)` |
| 1002 | `f:\git\cutil-win\src\cutil_network.c(cutil_network_AsmUdpRequest_IPv4:594)` |
| 1001 | `If_Langue.c(InitLangue:30)` |
| 978 | `If_Update.c(IsiUpdateEx:760)` |
| 968 | `If_Update.c(IsiUpdateEx:713)` |
| 912 | `IsaFuncLoad.c(LoadAllFuncProc:215)` |
| 868 | `f:\git\cutil-win\src\cutil_network.c(cutil_network_PingTestEx:280)` |
| 778 | `If_Common.c(IsiGetAgentVersion:1265)` |
| 721 | `AgentStart.c(Start_In_User:569)` |
| 721 | `AgentStart.c(Start_In_User:570)` |
| 720 | `IsaNetwork.c(StartAssWebServer:166)` |
| 719 | `IsaNetwork.c(StartAssWebServer:186)` |
| 701 | `AgentStart.c(To_UpdateAgentInfo:1044)` |
| 662 | `IsaNetwork.c(WaitForReply:897)` |
| 661 | `If_Packet.c(IsiSendEx:79)` |
| 653 | `AgentStart.c(To_GetWebProtocolConfig:2363)` |
| 650 | `If_Common.c(IsiGetAgentVersion:1241)` |
| 636 | `If_Tray.c(IsiAddTrayMenu:838)` |
| 623 | `If_Database.c(OpenRootKey:36)` |
| 525 | `If_Tray.c(AddTrayIcon:352)` |
| 519 | `If_Database.c(IsiReadDb_s:490)` |
| 501 | `If_Tray.c(AddTrayIcon:357)` |
| 488 | `f:\git\cutil-win\src\cutil_zlib.c(cutil_unzip_extract_allfiles:736)` |
| 488 | `f:\git\cutil-win\src\cutil_zlib.c(cutil_unzip_extract_allfiles:768)` |
| 487 | `f:\git\cutil-win\src\cutil_zlib.c(cutil_unzip_extract_allfiles:731)` |
| 438 | `If_WebCall.c(CallOneModuleFunc:200)` |
| 405 | `IsaNetwork.c(ConnectSvrAndRedirEx:595)` |
| 397 | `f:\git\cutil-win\src\cutil_filedownload.c(InitLibcurl:177)` |
| 391 | `If_Langue.c(IsiSetLangue:88)` |
| 388 | `If_PolicyMgr.c(ToUpdatePolicy:527)` |
| 360 | `AgentStart.c(Start_In_System:156)` |
| 360 | `AgentStart.c(Start_In_System:157)` |
| 360 | `AgentStart.c(UpgradeSettings:2401)` |
| 360 | `AgentStart.c(StartIsaHelpWarden:1623)` |
| 360 | `IsaNetwork.c(StartAssWebSocketServer:213)` |
| 360 | `IsaNetwork.c(StartAssWebSocketServer:234)` |
| 359 | `AgentStart.c(StartIsaHelpWarden:1599)` |
| 359 | `ProtectWork.c(StartProtectServer:109)` |
| 358 | `AgentStart.c(AgentUpdateThread:481)` |
| 355 | `If_FileTransfer.c(P2PServiceStart:1674)` |
| 354 | `If_DASC_Detect.cpp(ThreadDASCDetect:150)` |
| 351 | `AgentStart.c(WaitNetwork:1791)` |
| 332 | `AgentStart.c(InitAsmWidgetToAgentProc:2102)` |
| 319 | `If_FileTransfer.c(ThreadClearOldFile:1086)` |
| 309 | `f:\git\cutil-win\src\cutil_file.c(cutil_file_GetPESubSystemNum:3940)` |
| 309 | `f:\git\cutil-win\src\cutil_file.c(cutil_file_GetPESubSystemNum:4011)` |
| 290 | `If_FileTransfer.c(FileDownloadControlThread:1512)` |
| 220 | `IsaNetwork.c(HeartTestThread:1568)` |
| 196 | `If_Common.c(IsiIsDisturb:1051)` |
| 193 | `If_Tray.c(IsiShowBalloonMsgEx:643)` |
| 187 | `IsaFuncLoad.c(IsiSetFuncBoot:396)` |
| 155 | `If_WebCall.c(RunOneExe:268)` |
| 155 | `If_WebCall.c(RunOneExe:332)` |
| 150 | `If_Update.c(IsiUpdateEx:843)` |
| 115 | `IsaNetwork.c(SvrReqstAgtThread:1348)` |
| 104 | `TrackSignal.c(DelTrackSignal:184)` |
| 100 | `f:\git\cutil-win\src\cutil_filedownload.c(cutil_download_CurlDownloadExA:1495)` |
| 98 | `IsaNetwork.c(SendOfflineThread:1777)` |
| 96 | `IsaNetwork.c(SendSvrPacket:730)` |
| 96 | `IsaNetwork.c(SendOfflineThread:1836)` |
| 74 | `f:\git\cutil-win\src\cutil_filedownload.c(cutil_download_gmssl_CurlDownloadFileEx:1812)` |
| 74 | `f:\git\cutil-win\src\cutil_filedownload.c(cutil_download_gmssl_CurlDownloadFileEx:1762)` |
| 68 | `If_Common.c(IsiGetAgentVersion:1249)` |
| 58 | `If_Database.c(IsiReadDb_l:438)` |
| 56 | `If_Common.c(IsiGetAgentVersion:1256)` |
| 52 | `f:\git\cutil-win\src\cutil_socket.c(cutil_socket_connect_timeout_IPv6Ex:568)` |
| 51 | `If_PolicyMgr.c(GetPolicyItem:1055)` |
| 50 | `AgentStart.c(To_UpdateAgentInfo:940)` |

## ZtpModuleFunc.dll（46 处）

| 次数 | 源文件(函数:行) |
|---:|---|
| 149591 | `dllmain.cpp(GetAdaptersAddr:325)` |
| 52956 | `dllmain.cpp(DealAdapterAddrChangeEvent:477)` |
| 52955 | `dllmain.cpp(DealAdapterAddrChangeEvent:426)` |
| 52942 | `dllmain.cpp(DealAdapterAddrChangeEvent:375)` |
| 52290 | `dllmain.cpp(DealAdapterAddrChangeEvent:449)` |
| 49778 | `dllmain.cpp(DealAdapterAddrChangeEvent:370)` |
| 2330 | `ZtpSPAFunc.cpp(TriggerSPAOnce:582)` |
| 2330 | `ZtpSPAFunc.cpp(TriggerSPAOnce:603)` |
| 2245 | `dllmain.cpp(DealAdapterAddrChangeEvent:366)` |
| 875 | `dllmain.cpp(ZtpModuleFunc_Load:650)` |
| 875 | `ZtpLoginRetFunc.cpp(SetLoginRet:100)` |
| 873 | `dllmain.cpp(ZtpModuleFunc_Startup:667)` |
| 851 | `dllmain.cpp(DealAdapterAddrChangeEvent:357)` |
| 786 | `dllmain.cpp(DealAdapterAddrChangeEvent:348)` |
| 674 | `ZtpSPAFunc.cpp(TestServerLinkable:42)` |
| 673 | `ZtpSPAFunc.cpp(TestServerLinkable:35)` |
| 673 | `ZtpSPAFunc.cpp(TestServerLinkable:46)` |
| 672 | `ZtpSPAFunc.cpp(PostSPAToServer:499)` |
| 672 | `dllmain.cpp(IsNoNeedToSwitch:74)` |
| 672 | `ZtpSPAFunc.cpp(PostSPAToServer:576)` |
| 671 | `ZtpSPAFunc.cpp(TestServerLinkable:235)` |
| 671 | `dllmain.cpp(IsNoNeedToSwitch:42)` |
| 670 | `ZtpSPAFunc.cpp(BuildPostSPARet:368)` |
| 666 | `ZtpSPAFunc.cpp(PostSPAToServer:419)` |
| 665 | `ZtpSPAFunc.cpp(PostSPAToServer:431)` |
| 665 | `dllmain.cpp(DealAdapterAddrChangeEvent:453)` |
| 665 | `dllmain.cpp(TestInExToChange:118)` |
| 665 | `dllmain.cpp(TestInExToChange:143)` |
| 665 | `dllmain.cpp(TestInExToChange:291)` |
| 654 | `dllmain.cpp(TestInExToChange:124)` |
| 518 | `dllmain.cpp(StartWorkThread:588)` |
| 512 | `dllmain.cpp(StartWorkThread:562)` |
| 507 | `dllmain.cpp(DealAdapterAddrChangeEvent:445)` |
| 353 | `dllmain.cpp(DealAdapterAddrChangeEvent:419)` |
| 283 | `dllmain.cpp(StartWorkThread:617)` |
| 222 | `dllmain.cpp(DealAdapterAddrChangeEvent:398)` |
| 175 | `ZtpSPAFunc.cpp(TriggerSPAOnce:594)` |
| 157 | `dllmain.cpp(DealAdapterAddrChangeEvent:440)` |
| 91 | `f:\git\cutil-win\src\cutil_socket.c(cutil_socket_connect_timeout_IPv4Ex:484)` |
| 75 | `dllmain.cpp(StartWorkThread:610)` |
| 31 | `dllmain.cpp(StartWorkThread:639)` |
| 31 | `ZtpLoginRetFunc.cpp(SetLoginRet:206)` |
| 6 | `dllmain.cpp(TestInExToChange:137)` |
| 5 | `dllmain.cpp(TestInExToChange:132)` |
| 1 | `dllmain.cpp(StartWorkThread:570)` |
| 1 | `dllmain.cpp(StartWorkThread:578)` |

## IsaHelp.exe（347 处）

| 次数 | 源文件(函数:行) |
|---:|---|
| 25672 | `.\UsbEnum.cpp(EnumUsbInHubPorts:1458)` |
| 17549 | `HardInfo.cpp(GetHardInfoByName:52)` |
| 17504 | `HardInfo.cpp(GetHardInfoByName:358)` |
| 12529 | `ToolFuns.cpp(GetClientIpAddrFromSocket:1681)` |
| 12332 | `MsacCommon.cpp(GetDeviceInfo:89)` |
| 12328 | `MsacCommon.cpp(GetDeviceInfo:242)` |
| 12327 | `MsacCommon.cpp(GetDeviceInfo:90)` |
| 12317 | `MsacCommon.cpp(GetDeviceInfo:84)` |
| 10697 | `UploadFile.cpp(HttpGetProc:343)` |
| 9669 | `MsacAssAutoCheck.cpp(WorkingThread:1557)` |
| 9646 | `g:\chen_workdir\gitcode\cbb-cutil\cutil-win\src\cutil_network.c(cutil_network_AsmUdpRequest_IPv6:673)` |
| 9628 | `g:\chen_workdir\gitcode\cbb-cutil\cutil-win\src\cutil_network.c(cutil_network_AsmUdpRequest_IPv4:594)` |
| 8947 | `MsacAssSystemOperation.cpp(UserWndProc:198)` |
| 8176 | `MsacAssAutoCheck.cpp(IsTimeToSecurityCheck:2613)` |
| 8176 | `MsacAssAutoCheck.cpp(IsTimeToSecurityCheck:2617)` |
| 7935 | `MsacAssRuntimeCheck.cpp(MonitorNetCardChangeThread:707)` |
| 5538 | `InsPcapAndLoadDot1x.cpp(Update:604)` |
| 5537 | `InsPcapAndLoadDot1x.cpp(Update:420)` |
| 5532 | `InsPcapAndLoadDot1x.cpp(Update:595)` |
| 5190 | `UploadFile.cpp(HttpPost:536)` |
| 4692 | `ToolFuns.cpp(IsConnectServerOkEx:1301)` |
| 4499 | `f:\git\cutil-win\src\cutil_sysinfo.c(cutil_sysinfo_IsFirstRunAfterLogon:4100)` |
| 3720 | `f:\git\cutil-win\src\cutil_network.c(cutil_network_AsmUdpRequest_IPv6:673)` |
| 3716 | `f:\git\cutil-win\src\cutil_network.c(cutil_network_AsmUdpRequest_IPv4:594)` |
| 3523 | `f:\git\cutil-win\src\cutil_sysinfo.c(cutil_sysinfo_IsFirstRunAfterLogon:4120)` |
| 3473 | `MsacAssRuntimeCheck.cpp(MonitorNetCardChangeThread:705)` |
| 3408 | `MsacCommon.cpp(GetDeviceInfo:158)` |
| 3401 | `HardInfo.cpp(IsSysinfoGetOSVersion:1057)` |
| 3396 | `MsacCommon.cpp(GetHardwareID:530)` |
| 3395 | `MsacCommon.cpp(GetHardwareID:549)` |
| 3394 | `MsacCommon.cpp(GetIDSavePath:751)` |
| 3394 | `MsacCommon.cpp(GetHardwareID:415)` |
| 3394 | `MsacCommon.cpp(GetHardwareID:494)` |
| 3392 | `MsacCommon.cpp(GetHardwareID:720)` |
| 3392 | `MsacCommon.cpp(GetCurrentLogonUsers:1465)` |
| 3390 | `ToolFuns.cpp(IsConnectServerOkEx:1338)` |
| 3384 | `ToolFuns.cpp(GetClientIpAddrFromSocket:1694)` |
| 3381 | `f:\git\cutil-win\src\cutil_socket.c(cutil_socket_connect_timeout_IPv6Ex:568)` |
| 2360 | `ToolFuns.cpp(GetNetAdapterInfoFromIpEx:733)` |
| 1645 | `MsacAssRuntimeCheck.cpp(MonitorNetCardChangeThread:589)` |
| 1375 | `MsacAssRuntimeCheck.cpp(MonitorNetCardChangeThread:703)` |
| 1296 | `ToolFuns.cpp(IsConnectServerOkEx:1333)` |
| 1237 | `MsacAssShowIcon.cpp(ShowOrUpdateIcon_Old:1552)` |
| 1149 | `MsacAssShowIcon.cpp(ShowOrUpdateIcon_Old:1613)` |
| 1148 | `..\AsmAssistant\Interface.cpp(IsWin2000:3761)` |
| 1145 | `IsaHelp.c(WinMain:45)` |
| 1120 | `IsaTrayIcon.cpp(AddTrayIcon:122)` |
| 1089 | `HardInfo.cpp(IsFirstRunAfterLogonEx:942)` |
| 1086 | `IsaTrayIcon.cpp(RefreshTaskbarIcon:42)` |
| 1083 | `MsacAssRuntimeCheck.cpp(UnicastIpAddressChangeCallBack:507)` |
| 1048 | `Functions.cpp(GetAllAdapterDescriptionFor8021X:429)` |
| 995 | `IsaTrayIcon.cpp(RefreshTaskbarIcon:76)` |
| 993 | `IsaTrayIcon.cpp(RefreshTaskbarIcon:63)` |
| 988 | `IsaTrayIcon.cpp(RefreshTaskbarIcon:95)` |
| 987 | `f:\git\cutil-win\src\cutil_sysinfo.c(cutil_sysinfo_IsFirstRunAfterLogon:4105)` |
| 959 | `InsPcapAndLoadDot1x.cpp(Start:806)` |
| 954 | `..\AsmAssistant\Interface.cpp(AsmSetIpTTL:959)` |
| 954 | `..\AsmAssistant\Interface.cpp(SetIpv6TTL:924)` |
| 950 | `..\AsmAssistant\Interface.cpp(AsmSetIpTTL:967)` |
| 924 | `dllmain.cpp(DllMain:69)` |
| 860 | `MsacAssRuntimeCheck.cpp(MonitorNetCardChangeThread:701)` |
| 832 | `UploadFile.cpp(HttpGetProc:361)` |
| 798 | `MsacAssAutoCheck.cpp(Start:1356)` |
| 754 | `CommInterface.cpp(UpdateAssUI_Electron:883)` |
| 747 | `CommInterface.cpp(UpdateAssUI_Electron:772)` |
| 743 | `CommInterface.cpp(UpdateAssUIThread:1415)` |
| 742 | `MsacAssRuntimeCheck.cpp(UnicastIpAddressChangeCallBack:505)` |
| 717 | `HardInfo.cpp(GetHardInfoByName:249)` |
| 715 | `MsacAssAutoCheck.cpp(UpdateServerTimeThread:4928)` |
| 714 | `MsacAssAutoCheck.cpp(IsExplorerInfo:5320)` |
| 689 | `f:\git\cutil-win\src\cutil_zlib.c(cutil_unzip_extract_allfiles:731)` |
| 689 | `f:\git\cutil-win\src\cutil_zlib.c(cutil_unzip_extract_allfiles:736)` |
| 688 | `dllmain.cpp(ReleaseTrayMenuResource:139)` |
| 688 | `f:\git\cutil-win\src\cutil_zlib.c(cutil_unzip_extract_allfiles:768)` |
| 687 | `dllmain.cpp(DllMain:197)` |
| 681 | `MsacAssAutoCheck.cpp(IsExplorerInfo:5324)` |
| 668 | `dllmain.cpp(InitTrayIcon:216)` |
| 668 | `dllmain.cpp(InitResource:31)` |
| 668 | `dllmain.cpp(CreateTrayIconWnd:104)` |
| 656 | `Dot1xAuthInterface.cpp(ShowAssUI:1446)` |
| 655 | `Dot1xAuthInterface.cpp(ShowAssUI:1551)` |
| 653 | `Dot1xAuthInterface.cpp(ShowAssUI:1535)` |
| 603 | `MsacAssRuntimeCheck.cpp(NotifyDeviceInfoIfChange:466)` |
| 588 | `f:\git\cutil-win\src\cutil_file.c(cutil_file_GetPESubSystemNum:4011)` |
| 587 | `f:\git\cutil-win\src\cutil_file.c(cutil_file_GetPESubSystemNum:3940)` |
| 584 | `InsPcapAndLoadDot1x.cpp(PcapInstallEventProc:621)` |
| 584 | `MsacAssQosOpt.cpp(AsmSetDSCP:66)` |
| 574 | `InsPcapAndLoadDot1x.cpp(PcapInstallEventProc:611)` |
| 560 | `f:\git\cutil-win\src\cutil_file.c(cutil_file_GetVersionW:1903)` |
| 536 | `ExtModule.cpp(InitOneModule:25)` |
| 515 | `MsacAssConfigMgr.cpp(Init:40)` |
| 500 | `UploadFile.cpp(HttpPost:554)` |
| 498 | `MsacAssLog.cpp(Init:140)` |
| 498 | `MsacAssLog.cpp(SetLogFileInfo:72)` |
| 490 | `MsacCommon.cpp(GetNetworkInfoConnectdServer:1885)` |
| 490 | `MsacCommon.cpp(GetNetworkInfoConnectdServer:1886)` |
| 490 | `MsacCommon.cpp(GetNetworkInfoConnectdServer:1937)` |
| 482 | `MsacAssLog.cpp(SetDumpFileInfo:114)` |
| 471 | `dllmain.cpp(GetWebProtocolConfigFromServer:50)` |
| 468 | `f:\git\cutil-win\src\cutil_socket.c(cutil_socket_connect_timeout_IPv4Ex:484)` |
| 465 | `MsacAssRegisterMgr.cpp(Init:346)` |
| 463 | `MsacAssShowIcon.cpp(Init:133)` |
| 463 | `.\UsbEventMonitor.cpp(SartUsbEventMonitor:122)` |
| 461 | `MsacAssRuntimeCheck.cpp(Init:123)` |
| 457 | `MsacAssRegisterMgr.cpp(Init:280)` |
| 451 | `.\UAM_UAS.cpp(UAM_UAS_UserWork:164)` |
| 450 | `Functions.cpp(GetAllAdapterDescriptionFor8021X:422)` |
| 449 | `MsacAssShowIcon.cpp(SetAssStateBaseServer:1171)` |
| 440 | `.\UsbDeviceCtrl.cpp(Thread_ForbidUSBDevice:551)` |
| 437 | `MsacAssShowIcon.cpp(EventDoingThread:1988)` |
| 437 | `MsacAssRuntimeCheck.cpp(NotifyDeviceInfoIfChange:446)` |
| 436 | `MsacAssAutoCheck.cpp(Start:1369)` |
| 435 | `MsacAssShowIcon.cpp(ThreadUpdateIcon:195)` |
| 421 | `MsacAssAutoCheck.cpp(NoOperationTimeThread:5664)` |
| 421 | `MsacAssRuntimeCheck.cpp(MonitorNetCardAndGetDeviceInfo:2156)` |
| 417 | `MsacAssRuntimeCheck.cpp(NotifyDeviceInfoIfChange:464)` |
| 410 | `MsacAssAutoCheck.cpp(SleepRecoveryThread:5573)` |
| 409 | `MsacAssAutoCheck.cpp(SleepRecoveryThread:5605)` |
| 404 | `MsacAssAutoCheck.cpp(NoOperationTimeThread:5675)` |
| 404 | `MsacAssRuntimeCheck.cpp(NotifyDeviceInfoIfChange:375)` |

## LcfTerminalVist.dll（5 处）

| 次数 | 源文件(函数:行) |
|---:|---|
| 101969 | `LcfTerminalVist.cpp(TerminalVist_UpdatePolicy:266)` |
| 101759 | `LcfTerminalVist.cpp(TerminalVist_UpdatePolicy:271)` |
| 800 | `LcfTerminalVist.cpp(DllMain:75)` |
| 439 | `LcfTerminalVist.cpp(TerminalVist_UserWork:212)` |
| 351 | `LcfTerminalVist.cpp(TerminalVist_SystemWork:168)` |

## IsaSvcProtectServer.exe（13 处）

| 次数 | 源文件(函数:行) |
|---:|---|
| 51164 | `IsaSvcProtectServer.cpp(IsAssignServiceInstalled:553)` |
| 4479 | `IsaSvcProtectServer.cpp(ProtectWorkThread:432)` |
| 1021 | `f:\git\cutil-win\src\cutil_filedownload.c(cutil_download_HttpDownloadEx:482)` |
| 1021 | `AutoRepair.c(ThreadAutoRepair:187)` |
| 1020 | `f:\git\cutil-win\src\cutil_filedownload.c(cutil_download_HttpDownloadEx:501)` |
| 334 | `IsaSvcProtectServer.cpp(main:51)` |
| 334 | `IsaSvcProtectServer.cpp(ServiceMain:82)` |
| 331 | `IsaSvcProtectServer.cpp(ProtectWorkThread:372)` |
| 330 | `AutoRepair.c(ThreadAutoRepair:142)` |
| 126 | `AutoRepair.c(ThreadAutoRepair:285)` |
| 31 | `AutoRepair.c(ThreadAutoRepair:173)` |
| 30 | `f:\git\cutil-win\src\cutil_filedownload.c(cutil_download_HttpDownloadEx:452)` |
| 1 | `f:\git\cutil-win\src\cutil_filedownload.c(cutil_download_HttpDownloadEx:466)` |

## LcfDebugHelp.dll（35 处）

| 次数 | 源文件(函数:行) |
|---:|---|
| 21850 | `MoniterNetworkState.cpp(GetTracertRoute:310)` |
| 14654 | `MoniterNetworkState.cpp(GetTracertRoute:311)` |
| 4864 | `UploadAgentDump.cpp(ProcUploadDump:61)` |
| 3811 | `MoniterNetworkState.cpp(MoniterRouteTracertThread:910)` |
| 3706 | `MoniterNetworkState.cpp(GetTracertRoute:326)` |
| 2172 | `MoniterNetworkState.cpp(MoniterRouteTracertThread:911)` |
| 2152 | `MoniterNetworkState.cpp(GetTracertRoute:327)` |
| 920 | `DLLMain.cpp(DllMain:70)` |
| 775 | `MoniterNetworkState.cpp(GetTracertRoute:340)` |
| 358 | `DebugHelp.cpp(DebugHelp_SystemWork:139)` |
| 356 | `UploadAgentDump.cpp(ProcUploadDump:24)` |
| 346 | `MoniterNetworkState.cpp(CheckBaseModuleUpdateThread:1080)` |
| 336 | `DebugHelp.cpp(FileClearProc:206)` |
| 319 | `UploadAgentDump.cpp(GetFilesInDirectory:293)` |
| 316 | `UploadAgentDump.cpp(BackupLogFileThread:181)` |
| 294 | `UploadAgentDump.cpp(RemoveExcessFiles:326)` |
| 221 | `MoniterNetworkState.cpp(ClearIsaProxyThread:1293)` |
| 220 | `MoniterNetworkState.cpp(ClearIsaProxyThread:1266)` |
| 220 | `MoniterNetworkState.cpp(MoniterRouteTracertThread:886)` |
| 213 | `MoniterNetworkState.cpp(CheckBaseModuleUpdateThread:1079)` |
| 209 | `MoniterNetworkState.cpp(ClearIsaProxyThread:1260)` |
| 205 | `MoniterNetworkState.cpp(ClearIsaProxyThread:1236)` |
| 194 | `MoniterNetworkState.cpp(ClearIsaProxyThread:1252)` |
| 136 | `MoniterNetworkState.cpp(MoniterRouteTracertThread:887)` |
| 128 | `MoniterNetworkState.cpp(ClearIsaProxyThread:1262)` |
| 118 | `MoniterNetworkState.cpp(ClearIsaProxyThread:1256)` |
| 116 | `MoniterNetworkState.cpp(ClearIsaProxyThread:1249)` |
| 42 | `MoniterNetworkState.cpp(MoniterRouteTracertThread:953)` |
| 34 | `MoniterNetworkState.cpp(GetTracertRoute:341)` |
| 8 | `MoniterNetworkState.cpp(MoniterRouteTracertThread:977)` |
| 4 | `DebugHelp.cpp(FileClearProc:275)` |
| 2 | `MoniterNetworkState.cpp(MoniterRouteTracertThread:954)` |
| 2 | `MoniterNetworkState.cpp(MoniterRouteTracertThread:966)` |
| 2 | `MoniterNetworkState.cpp(ReportTraceRouteInfo:840)` |
| 1 | `MoniterNetworkState.cpp(GetTracertRoute:284)` |

## AsmDot1xClient.dll（18 处）

| 次数 | 源文件(函数:行) |
|---:|---|
| 8834 | `f:\git\cutil-win\src\cutil_network.c(cutil_network_AsmUdpRequest_IPv6:673)` |
| 7981 | `f:\git\cutil-win\src\cutil_network.c(cutil_network_AsmUdpRequest_IPv4:594)` |
| 5537 | `EapTtlsPlugin.cpp(UpdateEapTtlsPlugin:43)` |
| 5177 | `Update.cpp(UpdateThread:378)` |
| 4468 | `Update.cpp(UpdateConfigInitThread:127)` |
| 4449 | `Update.cpp(UpdateThread:369)` |
| 3240 | `Update.cpp(UpdateConfigInitThread:253)` |
| 963 | `DllMain.cpp(DllMain:62)` |
| 963 | `Main.cpp(StartDot1xClient:166)` |
| 602 | `Main.cpp(StartDot1xClient:239)` |
| 586 | `Main.cpp(StartDot1xClient:380)` |
| 359 | `SecurityLogon.cpp(IsCanInstallPlugin:25)` |
| 357 | `EapTtlsPlugin.cpp(InstallEapTtlsPlugin:87)` |
| 97 | `f:\git\cutil-win\src\cutil_filedownload.c(cutil_download_CurlDownloadEx:1729)` |
| 88 | `f:\git\cutil-win\src\cutil_filedownload.c(cutil_download_HttpDownloadEx:452)` |
| 48 | `Update.cpp(UpdateConfigInitThread:179)` |
| 40 | `Update.cpp(UpdateConfigInitThread:190)` |
| 10 | `Update.cpp(UpdateConfigInitThread:235)` |

## IsaDriver.dll（13 处）

| 次数 | 源文件(函数:行) |
|---:|---|
| 11164 | `IsaDriver.c(SetDriverPolicy:256)` |
| 10253 | `IsaDriver.c(UnNeedDriver:137)` |
| 6326 | `IsaDriver.c(UnNeed_IsdTdi:581)` |
| 3838 | `BreakNetwork.cpp(HostFirewallOpt:770)` |
| 3836 | `BreakNetwork.cpp(HostFirewallOpt:763)` |
| 1019 | `IsaDriver.c(UnNeed_IsdUsb:516)` |
| 988 | `DLLMain.c(DllMain:41)` |
| 785 | `BreakNetwork.cpp(DrvIsBreakNetwork:443)` |
| 536 | `f:\git\cutil-win\src\cutil_sysinfo.c(cutil_sysinfo_IsFirstRunAfterLogon:4100)` |
| 356 | `TerminalExchangeVisit.cpp(IsaTerminalExchangeVisit:173)` |
| 332 | `f:\git\cutil-win\src\cutil_sysinfo.c(cutil_sysinfo_IsFirstRunAfterLogon:4105)` |
| 204 | `f:\git\cutil-win\src\cutil_sysinfo.c(cutil_sysinfo_IsFirstRunAfterLogon:4120)` |
| 59 | `f:\git\cutil-win\src\cutil_reg.c(cutil_reg_DeleteKeyA:372)` |

## LcfAssetMangage.dll（63 处）

| 次数 | 源文件(函数:行) |
|---:|---|
| 24300 | `SoftwareAssets.cpp(GetChangedSoftInfo:1123)` |
| 1247 | `AssetManage.cpp(Policy_ReportAssetInfoThread:136)` |
| 817 | `DLLMain.cpp(DllMain:70)` |
| 640 | `HardwareAssets.cpp(ReportChangedHardInfoToServer:2264)` |
| 456 | `AssetManage.cpp(AssetManage_UserWork:332)` |
| 455 | `SoftwareAssets.cpp(ReportChangedSoftInfoToServer:1205)` |
| 352 | `AssetManage.cpp(AssetManage_SystemWork:197)` |
| 329 | `AssetsComFun.cpp(SleepSomeTime:145)` |
| 316 | `AssetManage.cpp(AssetManage_SystemWork:318)` |
| 293 | `AssetManage.cpp(AssetManage_SystemWork:307)` |
| 293 | `AssetManage.cpp(AssetManage_SystemWork:310)` |
| 236 | `SoftwareAssets.cpp(GetChangedSoftInfo:1164)` |
| 218 | `SoftwareAssets.cpp(ReportSoftInstalledToServer:576)` |
| 194 | `HardwareAssets.cpp(MatchAndGetSerialNumberNVMe:2885)` |
| 194 | `HardwareAssets.cpp(MatchAndGetSerialNumberNVMe:2901)` |
| 193 | `HardwareAssets.cpp(GetChangedHardInfo:1830)` |
| 175 | `f:\git\cutil-win\src\cutil_filedownload.c(InitLibcurl:177)` |
| 145 | `HardwareAssets.cpp(ReportHardInfoToServer:2064)` |
| 124 | `AssetsComFun.cpp(SleepSomeTime:159)` |
| 121 | `AssetsComFun.cpp(IsLocalServerFileExist:300)` |
| 115 | `AssetsComFun.cpp(SleepSomeTime:176)` |
| 96 | `HardwareAssets.cpp(ReportHardInfoToServer:2179)` |
| 96 | `HardwareAssets.cpp(ReportHardInfoToServer:2185)` |
| 96 | `HardwareAssets.cpp(ReportHardInfoToServer:2187)` |
| 91 | `AssetsComFun.cpp(SleepSomeTime:171)` |
| 60 | `HardwareAssets.cpp(GetChangedHardInfo:2005)` |
| 58 | `HardwareAssets.cpp(ReportHardInfoToServer:2095)` |
| 55 | `SoftwareAssets.cpp(ReportSoftInstalledToServer:549)` |
| 42 | `SoftwareAssets.cpp(ReportSoftInstalledToServer:751)` |
| 40 | `f:\git\cutil-win\src\cutil_filedownload.c(cutil_download_gmssl_CurlDownloadFileEx:1740)` |
| 40 | `f:\git\cutil-win\src\cutil_filedownload.c(cutil_download_CurlDownloadExA:1495)` |
| 40 | `SoftwareAssets.cpp(ReportSoftInstalledToServer:760)` |
| 40 | `SoftwareAssets.cpp(ReportSoftInstalledToServer:762)` |
| 40 | `SoftwareAssets.cpp(ReportSoftInstalledToServer:767)` |
| 39 | `f:\git\cutil-win\src\cutil_filedownload.c(cutil_download_HttpDownloadEx:572)` |
| 38 | `AssetsComFun.cpp(IsLocalServerFileExist:262)` |
| 29 | `SoftwareAssets.cpp(GetChangedSoftInfo:1027)` |
| 22 | `AssetManage.cpp(AssetManage_SystemWork:287)` |
| 19 | `SoftwareAssets.cpp(ReportSoftInstalledToServer:572)` |
| 17 | `SoftwareAssets.cpp(GetChangedSoftInfo:1151)` |
| 17 | `SoftwareAssets.cpp(ReportSoftInstalledToServer:819)` |
| 7 | `AssetsComFun.cpp(IsFirstGetSoftHardInfo:507)` |
| 7 | `AssetManage.cpp(AssetManage_SystemWork:295)` |
| 3 | `HardwareAssets.cpp(ReportHardInfoToServer:2085)` |
| 3 | `HardwareAssets.cpp(GetChangedHardInfo:1824)` |
| 3 | `HardwareAssets.cpp(GetChangedHardInfo:1818)` |
| 2 | `SoftwareAssets.cpp(ReportSoftInstalledToServer:844)` |
| 2 | `HardwareAssets.cpp(GetChangedHardInfo:1893)` |
| 2 | `SoftwareAssets.cpp(ReportSoftInstalledToServer:757)` |
| 1 | `AssetManage.cpp(AssetManage_SystemWork:240)` |
| 1 | `SoftwareAssets.cpp(GetChangedSoftInfo:950)` |
| 1 | `SoftwareAssets.cpp(GetChangedSoftInfo:951)` |
| 1 | `SoftwareAssets.cpp(ReportSoftInstalledToServer:570)` |
| 1 | `SoftwareAssets.cpp(ReportSoftInstalledToServer:775)` |
| 1 | `AssetManage.cpp(AssetManage_SystemWork:246)` |
| 1 | `HardwareAssets.cpp(GetChangedHardInfo:1751)` |
| 1 | `HardwareAssets.cpp(GetChangedHardInfo:1752)` |
| 1 | `HardwareAssets.cpp(ReportHardInfoToServer:2082)` |
| 1 | `HardwareAssets.cpp(GetHardInfoByType:3769)` |
| 1 | `HardwareAssets.cpp(CombineHardInfo:1484)` |
| 1 | `HardwareAssets.cpp(GetChangedHardInfo:1731)` |
| 1 | `HardwareAssets.cpp(ReportHardInfoToServer:2073)` |
| 1 | `AssetsComFun.cpp(IsLocalServerFileExist:304)` |

## LcfCriticalResourceProtect.dll（23 处）

| 次数 | 源文件(函数:行) |
|---:|---|
| 4318 | `Common.cpp(IsNeedForbidAccess:147)` |
| 4318 | `SystemWork.cpp(CriticalResProtect_SystemWork:364)` |
| 4315 | `SystemWork.cpp(CriticalResProtect_SystemWork:294)` |
| 4315 | `SystemWork.cpp(CriticalResProtect_SystemWork:338)` |
| 3609 | `SystemWork.cpp(CriticalResProtect_SystemWork:300)` |
| 1563 | `Common.cpp(GetEventFromNameForUser:68)` |
| 1074 | `SystemWork.cpp(UpdateCriticalResProtectPolicy:386)` |
| 568 | `LcfCriticalResourceProtect.cpp(DllMain:83)` |
| 513 | `SystemWork.cpp(CriticalResProtect_SystemWork:335)` |
| 223 | `UserWork.cpp(CriticalResProtect_UserWork:152)` |
| 195 | `SystemWork.cpp(CriticalResProtect_SystemWork:309)` |
| 188 | `Common.cpp(GetPolicyItem:122)` |
| 142 | `SystemWork.cpp(MonitorRegChange:174)` |
| 136 | `SystemWork.cpp(CriticalResProtect_SystemWork:270)` |
| 136 | `SystemWork.cpp(SetIPSecPolicy:92)` |
| 135 | `SystemWork.cpp(CriticalResProtect_SystemWork:233)` |
| 135 | `SystemWork.cpp(SetIPSecPolicy:86)` |
| 132 | `SystemWork.cpp(MonitorRegChange:155)` |
| 33 | `LcfCriticalResourceProtect.cpp(CriticalResProtect_Remove:226)` |
| 31 | `LcfCriticalResourceProtect.cpp(DllMain:93)` |
| 14 | `SystemWork.cpp(MonitorRegChange:192)` |
| 6 | `UserWork.cpp(UpdatePolicyInfo:145)` |
| 3 | `SystemWork.cpp(MonitorRegChange:216)` |

## LcfAssistant.dll（32 处）

| 次数 | 源文件(函数:行) |
|---:|---|
| 10279 | `AsmAssLoader.cpp(MonitorAuthModule:2343)` |
| 4063 | `AsmAssLoader.cpp(LoadAsmAss:90)` |
| 847 | `DLLMain.cpp(DllMain:72)` |
| 847 | `AsmAssLoader.cpp(LoadAsmAss:66)` |
| 821 | `AsmAssLoader.cpp(LoadAsmAss:94)` |
| 761 | `AsmAssLoader.cpp(LoadAsmAss:118)` |
| 755 | `AsmAssLoader.cpp(LoadAsmAss:123)` |
| 752 | `AsmAssLoader.cpp(LoadAsmAss:114)` |
| 676 | `AsmAssLoader.cpp(DetectServerDomainIPChangeThread:2274)` |
| 488 | `CommInterface.cpp(AsmAssLoader_UserWork:195)` |
| 485 | `CommInterface.cpp(AsmAssLoader_UserWork:203)` |
| 357 | `AsmAssLoader.cpp(LoadListenSystemOperation:263)` |
| 357 | `AsmAssLoader.cpp(LoadListenSystemOperation:267)` |
| 355 | `AsmAssLoader.cpp(LoadListenSystemOperation:236)` |
| 354 | `AsmAssLoader.cpp(LoadListenSystemOperation:294)` |
| 350 | `AsmAssLoader.cpp(LoadListenSystemOperation:290)` |
| 342 | `CommInterface.cpp(AsmAssLoader_SystemWork:140)` |
| 342 | `AsmAssLoader.cpp(LoadListenSystemOperation:299)` |
| 335 | `AsmAssLoader.cpp(DetectServerDomainIPChangeThread:2246)` |
| 334 | `AsmAssLoader.cpp(AsmServerDetectThread:403)` |
| 328 | `AsmAssLoader.cpp(ForceVlanServerDetectThread:2076)` |
| 324 | `AsmAssLoader.cpp(MonitorAuthModule:2333)` |
| 281 | `f:\git\cutil-win\src\cutil_network.c(cutil_network_AsmUdpRequest_IPv4:594)` |
| 281 | `f:\git\cutil-win\src\cutil_network.c(cutil_network_AsmUdpRequest_IPv6:673)` |
| 281 | `AsmAssLoader.cpp(ForceVlanServerDetectThread:2116)` |
| 208 | `f:\git\cutil-win\src\cutil_network.c(cutil_network_PingTestEx:280)` |
| 71 | `AsmAssLoader.cpp(SetServerIpEx:2041)` |
| 71 | `AsmAssLoader.cpp(AsmServerSwitchExWithServerID:1767)` |
| 71 | `AsmAssLoader.cpp(AsmServerSwitchExWithServerID:1929)` |
| 66 | `AsmAssLoader.cpp(AsmServerSwitchEx:1081)` |
| 66 | `AsmAssLoader.cpp(AsmServerSwitchExThread:2011)` |
| 1 | `AsmAssLoader.cpp(AsmServerDetectThread:419)` |

## ThirdLinkageModule.dll（16 处）

| 次数 | 源文件(函数:行) |
|---:|---|
| 10700 | `UserWork.cpp(ThirdLinkage_UserWork:88)` |
| 1670 | `UserWork.cpp(GetThirdLinkageMenu:230)` |
| 1668 | `UserWork.cpp(GetThirdLinkageMenu:266)` |
| 1501 | `UserWork.cpp(SetSDCMsg:607)` |
| 989 | `SystemWork.cpp(ThirdLinkage_SystemWork:51)` |
| 960 | `ThirdLinkageModule.cpp(DllMain:80)` |
| 796 | `SystemWork.cpp(ThirdLinkageWork_NotifyThread:289)` |
| 720 | `UserWork.cpp(ThirdLinkage_UserWork:106)` |
| 695 | `UserWork.cpp(ThirdLinkage_UserWork:92)` |
| 595 | `UserWork.cpp(ThirdLinkage_UserWork:34)` |
| 594 | `UserWork.cpp(CreateSDCInstallEvent:555)` |
| 575 | `UserWork.cpp(ThirdLinkage_UserWork:75)` |
| 572 | `UserWork.cpp(CreateSDCInstallEvent:530)` |
| 333 | `SystemWork.cpp(ThirdLinkage_SystemWork:14)` |
| 258 | `UserWork.cpp(ThirdLinkage_UserWork:97)` |
| 13 | `SystemWork.cpp(ThirdLinkage_SystemWork:59)` |

## ConnOut.dll（13 处）

| 次数 | 源文件(函数:行) |
|---:|---|
| 10571 | `ConnOut.cpp(NetworkConnDetection:2759)` |
| 2257 | `ConnOut.cpp(ControlPacketFilter:863)` |
| 2250 | `ConnOut.cpp(ControlPacketFilter:853)` |
| 2125 | `ConnOut.cpp(UpdatePolicy_ConnectOut:1059)` |
| 1057 | `ConnOut.cpp(ConnOut_UserWork:489)` |
| 826 | `DLLMain.cpp(DllMain:70)` |
| 797 | `DnsGuard.cpp(UpdatePolicy_DnsGuard:103)` |
| 711 | `ConnOut.cpp(ConnOut_UserWork:491)` |
| 699 | `ConnOut.cpp(ConnOut_SystemWork:415)` |
| 453 | `ConnOut.cpp(ConnOut_UserWork:456)` |
| 353 | `ConnOut.cpp(ConnOut_SystemWork:390)` |
| 353 | `ConnOut.cpp(Monitor_ConnDetection_Thread:2808)` |
| 1 | `DnsGuard.cppay.dll] SystemWork.cpp(UpdateSoftGatewayPolicyProc:151)` |

## UAM.dll（22 处）

| 次数 | 源文件(函数:行) |
|---:|---|
| 5026 | `.\SystemMode.cpp(IsNeedReportNSUsbDevice:1730)` |
| 5018 | `.\SystemMode.cpp(checkIfUsbDeviceChange:137)` |
| 834 | `.\DLLMain.cpp(DllMain:70)` |
| 722 | `.\SystemMode.cpp(SystemMode:319)` |
| 704 | `.\SystemMode.cpp(Update_SPolicy_UsbClassCtrl:459)` |
| 595 | `.\SystemMode.cpp(Update_Policy_UsbDeviceCtrl:775)` |
| 498 | `.\SystemMode.cpp(Update_Policy_UsbPlugAudit:948)` |
| 473 | `.\UAM.cpp(UAM_UserWork:163)` |
| 356 | `.\SystemMode.cpp(SystemMode:260)` |
| 352 | `..\..\src\Cutil_Sysinfo.c(cutil_sysinfo_IsFirstRunAfterLogon:4100)` |
| 352 | `.\SystemMode.cpp(SystemMode:306)` |
| 351 | `.\UAM.cpp(UAM_SystemWork:146)` |
| 351 | `.\SystemMode.cpp(SystemMode:271)` |
| 350 | `.\SystemMode.cpp(Update_SPolicy_UsbClassCtrl:414)` |
| 348 | `.\SystemMode.cpp(SystemMode:337)` |
| 326 | `..\..\src\Cutil_Sysinfo.c(cutil_sysinfo_IsFirstRunAfterLogon:4105)` |
| 325 | `.\SystemMode.cpp(RestartUsbDeviceToDevcon:2016)` |
| 71 | `..\..\src\Cutil_FileDownload.c(cutil_download_CurlDownloadEx:1729)` |
| 69 | `.\SystemMode.cpp(Update_UsbException:1449)` |
| 63 | `..\..\src\Cutil_FileDownload.c(cutil_download_HttpDownloadEx:452)` |
| 26 | `..\..\src\Cutil_Sysinfo.c(cutil_sysinfo_IsFirstRunAfterLogon:4120)` |
| 19 | `.\SystemMode.cpp(InitUsbExcepitonFromSpecialConfig:2075)` |

## LcfBusinessServerProtection.dll（13 处）

| 次数 | 源文件(函数:行) |
|---:|---|
| 6116 | `PcapCapturePacket.cpp(MonitorVistingServerIpTimeOutThread:460)` |
| 5552 | `UpdateSecurityProtectPolicy.cpp(UpdateServerIpListThread:72)` |
| 798 | `DLLMain.cpp(DllMain:70)` |
| 446 | `BusinessServerProtection.cpp(BusinessServerProtection_UserWork:148)` |
| 439 | `PcapCapturePacket.cpp(MonitorVistingServerIpTimeOutThread:444)` |
| 434 | `UpdateSecurityProtectPolicy.cpp(UpdateServerIpListThread:29)` |
| 429 | `UpdateSecurityProtectPolicy.cpp(UpdateFilterPolicyThread:201)` |
| 392 | `f:\git\cutil-win\src\cutil_filedownload.c(cutil_download_CurlDownloadEx:1729)` |
| 318 | `f:\git\cutil-win\src\cutil_filedownload.c(cutil_download_HttpDownloadEx:452)` |
| 318 | `UpdateSecurityProtectPolicy.cpp(UpdateServerIpListThread:56)` |
| 318 | `BaseFunction.cpp(FileToBuf:22)` |
| 72 | `f:\git\cutil-win\src\cutil_filedownload.c(cutil_download_HttpDownloadEx:482)` |
| 72 | `f:\git\cutil-win\src\cutil_filedownload.c(cutil_download_HttpDownloadEx:501)` |

## LcfHostFirewall.dll（11 处）

| 次数 | 源文件(函数:行) |
|---:|---|
| 4024 | `HostFirewall.cpp(UpdateHostfirewallConfigProc:610)` |
| 3404 | `HostFirewall.cpp(UpdateHostfirewallConfigProc:722)` |
| 2260 | `HostFirewall.cpp(HostFirewall_SystemWork:280)` |
| 970 | `DLLMain.cpp(DllMain:70)` |
| 433 | `HostFirewall.cpp(UpdateHostfirewallConfigProc:640)` |
| 432 | `HostFirewall.cpp(UpdateHostfirewallConfigProc:882)` |
| 428 | `HostFirewall.cpp(UpdateHostfirewallConfigProc:849)` |
| 356 | `f:\git\cutil-win\src\cutil_sysinfo.c(cutil_sysinfo_IsFirstRunAfterLogon:4100)` |
| 345 | `HostFirewall.cpp(HostFirewall_SystemWork:196)` |
| 331 | `f:\git\cutil-win\src\cutil_sysinfo.c(cutil_sysinfo_IsFirstRunAfterLogon:4105)` |
| 28 | `f:\git\cutil-win\src\cutil_sysinfo.c(cutil_sysinfo_IsFirstRunAfterLogon:4120)` |

## SecurityProtection.dll（8 处）

| 次数 | 源文件(函数:行) |
|---:|---|
| 1094 | `DhcpGuard.cpp(DhcpGuard_UserWork:208)` |
| 1071 | `DhcpGuard.cpp(DhcpGuard_SystemWork:160)` |
| 841 | `DhcpGuard.cpp(UpdatePolicy_Dhcp:291)` |
| 818 | `DLLMain.cpp(DllMain:70)` |
| 691 | `DhcpGuard.cpp(DhcpGuard_SystemWork:162)` |
| 683 | `DhcpGuard.cpp(DhcpGuard_UserWork:210)` |
| 460 | `DhcpGuard.cpp(DhcpGuard_UserWork:196)` |
| 352 | `DhcpGuard.cpp(DhcpGuard_SystemWork:142)` |

## LcfSoftAccessControlGateway.dll（6 处）

| 次数 | 源文件(函数:行) |
|---:|---|
| 2079 | `SystemWork.cpp(UpdateSoftGatewayPolicyProc:151)` |
| 1029 | `SystemWork.cpp(SoftGateway_SystemWork:63)` |
| 795 | `LcfSoftAccessControlGateway.cpp(DllMain:79)` |
| 435 | `UserWork.cpp(SoftGateway_UserWork:8)` |
| 353 | `SystemWork.cpp(SoftGateway_SystemWork:18)` |
| 42 | `SystemWork.cpp(UpdateSoftGatewayPolicy:284)` |

## LcfRunTimeCheck.dll（9 处）

| 次数 | 源文件(函数:行) |
|---:|---|
| 931 | `LcfRunTimeCheck.cpp(DllMain:72)` |
| 568 | `CheckInternetConfig.cpp(MoniterInternetConfigThread:127)` |
| 516 | `CheckASW.cpp(CheckASW_UserWork:387)` |
| 509 | `CheckOffline.cpp(CheckOffline_UserWork:132)` |
| 509 | `ClientProcessMonitor.cpp(ClientProcessMonitor_UserWork:140)` |
| 489 | `PatchAutoRepairDaemon.cpp(PatchAutoRepairDaemon_UserWork:217)` |
| 487 | `CheckInternetConfig.cpp(CheckInternetConfig_UserWork:116)` |
| 344 | `ClientProcessMonitor.cpp(ClientProcessMonitor_SystemWork:124)` |
| 330 | `CheckInternetConfig.cpp(CheckInternetConfig_SystemWork:106)` |

## AsmAuthClient.dll（17 处）

| 次数 | 源文件(函数:行) |
|---:|---|
| 378 | `Dot1xAuthInterface.cpp(ShowAssUI:1689)` |
| 378 | `g:\chen_workdir\gitcode\cbb-cutil\cutil-win\src\cutil_process.c(cutil_process_get_explorer_token_by_session:958)` |
| 377 | `g:\chen_workdir\gitcode\cbb-cutil\cutil-win\src\cutil_process.c(cutil_process_get_explorer_token_by_session:944)` |
| 368 | `g:\chen_workdir\gitcode\cbb-cutil\cutil-win\src\cutil_process.c(cutil_process_CreateProcessAsExplorerA:3125)` |
| 273 | `Dot1xAuthInterface.cpp(ShowAssUI:1683)` |
| 273 | `f:\git\cutil-win\src\cutil_process.c(cutil_process_get_explorer_token_by_session:934)` |
| 272 | `f:\git\cutil-win\src\cutil_process.c(cutil_process_get_explorer_token_by_session:948)` |
| 239 | `CommInterface.cpp(UpdateAssUIThread:1387)` |
| 217 | `f:\git\cutil-win\src\cutil_process.c(cutil_process_CreateProcessAsExplorerA:3115)` |
| 145 | `CommInterface.cpp(OpenHtmlPage:269)` |
| 117 | `CommInterface.cpp(UpdateAssUIThread:1327)` |
| 51 | `f:\git\cutil-win\src\cutil_process.c(cutil_process_get_explorer_token_by_session:953)` |
| 51 | `f:\git\cutil-win\src\cutil_process.c(cutil_process_CreateProcessAsExplorerA:3059)` |
| 6 | `g:\chen_workdir\gitcode\cbb-cutil\cutil-win\src\cutil_process.c(cutil_process_get_explorer_token_by_session:963)` |
| 6 | `g:\chen_workdir\gitcode\cbb-cutil\cutil-win\src\cutil_process.c(cutil_process_CreateProcessAsExplorerA:3069)` |
| 3 | `CommInterface.cpp(OpenHtmlPage:224)` |
| 1 | `CommInterface.cpp(UpdateAssUIThread:1336)` |

## LcfProcessWarden.dll（16 处）

| 次数 | 源文件(函数:行) |
|---:|---|
| 978 | `LcfProcessWarden.cpp(DllMain:64)` |
| 607 | `ProcessWarden.cpp(ProcessWarden_UserWork:141)` |
| 596 | `f:\git\cutil-win\src\cutil_process.c(cutil_process_get_token_by_session:732)` |
| 592 | `f:\git\cutil-win\src\cutil_process.c(cutil_process_get_token_by_session:789)` |
| 6 | `f:\git\cutil-win\src\cutil_undoc.c(Cutil_Undoc_NtQuerySystemInformation:52)` |
| 3 | `f:\git\cutil-win\src\cutil_process.c(cutil_process_get_token_by_session:848)` |
| 3 | `f:\git\cutil-win\src\cutil_process.c(cutil_process_get_explorer_token_by_session:934)` |
| 3 | `f:\git\cutil-win\src\cutil_process.c(GetBestFitExplorerID:662)` |
| 3 | `f:\git\cutil-win\src\cutil_process.c(cutil_process_get_id_by_name_exW:515)` |
| 3 | `f:\git\cutil-win\src\cutil_process.c(cutil_process_get_explorer_token_by_session:948)` |
| 3 | `f:\git\cutil-win\src\cutil_process.c(cutil_process_get_explorer_token_by_session:953)` |
| 3 | `f:\git\cutil-win\src\cutil_process.c(cutil_process_get_token_by_session:908)` |
| 3 | `f:\git\cutil-win\src\cutil_process.c(cutil_process_get_token_by_session:912)` |
| 1 | `f:\git\cutil-win\src\cutil_process.c(cutil_process_get_id_by_nameW:318)` |
| 1 | `ProcessWarden.cpp(CreateProShellAsUser:265)` |
| 1 | `ProcessWarden.cpp(ProcessWarden_UserWork:213)` |

## MsacCheckWiFi.dll（5 处）

| 次数 | 源文件(函数:行) |
|---:|---|
| 676 | `MsacCheckWiFi.cpp(EvtMon:447)` |
| 646 | `MsacCheckWiFi.cpp(SetWiFiWhiteSsIDList:319)` |
| 550 | `MsacCheckWiFi.cpp(EvtMon:455)` |
| 422 | `MsacCheckWiFi.cpp(Startup:541)` |
| 231 | `MsacCheckWiFi.cpp(__chkInterface:237)` |

## LcfFirewallPolicy.dll（4 处）

| 次数 | 源文件(函数:行) |
|---:|---|
| 797 | `DLLMain.cpp(DllMain:70)` |
| 694 | `FirewallPolicy.cpp(UpdatePolicy_Firewall:184)` |
| 557 | `FirewallPolicy.cpp(UpdatePolicy_Firewall:190)` |
| 354 | `FirewallPolicy.cpp(FirewallPolicy_SystemWork:144)` |

## LcfProbeAgent.dll（3 处）

| 次数 | 源文件(函数:行) |
|---:|---|
| 980 | `DLLMain.cpp(DllMain:70)` |
| 621 | `ProbeAgent.cpp(ProbeAgent_UserWork:162)` |
| 355 | `ProbeAgent.cpp(ProbeAgent_SystemWork:150)` |

## LcfPersistentSecurityCheck.dll（4 处）

| 次数 | 源文件(函数:行) |
|---:|---|
| 788 | `LcfPersistentSecurityCheck.cpp(DllMain:79)` |
| 428 | `UserWork.cpp(PersistentSecCheck_UserWork:28)` |
| 386 | `UserWork.cpp(PersistentSecCheck_UserWork:57)` |
| 351 | `SystemWork.cpp(PersistentSecCheck_SystemWork:8)` |

## LcfSoftMsgDistribute.dll（3 处）

| 次数 | 源文件(函数:行) |
|---:|---|
| 946 | `DLLMain.cpp(DllMain:70)` |
| 590 | `SoftMsgDistribute.cpp(SoftMsgDistribute_UserWork:172)` |
| 358 | `SoftMsgDistribute.cpp(SoftMsgDistribute_SystemWork:132)` |

## LcfGrayUpdate.dll（3 处）

| 次数 | 源文件(函数:行) |
|---:|---|
| 960 | `LcfGrayUpdate.cpp(DllMain:98)` |
| 547 | `LcfGrayUpdate.cpp(GrayUpdate_UserWork:226)` |
| 329 | `LcfGrayUpdate.cpp(GrayUpdate_SystemWork:204)` |

## LcfRemoteTerminal.dll（2 处）

| 次数 | 源文件(函数:行) |
|---:|---|
| 812 | `e:\work\gitcode\windows_src\func\lcfremoteterminal\lcfremoteterminal\dllmain.cpp(DllMain:82)` |
| 807 | `e:\work\gitcode\windows_src\func\lcfremoteterminal\lcfremoteterminal\remoteterminalmanage.cpp(RemoteTerminalManage:127)` |

## LcfUpdateDot1xModule.dll（2 处）

| 次数 | 源文件(函数:行) |
|---:|---|
| 962 | `LcfUpdateDot1xModule.cpp(DllMain:74)` |
| 358 | `UpdateDo1xModule.cpp(UpdateDot1xModule_SystemWork:166)` |

## MsacFileApi.dll（4 处）

| 次数 | 源文件(函数:行) |
|---:|---|
| 489 | `DllMain.cpp(ReadStrFromFile:132)` |
| 363 | `DllMain.cpp(DllMain:42)` |
| 151 | `DllMain.cpp(ReadStrFromFile:117)` |
| 15 | `DllMain.cpp(DeleteOneFile:239)` |

## LcfGatwayMacBind.dll（1 处）

| 次数 | 源文件(函数:行) |
|---:|---|
| 968 | `DllMain.cpp(DllMain:62)` |

## LcfP2PSeedTask.exe（1 处）

| 次数 | 源文件(函数:行) |
|---:|---|
| 527 | `LcfP2PSeedTask.cpp(AddToWindowsFirewall:237)` |

## AsmAnalyzeTool.exe（29 处）

| 次数 | 源文件(函数:行) |
|---:|---|
| 5 | `..\..\src\Cutil_File.c(cutil_file_GetPESubSystemNum:3510)` |
| 3 | `..\..\src\Cutil_File.c(cutil_file_GetPESubSystemNum:3581)` |
| 2 | `.\Function.cpp(CreateOneProcess:1545)` |
| 2 | `.\Function.cpp(CreateOneProcess:1586)` |
| 2 | `..\..\src\Cutil_File.c(cutil_file_GetPESubSystemNum:3520)` |
| 2 | `.\Function.cpp(IsWin32Console:1319)` |
| 1 | `.\MutilThreadStart.cpp(AsmBaseInformation:1527)` |
| 1 | `.\Function.cpp(GetAssitantState:2084)` |
| 1 | `.\MutilThreadStart.cpp(AsmBaseInformation:1550)` |
| 1 | `.\MutilThreadStart.cpp(AsmBaseInformation:1567)` |
| 1 | `.\MutilThreadStart.cpp(AsmBaseInformation:1581)` |
| 1 | `.\subFunction.cpp(AssPortState:6362)` |
| 1 | `.\MutilThreadStart.cpp(AsmBaseInformation:1596)` |
| 1 | `.\MutilThreadStart.cpp(AsmBaseInformation:1609)` |
| 1 | `.\MutilThreadStart.cpp(AsmBaseInformation:1628)` |
| 1 | `.\MutilThreadStart.cpp(AsmBaseInformation:1674)` |
| 1 | `.\subFunction.cpp(GetClientIpAddr:5428)` |
| 1 | `.\MutilThreadStart.cpp(AsmBaseInformation:1827)` |
| 1 | `.\MutilThreadStart.cpp(AsmBaseInformation:1842)` |
| 1 | `.\MutilThreadStart.cpp(AsmBaseInformation:1869)` |
| 1 | `.\MutilThreadStart.cpp(AsmBaseInformation:1883)` |
| 1 | `.\MutilThreadStart.cpp(AsmBaseInformation:1924)` |
| 1 | `.\MutilThreadStart.cpp(AsmBaseInformation:1944)` |
| 1 | `.\subFunction.cpp(GetNatLableState:6189)` |
| 1 | `.\MutilThreadStart.cpp(AsmBaseInformation:1961)` |
| 1 | `.\MutilThreadStart.cpp(AsmBaseInformation:1976)` |
| 1 | `.\MutilThreadStart.cpp(GetMsepInstallStatus:2301)` |
| 1 | `.\MutilThreadStart.cpp(GetMsepRunStatus:2344)` |
| 1 | `.\MutilThreadStart.cpp(showSoftwareList:720)` |

## AsmUnzip.exe（3 处）

| 次数 | 源文件(函数:行) |
|---:|---|
| 8 | `f:\git\cutil-win\src\cutil_zlib.c(cutil_unzip_extract_allfiles:731)` |
| 8 | `f:\git\cutil-win\src\cutil_zlib.c(cutil_unzip_extract_allfiles:736)` |
| 8 | `f:\git\cutil-win\src\cutil_zlib.c(cutil_unzip_extract_allfiles:768)` |

## IsaSetup.exe（5 处）

| 次数 | 源文件(函数:行) |
|---:|---|
| 1 | `IsaSetup.cpp(WinMain:57)` |
| 1 | `Setup.cpp(Run_Remove:1210)` |
| 1 | `Setup.cpp(Run_Remove:1241)` |
| 1 | `dllmain.cpp(DllMain:189)` |
| 1 | `Setup.cpp(Run_Remove:1247)` |
