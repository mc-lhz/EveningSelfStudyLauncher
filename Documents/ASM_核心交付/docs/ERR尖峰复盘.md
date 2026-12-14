# ERR 尖峰复盘（2026-10-23 / 2026-11-19）

> 两天 ERR 各 3 万+，远超日常 6–8 千。以下为按模块/源码位置/小时分布的拆解。

## 2026-10-23（ERR 1535）

**按小时分布**：07=97 08=143 09=184 10=150 11=122 12=237 13=67 14=146 15=127 16=119 17=121 18=22

| 次数 | 模块 |
|---:|---|
| 618 | `IsaSvcProtectServer.exe` |
| 268 | `IsaHelp.exe` |
| 192 | `ThirdLinkageModule.dll` |
| 150 | `LcfBusinessServerProtection.dll` |
| 114 | `ConnOut.dll` |
| 110 | `IsaManage.dll` |
| 59 | `AsmDot1xClient.dll` |
| 7 | `MsacCheckWiFi.dll` |
| 5 | `LcfGrayUpdate.dll` |
| 5 | `UAM.dll` |
| 4 | `ZtpModuleFunc.dll` |
| 2 | `AsmAnalyzeTool.exe` |
| 1 | `LcfSoftAccessControlGateway.dll` |

| 次数 | 源码位置 | 样本 |
|---:|---|---|
| 557 | `IsaSvcProtectServer.cpp(IsAssignServiceInstalled:553)` | ERR 2026-10-23 07:47:56.432 5116(5992) [IsaSvcProtectServer.exe] IsaSvcProtectServer.cpp(IsAssignServiceInstalled:553) ------OpenService:[IsaSvc_Exe]  |
| 116 | `UserWork.cpp(ThirdLinkage_UserWork:88)` | ERR 2026-10-23 07:53:08.152 9564(9836) [ThirdLinkageModule.dll] UserWork.cpp(ThirdLinkage_UserWork:88) [ASM与第三方客户端联动] 收到的时间：258，error[2] |
| 114 | `ConnOut.cpp(NetworkConnDetection:2759)` | ERR 2026-10-23 07:48:02.616 6244(9136) [ConnOut.dll] ConnOut.cpp(NetworkConnDetection:2759) 没有配置外联探测 |
| 86 | `WifiManager.cpp(CWifiManager::IsConnected:952)` | ERR 2026-10-23 07:48:03.364 6244(9004) [IsaHelp.exe] WifiManager.cpp(CWifiManager::IsConnected:952) 未初始化无线网络接口 |
| 76 | `PcapCapturePacket.cpp(MonitorVistingServerIpTimeOutThread:460)` | ERR 2026-10-23 07:48:13.515 9564(10148) [LcfBusinessServerProtection.dll] PcapCapturePacket.cpp(MonitorVistingServerIpTimeOutThread:460) 当前未配置任何策略 |
| 74 | `UpdateSecurityProtectPolicy.cpp(UpdateServerIpListThread:72)` | ERR 2026-10-23 07:48:08.502 9564(10144) [LcfBusinessServerProtection.dll] UpdateSecurityProtectPolicy.cpp(UpdateServerIpListThread:72) 服务器上没有指定的业务服务器列 |
| 59 | `Update.cpp(UpdateConfigInitThread:253)` | ERR 2026-10-23 07:48:03.502 6244(7416) [AsmDot1xClient.dll] Update.cpp(UpdateConfigInitThread:253) 没有配置【启用域单点登录】,使用默认配置。 |
| 48 | `IsaSvcProtectServer.cpp(ProtectWorkThread:432)` | ERR 2026-10-23 07:58:56.550 5116(5992) [IsaSvcProtectServer.exe] IsaSvcProtectServer.cpp(ProtectWorkThread:432) ------QueryAssignServiceStatus:[Ias] S |
| 40 | `MsacCommon.cpp(GetHardwareID:415)` | ERR 2026-10-23 07:47:59.609 6244(7900) [IsaHelp.exe] MsacCommon.cpp(GetHardwareID:415) ------文件:[C:\Windows\system32\ID.txt] 不存在------ |
| 40 | `ToolFuns.cpp(GetClientIpAddrFromSocket:1694)` | ERR 2026-10-23 07:48:01.729 6244(7900) [IsaHelp.exe] ToolFuns.cpp(GetClientIpAddrFromSocket:1694) socket failed, error:[2] |
| 36 | `IsaNetwork.c(WebReqstAgtThread:1191)` | ERR 2026-10-23 07:48:13.531 9564(11456) [IsaManage.dll] IsaNetwork.c(WebReqstAgtThread:1191) [WebReqstAgtThread] IsiWebCall is called failed |
| 33 | `ThirdServerManager.cpp(CThirdServerManager::Init:218)` | ERR 2026-10-23 07:48:02.369 6244(8980) [ThirdLinkageModule.dll] ThirdServerManager.cpp(CThirdServerManager::Init:218) [ASM与第三方客户端联动] 没有获取到SPolicy_Thir |
| 26 | `UserWork.cpp(GetThirdLinkageMenu:266)` | ERR 2026-10-23 07:48:13.531 9564(11472) [ThirdLinkageModule.dll] UserWork.cpp(GetThirdLinkageMenu:266) [ASM与第三方客户端联动] GetThirdLinkageMenuFromPolicy 失败 |
| 22 | `ToolFuns.cpp(IsConnectServerOkEx:1333)` | ERR 2026-10-23 07:49:12.838 9564(12956) [IsaHelp.exe] ToolFuns.cpp(IsConnectServerOkEx:1333) 连接超时Ip:[192.168.5.10] to server:[10.110.125.20] port:[80] |
| 17 | `WifiManager.cpp(CWifiManager::GetAdapterDesc:1487)` | ERR 2026-10-23 07:48:03.386 6244(9004) [IsaHelp.exe] WifiManager.cpp(CWifiManager::GetAdapterDesc:1487) 未初始化无线网络接口 |
| 17 | `UserWork.cpp(SetSDCMsg:607)` | ERR 2026-10-23 08:48:07.716 9564(9836) [ThirdLinkageModule.dll] UserWork.cpp(SetSDCMsg:607) [ASM与第三方客户端联动] 没有获取到SPolicy_ThirdLinkagePolicy策略内容 |
| 15 | `If_DASC_Detect.cpp(ThreadDASCDetect:161)` | ERR 2026-10-23 07:47:58.137 6244(8056) [IsaManage.dll] If_DASC_Detect.cpp(ThreadDASCDetect:161) [DASC_Detect]	当前未连上服务器，开始探测DASC |
| 14 | `CPriDNSHelper.cpp(CPriDNSHelper::RestorePrivateDNSs:320)` | ERR 2026-10-23 07:48:02.447 6244(9032) [IsaHelp.exe] CPriDNSHelper.cpp(CPriDNSHelper::RestorePrivateDNSs:320) GetLastDNSConfig Failed |
| 13 | `AutoRepair.c(ThreadAutoRepair:187)` | ERR 2026-10-23 07:47:56.702 5116(6008) [IsaSvcProtectServer.exe] AutoRepair.c(ThreadAutoRepair:187) [AutoRepair] 从XML文件取Md5 |
| 11 | `If_Update.c(IsiUpdateEx:713)` | ERR 2026-10-23 07:48:08.258 9916(9920) [IsaManage.dll] If_Update.c(IsiUpdateEx:713) 配置文件太大: C:\Windows\SysWOW64\IsAgent\Update\FirewallAddApp.bat.xml, |

## 2026-11-19（ERR 4225）

**按小时分布**：10=355 11=540 12=1617 13=359 14=177 15=174 16=133 17=173 18=176 19=110 20=216 21=136 22=59

| 次数 | 模块 |
|---:|---|
| 1350 | `IsaManage.dll` |
| 1180 | `IsaHelp.exe` |
| 783 | `IsaSvcProtectServer.exe` |
| 264 | `ThirdLinkageModule.dll` |
| 236 | `LcfBusinessServerProtection.dll` |
| 176 | `ConnOut.dll` |
| 113 | `AsmDot1xClient.dll` |
| 50 | `ZtpModuleFunc.dll` |
| 37 | `UAM.dll` |
| 14 | `LcfAssistant.dll` |
| 9 | `LcfGrayUpdate.dll` |
| 9 | `MsacCheckWiFi.dll` |
| 3 | `LcfSoftAccessControlGateway.dll` |
| 1 | `LcfAssetMangage.dll` |

| 次数 | 源码位置 | 样本 |
|---:|---|---|
| 707 | `IsaSvcProtectServer.cpp(IsAssignServiceInstalled:553)` | ERR 2026-11-19 10:43:14.900 4704(5588) [IsaSvcProtectServer.exe] IsaSvcProtectServer.cpp(IsAssignServiceInstalled:553) ------OpenService:[IsaSvc_Exe]  |
| 230 | `IsaNetwork.c(HeartTestThread:1524)` | ERR 2026-11-19 10:43:20.467 5756(9136) [IsaManage.dll] IsaNetwork.c(HeartTestThread:1524) 心跳报文发送失败，尝试重新发送 |
| 179 | `IsaNetwork.c(WaitForReply:897)` | ERR 2026-11-19 10:44:18.117 5756(9136) [IsaManage.dll] IsaNetwork.c(WaitForReply:897) TransferToPipe Serial:[70917], wait for reply error... |
| 179 | `If_Packet.c(IsiSendEx:79)` | ERR 2026-11-19 10:44:18.117 5756(9136) [IsaManage.dll] If_Packet.c(IsiSendEx:79) [IsiSend] Send Packet TradeCode:[HeartTest] Serial:[70917] fail... |
| 176 | `ConnOut.cpp(NetworkConnDetection:2759)` | ERR 2026-11-19 10:43:20.552 5756(8692) [ConnOut.dll] ConnOut.cpp(NetworkConnDetection:2759) 没有配置外联探测 |
| 152 | `UserWork.cpp(ThirdLinkage_UserWork:88)` | ERR 2026-11-19 10:48:56.509 10136(10232) [ThirdLinkageModule.dll] UserWork.cpp(ThirdLinkage_UserWork:88) [ASM与第三方客户端联动] 收到的时间：258，error[2] |
| 146 | `If_DASC_Detect.cpp(ThreadDASCDetect:161)` | ERR 2026-11-19 10:43:18.325 5756(2276) [IsaManage.dll] If_DASC_Detect.cpp(ThreadDASCDetect:161) [DASC_Detect]	当前未连上服务器，开始探测DASC |
| 140 | `ToolFuns.cpp(GetNetAdapterInfoFromIpEx:733)` | ERR 2026-11-19 12:26:46.506 9968(13932) [IsaHelp.exe] ToolFuns.cpp(GetNetAdapterInfoFromIpEx:733) Not find IPv4:[10.128.225.126] IPv6:[] in local netw |
| 136 | `If_Packet.c(IsiSendEx:68)` | ERR 2026-11-19 10:43:20.367 5756(6020) [IsaManage.dll] If_Packet.c(IsiSendEx:68) [IsiSend] Send Packet TradeCode:[GetAgentOption] error, it's Offline  |
| 122 | `IsaNetwork.c(WebReqstAgtThread:1191)` | ERR 2026-11-19 10:44:00.679 10136(11104) [IsaManage.dll] IsaNetwork.c(WebReqstAgtThread:1191) [WebReqstAgtThread] IsiWebCall is called failed |
| 117 | `PcapCapturePacket.cpp(MonitorVistingServerIpTimeOutThread:460)` | ERR 2026-11-19 10:44:02.137 10136(10488) [LcfBusinessServerProtection.dll] PcapCapturePacket.cpp(MonitorVistingServerIpTimeOutThread:460) 当前未配置任何策略 |
| 104 | `MsacCommon.cpp(GetHardwareID:415)` | ERR 2026-11-19 10:43:30.460 5756(8088) [IsaHelp.exe] MsacCommon.cpp(GetHardwareID:415) ------文件:[C:\Windows\system32\ID.txt] 不存在------ |
| 102 | `ToolFuns.cpp(GetClientIpAddrFromSocket:1694)` | ERR 2026-11-19 10:43:32.644 5756(8088) [IsaHelp.exe] ToolFuns.cpp(GetClientIpAddrFromSocket:1694) socket failed, error:[2] |
| 95 | `CurlClient.cpp(CCurlClient::CurlHttpGet:105)` | ERR 2026-11-19 10:44:00.031 10136(10440) [IsaHelp.exe] CurlClient.cpp(CCurlClient::CurlHttpGet:105) curl_easy_perform:[http://10.110.125.20:80/a/ajax. |
| 93 | `UpdateSecurityProtectPolicy.cpp(UpdateServerIpListThread:72)` | ERR 2026-11-19 10:45:48.622 10136(10484) [LcfBusinessServerProtection.dll] UpdateSecurityProtectPolicy.cpp(UpdateServerIpListThread:72) 服务器上没有指定的业务服务器 |
| 87 | `MsacAssAutoCheck.cpp(WorkingThread:1557)` | ERR 2026-11-19 10:43:59.032 10136(10408) [IsaHelp.exe] MsacAssAutoCheck.cpp(WorkingThread:1557) 和服务器不通 |
| 78 | `AgentStart.c(To_GetWebProtocolConfig:2363)` | ERR 2026-11-19 10:43:29.976 5756(8312) [IsaManage.dll] AgentStart.c(To_GetWebProtocolConfig:2363) ServerIP Old IPv4In:[10.110.125.20] IPv4Ex:[10.110.1 |
| 72 | `CHTTPClient.cpp(CHTTPClient::RequestGet:479)` | ERR 2026-11-19 10:44:23.088 10136(10440) [IsaHelp.exe] CHTTPClient.cpp(CHTTPClient::RequestGet:479) HttpSendRequest 返回失败: ErrId = 12002 |
| 71 | `Update.cpp(UpdateConfigInitThread:253)` | ERR 2026-11-19 10:43:29.339 5756(8760) [AsmDot1xClient.dll] Update.cpp(UpdateConfigInitThread:253) 没有配置【启用域单点登录】,使用默认配置。 |
| 63 | `CurlClient.cpp(CCurlClient::CurlHttpPost:249)` | ERR 2026-11-19 10:44:03.748 10136(10100) [IsaHelp.exe] CurlClient.cpp(CCurlClient::CurlHttpPost:249) curl_easy_perform:[http://10.110.125.20:80/access |
