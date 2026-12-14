# 符号映射表（日志格式串 → IDA 地址）

> 方法：日志 `文件(函数:行)` → 该函数的消息样本 → 二进制格式串 `[%s]` → 正则匹配 → 交叉引用定位函数
> 已解析 **67** 个符号，覆盖 3 个模块

## IsaDriver.dll（2）

| 日志函数名 | IDA 地址 | IDA 原名 | 格式串 |
|---|---|---|---|
| `SetDriverPolicy` | `0x10006bf0` | `SetDriverPolicy` | `[IsaDriver] SetDriverPolicy [%s] Type:[%s] is %s` |
| `UnNeedDriver` | `0x10006590` | `UnNeedDriver` | `[IsaDriver] UnNeedDriver [%s] Policy:[%s]` |

## IsaManage.dll（48）

| 日志函数名 | IDA 地址 | IDA 原名 | 格式串 |
|---|---|---|---|
| `TimeUpdateThread` | `0x10018a50` | `sub_10018A50` | `[PolicyMgr] Notify Policy:[%s] is Changed` |
| `LoadFuncModule` | `0x100261a0` | `sub_100261A0` | `[IsaFuncLoad] %s Load Func: [%s] [%s]` |
| `IsiAddPolicy` | `0x10018600` | `IsiAddPolicy` | `[PolicyMgr] Add Policy:[%s] into PolicyManager` |
| `LoadAllFuncProc` | `0x100255c0` | `sub_100255C0` | `Module %d Boot %d` |
| `lock_RefreshPolicyItemOption` | `0x10018ec0` | `sub_10018EC0` | `[PolicyMgr] Start to Refresh Policy[%s_%s] Option...` |
| `IsiSetTrayMenu_EventName` | `0x1001fb70` | `IsiSetTrayMenu_EventName` | `设置菜单事件: [%s]->[%s], %d` |
| `IsiSendEx` | `0x100175c0` | `IsiSendEx` | `[IsiSend] Send Packet TradeCode:[%s] error, it's Offline now` |
| `IsiGetSvrConnInfo` | `0x10017a10` | `IsiGetSvrConnInfo` | `[IsiIsOnline] Get Svr Connect Info Local:[%s:%u] Server:[%s:` |
| `SetTrackSignal` | `0x1002c070` | `sub_1002C070` | `SetTrackSignal: [%s], bRet[%d]` |
| `IsiGetLangue` | `0x100174b0` | `IsiGetLangue` | `Current Langue : %s` |
| `ProcTaskDispatch` | `0x1001da90` | `__IsNonwritableInCurrentImage` | `[TaskMgr] Start to run task of type: %s` |
| `StartSvrConnect` | `0x10017e70` | `IsiNotifyReconnectToSvr` | `[Network] Get Server Default Connect Address: [%s:%u] or [%s` |
| `InitLangue` | `0x10017120` | `sub_10017120` | `Use User Selected Langue: %s` |
| `IsiUpdateEx` | `0x10022cc0` | `IsiUpdateEx` | `[IsiUpdate] 加载配置文件失败: [%s]` |
| `StartAssWebServer` | `0x100275c0` | `sub_100275C0` | `[Network] Start Web Accept Port:[%s:%d]` |
| `To_GetWebProtocolConfig` | `0x1000ac20` | `sub_1000AC20` | `ServerIP Old IPv4In:[%s] IPv4Ex:[%s] IPv6In:[%s] IPv6Ex:[%s]` |
| `CallOneModuleFunc` | `0x10023a60` | `sub_10023A60` | `模块加载失败: %s, %d` |
| `ConnectSvrAndRedirEx` | `0x10017e70` | `L_StartSvrConnect` | `[Network] Connect to Svr:[%s]:%u successful` |
| `IsiSetLangue` | `0x10017240` | `IsiSetLangue` | `Langue Have Not Changed: %s` |
| `IsiSetTrayMenu_CallBack` | `0x100200e0` | `IsiSetTrayMenu_CallBack` | `设置托盘菜单: [%s]  点击回调函数:[%x], %d` |
| `StartIsaHelpWarden` | `0x10009d90` | `sub_10009D90` | `[AgentStart] %s IsaHelp.exe Warden successful` |
| `StartAssWebSocketServer` | `0x100277e0` | `sub_100277E0` | `[Network] Listen WebSocket Port:[%s:%d] successful` |
| `UpgradeSettings` | `0x1000bd20` | `sub_1000BD20` | `IsiGetServerIPv4In_UnDoDNS ServerIPv4In:[%s]` |
| `AgentUpdateThread` | `0x10007040` | `sub_10007040` | `-----bIsaSvcProtectServerUpdated:[%d]------` |
| `IsiAddIsfRecv` | `0x100265a0` | `IsiAddIsfRecv` | `[IsaFuncLoad] Add TradeCode Recv: [%s] [%x]` |
| `IsiSetTrayMessage_CallBack` | `0x10021d40` | `IsiSetTrayMessage_CallBack` | `设置托盘消息回调: %x %x, %d` |
| `IsiSetTrayMenu_Icon` | `0x10020420` | `IsiSetTrayMenu_Icon` | `设置托盘菜单: [%s]  图标路径:[%s], %d` |
| `DelTrackSignal` | `0x1002c340` | `sub_1002C340` | `DelTrackSignal: [%s] bRet[%d]` |
| `SvrReqstAgtThread` | `0x10029a50` | `sub_10029A50` | `Get %s Packet, TradeCode: %s Serial: %u` |
| `GetPolicyItem` | `0x10019660` | `sub_10019660` | `[PolicyMgr] Start to GetPolicyItem, Name:[%s], ID:[%d], Time` |
| `TalkToReply` | `0x10028d10` | `sub_10028D10` | `[Network] Cannot find Serial:[%d] in Recv Queue` |
| `WaitForReply` | `0x10028ba0` | `sub_10028BA0` | `TransferToPipe Serial:[%d], wait for reply error...` |
| `SendOfflineThread` | `0x1002a2d0` | `sub_1002A2D0` | `[Network] Send offline %d [%s] data sucess` |
| `SendIsaCtrlCmd` | `0x1000c750` | `sub_1000C750` | `[AgentCtrl] IsaCtrlCmd: %s` |
| `GetAndUpdatePolicyItem` | `0x1001a080` | `sub_1001A080` | `[PolicyMgr] IsiReadDb(%s) is NULL` |
| `IsiPutFileEx` | `0x10022cc0` | `L_IsiUpdateEx` | `%sdownload/%s` |
| `DetectDASCIpByHttpEx` | `0x1000fca0` | `sub_1000FCA0` | `recv Error:%d` |
| `RunFuncRemoveOfName` | `0x100261a0` | `L_LoadFuncModule` | `[IsaFuncLoad] %s Load Func: [%s] [%s]` |
| `IsiAddTrayMenuEx` | `0x1001f5a0` | `IsiAddTrayMenuEx` | `添加菜单: [%s], %d` |
| `IsiDelTrayMenu` | `0x1001f8c0` | `IsiDelTrayMenu` | `删除菜单: [%s],%d` |
| `IsiDeleteDb` | `0x100127d0` | `IsiDeleteDb` | `删除文件失败: %s` |
| `InitMsRunTimeDllsProc` | `0x10026a50` | `StartAddress` | `解压MSRuntime.zip%s, nRet=%d, GetLastErr=%d` |
| `InstallProtectServer` | `0x1002b6c0` | `sub_1002B6C0` | `------QueryAssignServiceStatus:[%s] failed, error:[%d]------` |
| `StartAssignService` | `0x1002bb80` | `sub_1002BB80` | `------StartService:[%s] success------` |
| `CheckGrayUpdateTaskIsChanged` | `0x1001ab90` | `sub_1001AB90` | `IsiReadDb _PolicyList failed, error:[%d]` |
| `IsiSetHideMenuItem` | `0x10021b60` | `IsiSetHideMenuItem` | `隐藏菜单列表: %s, %d` |
| `IsiReadDb_s` | `0x10011b60` | `IsiReadDb_s` | `打开文件失败: %s, Try Count:[%d], err=%d` |
| `IsAssignServiceInstalled` | `0x1002b6c0` | `L_InstallProtectServer` | `------OpenSCManager failed, error:[%d]------` |

## ZtpModuleFunc.dll（17）

| 日志函数名 | IDA 地址 | IDA 原名 | 格式串 |
|---|---|---|---|
| `GetAdaptersAddr` | `0x1005fe00` | `sub_1005FE00` | `NotifyAdapterChange-获取到物理网卡:%s, IfIndex:%d, Type:%d IP:%s` |
| `DealAdapterAddrChangeEvent` | `0x10060210` | `L_StartWorkThread` | `NotifyAdapterChange-地址:%s最合适网卡-IF:%d, Name:%s, Type:%d, Oper` |
| `CZtpPolicyHelper::TimerToSPACallback` | `0x10050500` | `sub_10050500` | `触发-TimerOrWaitFired:%d, NeedSPA:%d` |
| `CZtpPolicyHelper::PolicyDealingThread` | `0x10050b80` | `sub_10050B80` | `本次安检获取策略%s失败, %dms后重新开始下一轮安检` |
| `CZtpVPNHelper::InvokeIsaProxy` | `0x10060210` | `L_DealAdapterAddrChangeEvent` | `启动进程%s去除残留信息成功` |
| `SetLoginRet` | `0x10063bb0` | `SetLoginRet` | `SetLoginRet-请求参数%s` |
| `TestServerLinkable` | `0x10065790` | `sub_10065790` | `TestServerLinkable-解析外网域名%s IP为%s` |
| `IsNoNeedToSwitch` | `0x1005ee10` | `sub_1005EE10` | `NotifyAdapterChange-bCurLinkable:%d, bLastLinkable:%d` |
| `PostSPAToServer` | `0x10067830` | `PostSPAToServer` | `PostSPA结果:0x%x, CurLinkable:%d` |
| `CNetUtil::ResolveDomainByQuery` | `0x1000e450` | `sub_1000E450` | `找到域名:%s解析后的IP:%s` |
| `CNetUtil::TestRemoteTCPPort` | `0x10066780` | `sub_10066780` | `TestRemoteTCPPort-IP:%s, Port:%d, Result:%d, CostTime:%dms, ` |
| `TestInExToChange` | `0x1005f0d0` | `sub_1005F0D0` | `NotifyAdapterChange-TestInExToChange Enter:%s` |
| `CZtpVPNHelper::UpdateTun2Socks` | `0x10056690` | `sub_10056690` | `TUN2Socks-本次更新结果:AllRet:%d; EXE:%d,%d; DLL:%d,%d` |
| `StartWorkThread` | `0x10060210` | `sub_10060210` | `启动进程%s去除残留信息成功` |
| `CNetUtil::CheckEnvNetworkStatus` | `0x1000dca0` | `L_CNetUtil_CheckIfIsZtpUser` | `HttpPost failed, error:[%d]` |
| `CZtpPolicyHelper::StartDealingPolicy` | `0x1004d420` | `___std_stacktrace_to_string@16_1` | `WaitSafeCheck错误:%d` |
| `CNetUtil::CheckIfIsZtpUser` | `0x1000dca0` | `sub_1000DCA0` | `CheckIfIsZtpUser-Response:%s` |
