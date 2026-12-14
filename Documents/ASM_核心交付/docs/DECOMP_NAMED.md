# 带真名反编译（符号表驱动）

> 由 `symbol_map.json` 的日志函数名 → IDA 地址 → Hex-Rays 反编译
> 行号与日志 `文件(函数:行)` 完全对齐，可交叉验证

## IsaManage.dll

```c
=== IsaManage.dll : 10 targets ===

==============================================================================
// IsiSendEx  0x100175c0  (log function name)
// range 0x100175c0 - 0x10017771  size=433
int __cdecl IsiSendEx(const char *a1, int a2, _DWORD *a3, int a4, int a5)
{
  DWORD CurrentThreadId; // edi
  int v7; // edi
  LPVOID *p_lpMem; // eax
  int v9; // esi
  _DWORD *v10; // ecx
  const void *v11; // esi
  const char *v12; // eax
  int v13; // [esp-40h] [ebp-48h]
  int v14; // [esp-18h] [ebp-20h]
  LPVOID lpMem; // [esp+4h] [ebp-4h] BYREF

  lpMem = nullptr;
  if ( a4 && !sub_1002C550("SvrOnline") )
  {
    sub_10037B20(
      1,
      "If_Packet.c",
      (int)"IsiSendEx",
      68,
      (int)"[IsiSend] Send Packet TradeCode:[%s] error, it's Offline now, can't send online data!",
      (int)a1);
    sub_100380F0(
      1,
      "If_Packet.c",
      "IsiSendEx",
      68,
      "[IsiSend] Send Packet TradeCode:[%s] error, it's Offline now, can't send online data!",
      a1);
    return 0;
  }
  CurrentThreadId = GetCurrentThreadId();
  v7 = GetTickCount() + CurrentThreadId;
  Sleep(0x32u);
  if ( a4 && a3 )
    p_lpMem = &lpMem;
  else
    p_lpMem = nullptr;
  v9 = sub_10028650((int)a1, v7, a2, a4, (int)p_lpMem, a5);
  if ( !v9 )
  {
    sub_10037B20(
      1,
      "If_Packet.c",
      (int)"IsiSendEx",
      79,
      (int)"[IsiSend] Send Packet TradeCode:[%s] Serial:[%u] fail...",
      (int)a1);
    sub_100380F0(1, "If_Packet.c", "IsiSendEx", 79, "[IsiSend] Send Packet TradeCode:[%s] Serial:[%u] fail...", a1, v7);
    return 0;
  }
  v10 = lpMem;
  if ( lpMem )
  {
    if ( !*(_DWORD *)lpMem )
    {
      v11 = (const void *)sub_1002FE60(*((_DWORD *)lpMem + 28), "If_Packet.c", "IsiSendEx", 85);
      sub_100304E0(v11, "Reply/Msg", v14);
      sub_10037B20(
        1,
        "If_Packet.c",
        (int)"IsiSendEx",
        87,
        (int)"[IsiSend] Send Packet TradeCode:[%s] Serial:[%u] fail = [%s]...",
        (int)a1);
      v12 = (const char *)sub_100304E0(v11, "Reply/Msg", v13);
      sub_100380F0(
        1,
        "If_Packet.c",
        "IsiSendEx",
        87,
        "[IsiSend] Send Packet TradeCode:[%s] Serial:[%u] fail = [%s]...",
        a1,
        v7,
        v12);
      sub_1002FA00(v11);
      sub_1002AFA0(lpMem);
      return 0;
    }
    *a3 = *((_DWORD *)lpMem + 38);
    v10[38] = 0;
    sub_1002AFA0(lpMem);
  }
  return v9;
}


==============================================================================
// StartSvrConnect  0x10017e70  (log function name)
// range 0x10017e70 - 0x10018467  size=1527
LPCVOID __usercall IsiNotifyReconnectToSvr@<eax>(int a1@<edi>, _DWORD *a2)
{
  bool v2; // zf
  int v3; // eax
  int v4; // esi
  int v5; // eax
  int v6; // ecx
  int Db_l; // eax
  int v8; // eax
  int v9; // ecx
  LPVOID *v11; // eax
  DWORD TickCount; // eax
  int v13; // eax
  int v14; // edi
  const char *v15; // ebx
  LPCVOID v16; // edi
  const void *v17; // esi
  const void *v18; // eax
  const void *v19; // esi
  int v20; // [esp-1Ch] [ebp-57Ch]
  int v21; // [esp-14h] [ebp-574h]
  int v22; // [esp-10h] [ebp-570h]
  int v23; // [esp-Ch] [ebp-56Ch]
  int v24; // [esp-Ch] [ebp-56Ch]
  const char *v25; // [esp+4h] [ebp-55Ch]
  int String1; // [esp+8h] [ebp-558h]
  char *String1a; // [esp+8h] [ebp-558h]
  LPCVOID lpMem; // [esp+Ch] [ebp-554h] BYREF
  LPVOID v29; // [esp+10h] [ebp-550h] BYREF
  char Buffer[1024]; // [esp+14h] [ebp-54Ch] BYREF
  int v31[67]; // [esp+414h] [ebp-14Ch] BYREF
  CHAR AddressString[16]; // [esp+520h] [ebp-40h] BYREF
  __int128 v33; // [esp+530h] [ebp-30h]
  __int64 v34; // [esp+540h] [ebp-20h]
  char ArgList[16]; // [esp+548h] [ebp-18h] BYREF

  v23 = a1;
  *(_OWORD *)ArgList = 0;
  *(_OWORD *)AddressString = 0;
  v33 = 0;
  v34 = 0;
  memset(v31, 0, 0x104u);
  lpMem = nullptr;
  qword_10096ED0 = 0;
  *(_OWORD *)xmmword_10096ED8 = 0;
  *(_OWORD *)xmmword_10096D78 = 0;
  *(_OWORD *)xmmword_10096EB0 = 0;
  xmmword_10096EC0 = 0;
  *(_OWORD *)xmmword_10096D88 = 0;
  xmmword_10096D98 = 0;
  qword_10096DA8 = 0;
  v2 = IsiReadDb_l(0, "UseEx") == 1;
  v29 = (LPVOID)v2;
  if ( v2 )
  {
    IsiGetServerIPv4Ex(ArgList, 16);
    IsiGetServerIPv6Ex(AddressString, 40);
    Db_l = IsiReadDb_l(0, "ServerPortEx");
    v4 = Db_l;
    if ( Db_l <= 0 || Db_l > 0xFFFF )
      v4 = 37527;
    IsiReadDb_s((int)&::AddressString, (char)"WebProtocolEx", (int)v31, 260);
    v8 = IsiReadDb_l(0, "WebPortEx");
    if ( v8 <= 0 || v8 > 0xFFFF )
      sub_10056BD1(v9, (int)"443");
    IsiReadDb_l(0, "SPAPortEx");
  }
  else
  {
    IsiGetServerIPv4In(ArgList, 16);
    IsiGetServerIPv6In(AddressString, 40);
    v3 = IsiReadDb_l(0, "ServerPortIn");
    v4 = v3;
    if ( v3 <= 0 || v3 > 0xFFFF )
      v4 = 37527;
    IsiReadDb_s((int)&::AddressString, (char)"WebProtocolIn", (int)v31, 260);
    v5 = IsiReadDb_l(0, "WebPortIn");
    if ( v5 <= 0 || v5 > 0xFFFF )
      sub_10056BD1(v6, (int)"443");
    IsiReadDb_l(0, "SPAPortIn");
  }
  if ( !sub_10034420(ArgList) && !sub_10034500(AddressString) )
  {
    sub_10037B20(
      1,
      "If_Packet.c",
      (int)"IsiNotifyReconnectToSvr",
      418,
      (int)"[Network] ServerIPv4:[%s] ServerIPv6:[%s] Server IP is incorrect!",
      (int)ArgList);
    sub_100380F0(
      1,
      "If_Packet.c",
      "IsiNotifyReconnectToSvr",
      418,
      "[Network] ServerIPv4:[%s] ServerIPv6:[%s] Server IP is incorrect!",
      ArgList,
      AddressString);
    return nullptr;
  }
  sub_10037B20(
    3,
    "If_Packet.c",
    (int)"IsiNotifyReconnectToSvr",
    422,
    (int)"[Network] Get Server Default Connect Address: [%s:%u] or [%s]:%u UseEx:[%d]",
    (int)ArgList);
  sub_100380F0(
    3,
    "If_Packet.c",
    "IsiNotifyReconnectToSvr",
    422,
    "[Network] Get Server Default Connect Address: [%s:%u] or [%s]:%u UseEx:[%d]",
    ArgList,
    v4,
    AddressString,
    v4,
    v29);
  memset(Buffer, 0, sizeof(Buffer));
  v29 = nullptr;
  if ( sub_10038D70(ArgList)
    || sub_100385D0(ArgList)
    || sub_10038D90(AddressString)
    || (String1 = 0, sub_10038640(AddressString)) )
  {
    String1 = 1;
  }
  sub_10035AF0(HKEY_LOCAL_MACHINE, "SOFTWARE\\ISA", (HKEY)&stru_1008203C);
  sub_100065C0(
    Buffer,
    0x400u,
    "<Request><IPv4>%s</IPv4><IPv6>%s</IPv6><Priority>IPv4</Priority><Port>%u</Port><WebProtocol>%s</WebProtocol><WebPort"
    ">%d</WebPort><SPAPort>%d</SPAPort><ForceUseIPv6>%d</ForceUseIPv6></Request>",
    (char)ArgList);
  v11 = &v29;
  if ( !String1 )
    v11 = nullptr;
  v22 = (int)v11;
  TickCount = GetTickCount();
  sub_10028400(
    TickCount,
    (int)"_IsaCtrlCmd",
    (int)"<Head><Command>NotifyReconnectToSvr</Command></Head>",
    (int)Buffer,
    0,
    v22);
  if ( !v29 )
    return nullptr;
  v13 = sub_1002FE60(*((_DWORD *)v29 + 28), "If_Packet.c", "IsiNotifyReconnectToSvr", 446);
  v14 = v13;
  if ( v13 )
  {
    String1a = (char *)sub_100304E0(v13, "Reply/Result", v23);
    v15 = (const char *)sub_100304E0(v14, "Reply/Msg", v21);
    v25 = (const char *)sub_100304E0(v14, "Reply/IP", v20);
    if ( String1a && v15 )
    {
      if ( !_stricmp(String1a, "True") )
      {
        sub_10037B20(
          3,
          "If_Packet.c",
          (int)"IsiNotifyReconnectToSvr",
          456,
          (int)"[Network] Connect to Svr:[%s]:%u successful",
          (int)v25);
        sub_100380F0(
          3,
          "If_Packet.c",
          "IsiNotifyReconnectToSvr",
          456,
          "[Network] Connect to Svr:[%s]:%u successful",
          v25,
          v4);
        lpMem = (LPCVOID)1;
      }
      else
      {
        sub_10037B20(
          1,
          "If_Packet.c",
          (int)"IsiNotifyReconnectToSvr",
          461,
          (int)"[Network] Connect to Svr:[%s/%s]:%u fail = [%s]",
          (int)ArgList);
        sub_100380F0(
          1,
          "If_Packet.c",
          "IsiNotifyReconnectToSvr",
          461,
          "[Network] Connect to Svr:[%s/%s]:%u fail = [%s]",
          ArgList,
          AddressString,
          v4,
          v15);
      }
    }
    if ( a2 )
      *a2 = v14;
  }
  sub_1002AFA0(v29);
  v16 = lpMem;
  if ( lpMem )
  {
    lpMem = nullptr;
    v17 = (const void *)IsiBuildXmlPacket("HeartTest");
    IsiSendEx("HeartTest", (int)v17, &lpMem, 1, 3000);
    if ( v17 )
      sub_1002FA00(v17);
    if ( lpMem )
      sub_1002FA00(lpMem);
    v18 = (const void *)sub_100303D0("Head", 0, "If_Packet.c", "IsiBuildRequestWebHead", 116);
    v19 = v18;
    if ( v18 )
    {
      sub_1002FFB0(v18, "AgtReqstAui", "Head/TradeCode", v23);
      sub_1002FFB0(v19, "SwitchNetwork", "Head/WhatToDo", v24);
      IsiSendWebPacket(v19, 0, 0);
      sub_1002FA00(v19);
      return v16;
    }
  }
  return v16;
}


==============================================================================
// IsiGetSvrConnInfo  0x10017a10  (log function name)
// range 0x10017a10 - 0x10017bc8  size=440
int __usercall IsiGetSvrConnInfo@<eax>(int a1@<ebx>, int a2@<esi>, int a3, _WORD *a4, int a5, _WORD *a6)
{
  int v6; // edi
  DWORD TickCount; // eax
  const void *v8; // eax
  const void *v9; // esi
  const char *v10; // eax
  const char *v11; // ebx
  int v12; // eax
  __int16 v13; // cx
  char *v14; // ecx
  int v15; // edx
  char v16; // al
  const char *v17; // ecx
  char v18; // al
  int v20; // [esp-20h] [ebp-34h]
  int v21; // [esp-18h] [ebp-2Ch]
  int v22; // [esp-10h] [ebp-24h]
  LPVOID lpMem; // [esp+4h] [ebp-10h] BYREF
  int v25; // [esp+8h] [ebp-Ch]
  int v26; // [esp+Ch] [ebp-8h]
  int v27; // [esp+10h] [ebp-4h]

  lpMem = nullptr;
  v6 = 0;
  TickCount = GetTickCount();
  sub_10028400(TickCount, (int)"_IsaCtrlCmd", (int)"<Head><Command>GetSvrConnInfo</Command></Head>", 0, 0, (int)&lpMem);
  if ( lpMem )
  {
    v8 = (const void *)sub_1002FE60(*((_DWORD *)lpMem + 28), "If_Packet.c", "IsiGetSvrConnInfo", 253);
    v9 = v8;
    if ( v8 )
    {
      v10 = (const char *)sub_100304E0(v8, "Reply/Result", a2);
      if ( v10 )
      {
        if ( !_stricmp(v10, "True") )
        {
          v26 = sub_100304E0(v9, "Reply/LocalIP", a1);
          v11 = (const char *)sub_100304E0(v9, "Reply/ServerIP", v22);
          v27 = sub_10030580(v9, "Reply/LocalPort", v21);
          v12 = sub_10030580(v9, "Reply/ServerPort", v20);
          v25 = v12;
          if ( v26 )
          {
            if ( v11 )
            {
              v13 = v27;
              if ( v27 != -1 && v12 != -1 )
              {
                if ( a3 )
                {
                  v14 = (char *)v26;
                  v15 = a3 - v26;
                  do
                  {
                    v16 = *v14++;
                    v14[v15 - 1] = v16;
                  }
                  while ( v16 );
                  v13 = v27;
                }
                if ( a4 )
                  *a4 = v13;
                if ( a5 )
                {
                  v17 = v11;
                  do
                  {
                    v18 = *v17++;
                    v17[a5 - (_DWORD)v11 - 1] = v18;
                  }
                  while ( v18 );
                }
                if ( a6 )
                  *a6 = v25;
                v6 = 1;
                sub_10037B20(
                  3,
                  "If_Packet.c",
                  (int)"IsiGetSvrConnInfo",
                  281,
                  (int)"[IsiIsOnline] Get Svr Connect Info Local:[%s:%u] Server:[%s:%u]",
                  v26);
                sub_100380F0(
                  3,
                  "If_Packet.c",
                  "IsiGetSvrConnInfo",
                  281,
                  "[IsiIsOnline] Get Svr Connect Info Local:[%s:%u] Server:[%s:%u]",
                  (const char *)v26,
                  v27,
                  v11,
                  v25);
              }
            }
          }
        }
      }
      sub_1002FA00(v9);
    }
    sub_1002AFA0(lpMem);
  }
  return v6;
}


==============================================================================
// IsiAddPolicy  0x10018600  (log function name)
// range 0x10018600 - 0x1001869c  size=156
int __cdecl IsiAddPolicy(char *Source)
{
  if ( !Source )
    return 0;
  sub_10037B20(
    3,
    "If_PolicyMgr.c",
    (int)"IsiAddPolicy",
    284,
    (int)"[PolicyMgr] Add Policy:[%s] into PolicyManager",
    (int)Source);
  sub_100380F0(3, "If_PolicyMgr.c", "IsiAddPolicy", 284, "[PolicyMgr] Add Policy:[%s] into PolicyManager", Source);
  EnterCriticalSection(&stru_10098580);
  if ( !sub_10018D10(Source) )
  {
    LeaveCriticalSection(&stru_10098580);
    return 0;
  }
  LeaveCriticalSection(&stru_10098580);
  sub_10019DF0((int)Source);
  SetEvent(hHandle);
  ResetEvent(hHandle);
  return 1;
}


==============================================================================
// LoadFuncModule  0x100261a0  (log function name)
// range 0x100261a0 - 0x1002659d  size=1021
int __fastcall sub_100261A0(unsigned __int8 *Str2, char *Source)
{
  int v4; // ebx
  unsigned __int8 *v5; // esi
  HMODULE LibraryA; // eax
  HMODULE v7; // esi
  DWORD LastError; // eax
  int IsSystem; // eax
  const char *v11; // esi
  const char *v12; // ecx
  int v13; // esi
  int i; // edi
  int j; // edi
  int v16; // esi
  const char *v17; // [esp-8h] [ebp-158h]
  const char *v18; // [esp-4h] [ebp-154h]
  int v19; // [esp+18h] [ebp-138h]
  unsigned __int8 *v20; // [esp+1Ch] [ebp-134h]
  int v21; // [esp+20h] [ebp-130h]
  FARPROC IsInitFuncModule; // [esp+24h] [ebp-12Ch]
  HMODULE v23; // [esp+28h] [ebp-128h]
  void (__stdcall **v24)(int, int, int); // [esp+28h] [ebp-128h]
  unsigned __int8 *Sourceb; // [esp+2Ch] [ebp-124h]
  CHAR LibFileName[260]; // [esp+30h] [ebp-120h] BYREF
  CPPEH_RECORD ms_exc; // [esp+138h] [ebp-18h]

  v20 = nullptr;
  v4 = 0;
  memset(LibFileName, 0, sizeof(LibFileName));
  if ( !dword_10096B30 )
    return 0;
  sub_10033BE0(LibFileName, 0x104u);
  sub_1002C5E0(LibFileName, 260, "\\IsAgent");
  sub_1002C5E0(LibFileName, 260, (char *)SubBlock);
  sub_1002C5E0(LibFileName, 260, Source);
  v5 = dword_10096B34;
  EnterCriticalSection(&CriticalSection);
  if ( v5 )
  {
    while ( _mbsicmp(v5, Str2) )
    {
      v5 = *((unsigned __int8 **)v5 + 66);
      if ( !v5 )
        goto LABEL_5;
    }
    LeaveCriticalSection(&CriticalSection);
    return 1;
  }
LABEL_5:
  LeaveCriticalSection(&CriticalSection);
  IsiUpdateEx(Source, 0);
  LibraryA = LoadLibraryA(LibFileName);
  v7 = LibraryA;
  v23 = LibraryA;
  if ( !LibraryA )
  {
    GetLastError();
    sub_10037B20(
      1,
      "IsaFuncLoad.c",
      (int)"LoadFuncModule",
      530,
      (int)"[IsaFuncLoad] Load Failed: %s error:[%d]",
      (int)LibFileName);
    LastError = GetLastError();
    sub_100380F0(
      1,
      "IsaFuncLoad.c",
      "LoadFuncModule",
      530,
      "[IsaFuncLoad] Load Failed: %s error:[%d]",
      LibFileName,
      LastError);
    return 0;
  }
  IsInitFuncModule = GetProcAddress(LibraryA, "IsInitFuncModule");
  if ( IsInitFuncModule )
  {
    IsSystem = IsiIsSystem(Str2, Source);
    v11 = "System Mode";
    v12 = "System Mode";
    if ( !IsSystem )
      v12 = "User Mode";
    sub_10037B20(3, "IsaFuncLoad.c", (int)"LoadFuncModule", 541, (int)"[IsaFuncLoad] %s Load Func: [%s] [%s]", (int)v12);
    if ( !IsiIsSystem(Str2, Source) )
      v11 = "User Mode";
    sub_100380F0(3, "IsaFuncLoad.c", "LoadFuncModule", 541, "[IsaFuncLoad] %s Load Func: [%s] [%s]", v11, v17, v18);
    v13 = sub_100367F0(0x10Cu, (int)"IsaFuncLoad.c", (int)"LoadFuncModule", 544);
    v21 = v13;
    _mbsnbcpy((unsigned __int8 *)v13, Str2, 0x7Fu);
    _mbsnbcpy((unsigned __int8 *)(v13 + 128), (const unsigned __int8 *)Source, 0x7Fu);
    *(_DWORD *)(v13 + 256) = v23;
    ms_exc.registration.TryLevel = 0;
    EnterCriticalSection(&CriticalSection);
    for ( i = 0; ; i = v19 + 1 )
    {
      v19 = i;
      if ( !((int (__stdcall *)(int, _DWORD, _DWORD, _DWORD, _DWORD, _DWORD))IsInitFuncModule)(i, 0, 0, 0, 0, 0) )
        break;
      Sourceb = (unsigned __int8 *)sub_100367F0(0x98u, (int)"IsaFuncLoad.c", (int)"LoadFuncModule", 556);
      v24 = (void (__stdcall **)(int, int, int))(Sourceb + 128);
      ((void (__stdcall *)(int, unsigned __int8 *, unsigned __int8 *, unsigned __int8 *, unsigned __int8 *, unsigned __int8 *))IsInitFuncModule)(
        i,
        Sourceb,
        Sourceb + 128,
        Sourceb + 132,
        Sourceb + 136,
        Sourceb + 140);
      (*((void (**)(void))Sourceb + 33))();
      for ( j = 0; ((int (__stdcall *)(int, _DWORD, _DWORD))*v24)(j, 0, 0); ++j )
      {
        v16 = sub_100367F0(0x88u, (int)"IsaFuncLoad.c", (int)"LoadFuncModule", 566);
        (*v24)(j, v16, v16 + 128);
        if ( v4 )
          *(_DWORD *)(v4 + 132) = v16;
        else
          *((_DWORD *)Sourceb + 36) = v16;
        v4 = v16;
      }
      v13 = v21;
      if ( v20 )
        *((_DWORD *)v20 + 37) = Sourceb;
      else
        *(_DWORD *)(v21 + 260) = Sourceb;
      v20 = Sourceb;
    }
    *(_DWORD *)(v13 + 264) = dword_10096B34;
    dword_10096B34 = (unsigned __int8 *)v13;
    ms_exc.registration.TryLevel = -2;
    LeaveCriticalSection(&CriticalSection);
    return 1;
  }
  FreeLibrary(v7);
  return 0;
}


==============================================================================
// IsiUpdateEx  0x10022cc0  (log function name)
// range 0x10022cc0 - 0x100237c5  size=2821
int __cdecl IsiUpdateEx(char *Str, int a2)
{
  char *v2; // esi
  const char *v3; // ebx
  char *v4; // edi
  int result; // eax
  unsigned __int8 *v6; // eax
  const char *v7; // esi
  char *v8; // ecx
  char *v9; // ecx
  char *v10; // ecx
  char v11; // al
  unsigned int v12; // esi
  char *v13; // edx
  int v14; // ecx
  char v15; // al
  int v16; // ecx
  DWORD v17; // eax
  int v18; // eax
  unsigned int v19; // esi
  int v20; // eax
  void *v21; // esi
  int v22; // esi
  int v23; // ebx
  int i; // esi
  char *v25; // eax
  size_t v26; // [esp-4h] [ebp-13FCh]
  int v27; // [esp+0h] [ebp-13F8h]
  int v28; // [esp+0h] [ebp-13F8h]
  int v29; // [esp+10h] [ebp-13E8h]
  int v30; // [esp+14h] [ebp-13E4h]
  int v31; // [esp+18h] [ebp-13E0h]
  unsigned int v32; // [esp+18h] [ebp-13E0h]
  HANDLE v33; // [esp+1Ch] [ebp-13DCh] BYREF
  HANDLE hMutex; // [esp+20h] [ebp-13D8h] BYREF
  int v35; // [esp+24h] [ebp-13D4h]
  int v36; // [esp+28h] [ebp-13D0h]
  unsigned int v37; // [esp+2Ch] [ebp-13CCh]
  int v38[16]; // [esp+30h] [ebp-13C8h] BYREF
  unsigned __int8 Source[264]; // [esp+70h] [ebp-1388h] BYREF
  CHAR FileName[264]; // [esp+178h] [ebp-1280h] BYREF
  int v41[16]; // [esp+280h] [ebp-1178h] BYREF
  char v42[64]; // [esp+2C0h] [ebp-1138h] BYREF
  int v43[16]; // [esp+300h] [ebp-10F8h] BYREF
  CHAR v44[264]; // [esp+340h] [ebp-10B8h] BYREF
  CHAR v45[264]; // [esp+448h] [ebp-FB0h] BYREF
  unsigned __int8 Dest[128]; // [esp+550h] [ebp-EA8h] BYREF
  CHAR v47[264]; // [esp+5D0h] [ebp-E28h] BYREF
  char ArgList[264]; // [esp+6D8h] [ebp-D20h] BYREF
  char Destination[1032]; // [esp+7E0h] [ebp-C18h] BYREF
  char String2[1032]; // [esp+BE8h] [ebp-810h] BYREF
  char Buffer[1028]; // [esp+FF0h] [ebp-408h] BYREF

  v2 = Str;
  v3 = nullptr;
  v36 = a2;
  v4 = nullptr;
  v30 = 1;
  memset(v38, 0, sizeof(v38));
  memset(v41, 0, sizeof(v41));
  memset(v42, 0, sizeof(v42));
  memset(v43, 0, sizeof(v43));
  memset(ArgList, 0, 0x104u);
  memset(v47, 0, 0x104u);
  memset(Source, 0, 0x104u);
  memset(FileName, 0, 0x104u);
  memset(v45, 0, 0x104u);
  memset(v44, 0, 0x104u);
  memset(Buffer, 0, 0x400u);
  memset(Dest, 0, sizeof(Dest));
  hMutex = nullptr;
  v33 = nullptr;
  memset(Destination, 0, 0x401u);
  v31 = 0;
  v35 = 1;
  if ( !Str )
    return 0;
  IsiReadDb_s((int)&AddressString, (char)"ServerIP", (int)v41, 64);
  IsiGetWebPort(v42);
  IsiReadDb_s((int)&AddressString, (char)"WebProtocol", (int)v43, 64);
  IsiGetWebUrl(ArgList, 260);
  sub_10033BE0(v47, 0x104u);
  sub_1002C5E0(v47, 260, "\\IsAgent");
  if ( !_strnicmp(Str, "http", 4u) )
  {
    sub_1002E250((int)Str, (char *)Source);
    sub_100065C0(Buffer, 0x400u, "%s", (char)Str);
    v4 = strstr(Str, "://");
    if ( v4 )
    {
      v7 = v4 + 3;
      v37 = strlen(Str) - strlen(v4) + 3;
      v8 = strstr(v4 + 3, "/");
      if ( v8 )
      {
        v12 = strlen(Str);
        v32 = strlen(v8);
        memset(String2, 0, 0x401u);
        v26 = v12 - v32 - v37;
        v2 = Str;
        strncpy(String2, &Str[v37], v26);
        v13 = strstr(String2, ":");
        if ( v13 )
        {
          strncpy(Destination, String2, strlen(String2) - strlen(v13));
          v31 = 1;
          v6 = Source;
          v4 = nullptr;
        }
        else
        {
          v14 = 0;
          do
          {
            v15 = String2[v14++];
            ArgList[v14 + 263] = v15;
          }
          while ( v15 );
          v31 = 1;
          v6 = Source;
          v4 = nullptr;
        }
      }
      else
      {
        v9 = strstr(v4 + 3, ":");
        if ( v9 )
        {
          strncpy(Destination, v7, strlen(v4) - strlen(v9) - 3);
          v2 = Str;
          v6 = Source;
          v31 = 1;
          v4 = nullptr;
        }
        else
        {
          v10 = (char *)(Destination - v7);
          do
          {
            v11 = *v7++;
            v7[(_DWORD)v10 - 1] = v11;
          }
          while ( v11 );
          v2 = Str;
          v6 = Source;
          v31 = 1;
          v4 = nullptr;
        }
      }
    }
    else
    {
      v31 = 0;
      v6 = Source;
    }
  }
  else
  {
    if ( !_strnicmp(Str, dword_1007ECF8, 7u) )
      return 1;
    sub_1002E250((int)Str, (char *)Source);
    sub_100065C0(Buffer, 0x400u, "%sdownload/%s", (char)ArgList);
    v6 = (unsigned __int8 *)Str;
  }
  sub_1000EAA0(FileName, 0x104u, (int)v6, v27);
  sub_100065C0(v44, 0x104u, "%s\\Update\\%s.xml", (char)v47);
  sub_100065C0(v45, 0x104u, "%s.tmp", (char)FileName);
  v29 = sub_1002E480(FileName);
  v16 = sub_10022C30();
  v17 = 60000;
  if ( v16 )
    v17 = 0;
  if ( !sub_100366C0((int)"UpdateZip", v17, (int)&hMutex) )
  {
LABEL_35:
    if ( !Source[0] )
    {
      sub_10037B20(1, "If_Update.c", (int)"IsiUpdateEx", 699, (int)aIsiupdate_0, (int)v2);
      sub_100380F0(1, "If_Update.c", "IsiUpdateEx", 699, aIsiupdate_0, v2);
LABEL_82:
      sub_100367C0(v33);
      return v30;
    }
    sub_1002DF00(Source, Dest);
    sub_100366C0((int)Dest, 0xEA60u, (int)&v33);
    v19 = sub_1002DF90(v44);
    if ( v19 <= 0xC00 )
    {
      v4 = (char *)sub_1002FEE0(v44, (int)"If_Update.c", (int)"IsiUpdateEx", 719);
    }
    else
    {
      sub_10037B20(1, "If_Update.c", (int)"IsiUpdateEx", 713, (int)byte_100843C8, (int)v44);
      sub_100380F0(1, "If_Update.c", "IsiUpdateEx", 713, byte_100843C8, v44, v19);
    }
    v20 = v29;
    if ( v29 )
    {
      if ( !sub_10021FA0(Source) )
        goto LABEL_75;
      if ( !v4 )
      {
        sub_10037B20(1, "If_Update.c", (int)"IsiUpdateEx", 760, (int)aIsiupdate_1, (int)v44);
        sub_100380F0(1, "If_Update.c", "IsiUpdateEx", 760, aIsiupdate_1, v44);
        v30 = 1;
        goto LABEL_82;
      }
      v3 = (const char *)sub_100304E0(v4, "MSAC/Md5");
      if ( !v3 || !sub_10037770(FileName, (int)v38) )
      {
LABEL_75:
        if ( v4 )
        {
          v23 = sub_1002FCE0(v4, "MSAC/DependFile", v28);
          for ( i = 1; i <= v23; ++i )
          {
            v25 = (char *)sub_100304E0(v4, "MSAC/DependFile[%d]", i);
            if ( v25 )
            {
              v30 = IsiUpdateEx(v25, v36);
              if ( v30 != 1 )
                break;
            }
          }
LABEL_80:
          if ( v4 )
            sub_1002FA00(v4);
        }
        goto LABEL_82;
      }
      v21 = (void *)sub_1002CD40(v38, 16, 0);
      if ( !_stricmp((const char *)v21, v3) )
      {
        sub_10036850(v21);
        goto LABEL_75;
      }
      sub_10036850(v21);
      v20 = v29;
    }
    v22 = 3;
    if ( v20 )
      v22 = 30;
    while ( 1 )
    {
      if ( !sub_100238B0(v22) && (!v31 || !Destination[0] || !sub_10039220(Destination) && !sub_100386B0(Destination)) )
      {
        sub_100367C0(v33);
        return sub_1002E480(FileName);
      }
      if ( !sub_1003B980(Buffer, v45) && !sub_1003BA80(Buffer, v45) )
      {
        if ( sub_1002E480(FileName) )
        {
          v30 = 1;
        }
        else
        {
          sub_10037B20(1, "If_Update.c", (int)"IsiUpdateEx", 793, (int)aIsiupdate_2, (int)Buffer);
          sub_100380F0(1, "If_Update.c", "IsiUpdateEx", 793, aIsiupdate_2, Buffer);
          v30 = 0;
        }
        goto LABEL_80;
      }
      if ( !v35 )
        break;
      if ( !v3 )
      {
        if ( !v4 )
          break;
        v3 = (const char *)sub_100304E0(v4, "MSAC/Md5");
        if ( !v3 )
          break;
      }
      if ( !*v3 )
        break;
      memset(String2, 0, 0x104u);
      sub_10037870(v45, (int)String2, 260);
      if ( !String2[0] || !_stricmp(v3, String2) )
        break;
      sub_10037B20(1, "If_Update.c", (int)"IsiUpdateEx", 823, (int)byte_10084424, (int)Source);
      sub_100380F0(1, "If_Update.c", "IsiUpdateEx", 823, byte_10084424, Source);
      sub_1002DD10(v45);
      v30 = 0;
      v35 = 0;
    }
    if ( !sub_1002D540(v45, FileName) )
    {
      v30 = 0;
      goto LABEL_80;
    }
    sub_1002DD10(v45);
    if ( v36 )
      *(_DWORD *)v36 = 1;
    sub_10037B20(
      3,
      "If_Update.c",
      (int)"IsiUpdateEx",
      843,
      (int)"[IsiUpdate] Update file:[%s] successful",
      (int)FileName);
    sub_100380F0(3, "If_Update.c", "IsiUpdateEx", 843, "[IsiUpdate] Update file:[%s] successful", FileName);
    goto LABEL_75;
  }
  if ( !dword_10097440 )
  {
    if ( sub_10022C30() && !IsiIsSystem(v28) )
      goto LABEL_32;
    v18 = sub_10022C30();
    if ( sub_100238B0(v18 != 0 ? 30 : 3)
      || v31 && Destination[0] && (sub_10039220(Destination) || sub_100386B0(Destination)) )
    {
      sub_10022390();
LABEL_32:
      dword_10097440 = sub_10022C30();
    }
  }
  sub_100367C0(hMutex);
  if ( dword_10097440 )
    goto LABEL_35;
  result = v29;
  if ( !v29 )
    goto LABEL_35;
  return result;
}


==============================================================================
// CallOneModuleFunc  0x10023a60  (log function name)
// range 0x10023a60 - 0x10023e85  size=1061
int __fastcall sub_10023A60(char *Str, const CHAR *a2, int a3, int a4)
{
  HMODULE Library; // eax
  DWORD LastError; // eax
  FARPROC ProcAddress; // eax
  char ArgList[260]; // [esp+10h] [ebp-518h] BYREF
  char String2[260]; // [esp+114h] [ebp-414h] BYREF
  char Source[260]; // [esp+218h] [ebp-310h] BYREF
  CHAR LibFileName[260]; // [esp+31Ch] [ebp-20Ch] BYREF
  char Destination[260]; // [esp+420h] [ebp-108h] BYREF

  memset(String2, 0, sizeof(String2));
  memset(ArgList, 0, sizeof(ArgList));
  memset(LibFileName, 0, sizeof(LibFileName));
  sub_10037B20(2, "If_WebCall.c", (int)"CallOneModuleFunc", 149, (int)byte_100844FC, (int)Str);
  sub_100380F0(2, "If_WebCall.c", "CallOneModuleFunc", 149, byte_100844FC, Str, a2, a3);
  sub_1002E250((int)Str, String2);
  if ( !IsiUpdateEx(Str, 0) )
  {
    sub_10037B20(1, "If_WebCall.c", (int)"CallOneModuleFunc", 164, (int)"IsiUpdate:%s failed", (int)Str);
    sub_100380F0(1, "If_WebCall.c", "CallOneModuleFunc", 164, "IsiUpdate:%s failed", Str);
    memset(Destination, 0, sizeof(Destination));
    memset(Source, 0, sizeof(Source));
    sub_10033BE0(Destination, 0x104u);
    sub_1002C5E0(Destination, 260, "\\IsAgent");
    sub_1002E250((int)Str, Source);
    if ( !Source[0]
      || (strcat_s(Destination, 0x104u, SubBlock), strcat_s(Destination, 0x104u, Source), !sub_1002E480(Destination)) )
    {
      sub_10037B20(1, "If_WebCall.c", (int)"CallOneModuleFunc", 167, (int)byte_1008455C, (int)Str);
      sub_100380F0(1, "If_WebCall.c", "CallOneModuleFunc", 167, byte_1008455C, Str);
      return 0;
    }
    sub_10037B20(1, "If_WebCall.c", (int)"CallOneModuleFunc", 172, (int)byte_10084580, (int)Str);
    sub_100380F0(1, "If_WebCall.c", "CallOneModuleFunc", 172, byte_10084580, Str);
  }
  if ( !_strnicmp(Str, "HTTP", 4u) || !_stricmp(Str, String2) )
  {
    sub_10033BE0(ArgList, 0x104u);
    sub_1002C5E0(ArgList, 260, "\\IsAgent");
    sub_100065C0(LibFileName, 0x104u, "%s\\%s", (char)ArgList);
  }
  else
  {
    if ( _strnicmp(Str, dword_1007ECF8, 7u) )
    {
      sub_10037B20(1, "If_WebCall.c", (int)"CallOneModuleFunc", 193, (int)byte_100845A0, (int)Str);
      sub_100380F0(1, "If_WebCall.c", "CallOneModuleFunc", 193, byte_100845A0, Str);
      return 0;
    }
    sub_100065C0(LibFileName, 0x104u, "%s", (_BYTE)Str + 7);
  }
  Library = LoadLibraryExA(LibFileName, nullptr, 8u);
  if ( Library )
  {
    ProcAddress = GetProcAddress(Library, a2);
    if ( ProcAddress )
    {
      return ((int (__stdcall *)(int, int))ProcAddress)(a3, a4);
    }
    else
    {
      sub_10037B20(1, "If_WebCall.c", (int)"CallOneModuleFunc", 208, (int)byte_100845CC, (int)a2);
      sub_100380F0(1, "If_WebCall.c", "CallOneModuleFunc", 208, byte_100845CC, a2);
      return 0;
    }
  }
  else
  {
    GetLastError();
    sub_10037B20(1, "If_WebCall.c", (int)"CallOneModuleFunc", 200, (int)byte_100845B4, (int)LibFileName);
    LastError = GetLastError();
    sub_100380F0(1, "If_WebCall.c", "CallOneModuleFunc", 200, byte_100845B4, LibFileName, LastError);
    return 0;
  }
}


==============================================================================
// ConnectSvrAndRedirEx  0x10017e70  (log function name)
// range 0x10017e70 - 0x10018467  size=1527
LPCVOID __usercall IsiNotifyReconnectToSvr@<eax>(int a1@<edi>, _DWORD *a2)
{
  bool v2; // zf
  int v3; // eax
  int v4; // esi
  int v5; // eax
  int v6; // ecx
  int Db_l; // eax
  int v8; // eax
  int v9; // ecx
  LPVOID *v11; // eax
  DWORD TickCount; // eax
  int v13; // eax
  int v14; // edi
  const char *v15; // ebx
  LPCVOID v16; // edi
  const void *v17; // esi
  const void *v18; // eax
  const void *v19; // esi
  int v20; // [esp-1Ch] [ebp-57Ch]
  int v21; // [esp-14h] [ebp-574h]
  int v22; // [esp-10h] [ebp-570h]
  int v23; // [esp-Ch] [ebp-56Ch]
  int v24; // [esp-Ch] [ebp-56Ch]
  const char *v25; // [esp+4h] [ebp-55Ch]
  int String1; // [esp+8h] [ebp-558h]
  char *String1a; // [esp+8h] [ebp-558h]
  LPCVOID lpMem; // [esp+Ch] [ebp-554h] BYREF
  LPVOID v29; // [esp+10h] [ebp-550h] BYREF
  char Buffer[1024]; // [esp+14h] [ebp-54Ch] BYREF
  int v31[67]; // [esp+414h] [ebp-14Ch] BYREF
  CHAR AddressString[16]; // [esp+520h] [ebp-40h] BYREF
  __int128 v33; // [esp+530h] [ebp-30h]
  __int64 v34; // [esp+540h] [ebp-20h]
  char ArgList[16]; // [esp+548h] [ebp-18h] BYREF

  v23 = a1;
  *(_OWORD *)ArgList = 0;
  *(_OWORD *)AddressString = 0;
  v33 = 0;
  v34 = 0;
  memset(v31, 0, 0x104u);
  lpMem = nullptr;
  qword_10096ED0 = 0;
  *(_OWORD *)xmmword_10096ED8 = 0;
  *(_OWORD *)xmmword_10096D78 = 0;
  *(_OWORD *)xmmword_10096EB0 = 0;
  xmmword_10096EC0 = 0;
  *(_OWORD *)xmmword_10096D88 = 0;
  xmmword_10096D98 = 0;
  qword_10096DA8 = 0;
  v2 = IsiReadDb_l(0, "UseEx") == 1;
  v29 = (LPVOID)v2;
  if ( v2 )
  {
    IsiGetServerIPv4Ex(ArgList, 16);
    IsiGetServerIPv6Ex(AddressString, 40);
    Db_l = IsiReadDb_l(0, "ServerPortEx");
    v4 = Db_l;
    if ( Db_l <= 0 || Db_l > 0xFFFF )
      v4 = 37527;
    IsiReadDb_s((int)&::AddressString, (char)"WebProtocolEx", (int)v31, 260);
    v8 = IsiReadDb_l(0, "WebPortEx");
    if ( v8 <= 0 || v8 > 0xFFFF )
      sub_10056BD1(v9, (int)"443");
    IsiReadDb_l(0, "SPAPortEx");
  }
  else
  {
    IsiGetServerIPv4In(ArgList, 16);
    IsiGetServerIPv6In(AddressString, 40);
    v3 = IsiReadDb_l(0, "ServerPortIn");
    v4 = v3;
    if ( v3 <= 0 || v3 > 0xFFFF )
      v4 = 37527;
    IsiReadDb_s((int)&::AddressString, (char)"WebProtocolIn", (int)v31, 260);
    v5 = IsiReadDb_l(0, "WebPortIn");
    if ( v5 <= 0 || v5 > 0xFFFF )
      sub_10056BD1(v6, (int)"443");
    IsiReadDb_l(0, "SPAPortIn");
  }
  if ( !sub_10034420(ArgList) && !sub_10034500(AddressString) )
  {
    sub_10037B20(
      1,
      "If_Packet.c",
      (int)"IsiNotifyReconnectToSvr",
      418,
      (int)"[Network] ServerIPv4:[%s] ServerIPv6:[%s] Server IP is incorrect!",
      (int)ArgList);
    sub_100380F0(
      1,
      "If_Packet.c",
      "IsiNotifyReconnectToSvr",
      418,
      "[Network] ServerIPv4:[%s] ServerIPv6:[%s] Server IP is incorrect!",
      ArgList,
      AddressString);
    return nullptr;
  }
  sub_10037B20(
    3,
    "If_Packet.c",
    (int)"IsiNotifyReconnectToSvr",
    422,
    (int)"[Network] Get Server Default Connect Address: [%s:%u] or [%s]:%u UseEx:[%d]",
    (int)ArgList);
  sub_100380F0(
    3,
    "If_Packet.c",
    "IsiNotifyReconnectToSvr",
    422,
    "[Network] Get Server Default Connect Address: [%s:%u] or [%s]:%u UseEx:[%d]",
    ArgList,
    v4,
    AddressString,
    v4,
    v29);
  memset(Buffer, 0, sizeof(Buffer));
  v29 = nullptr;
  if ( sub_10038D70(ArgList)
    || sub_100385D0(ArgList)
    || sub_10038D90(AddressString)
    || (String1 = 0, sub_10038640(AddressString)) )
  {
    String1 = 1;
  }
  sub_10035AF0(HKEY_LOCAL_MACHINE, "SOFTWARE\\ISA", (HKEY)&stru_1008203C);
  sub_100065C0(
    Buffer,
    0x400u,
    "<Request><IPv4>%s</IPv4><IPv6>%s</IPv6><Priority>IPv4</Priority><Port>%u</Port><WebProtocol>%s</WebProtocol><WebPort"
    ">%d</WebPort><SPAPort>%d</SPAPort><ForceUseIPv6>%d</ForceUseIPv6></Request>",
    (char)ArgList);
  v11 = &v29;
  if ( !String1 )
    v11 = nullptr;
  v22 = (int)v11;
  TickCount = GetTickCount();
  sub_10028400(
    TickCount,
    (int)"_IsaCtrlCmd",
    (int)"<Head><Command>NotifyReconnectToSvr</Command></Head>",
    (int)Buffer,
    0,
    v22);
  if ( !v29 )
    return nullptr;
  v13 = sub_1002FE60(*((_DWORD *)v29 + 28), "If_Packet.c", "IsiNotifyReconnectToSvr", 446);
  v14 = v13;
  if ( v13 )
  {
    String1a = (char *)sub_100304E0(v13, "Reply/Result", v23);
    v15 = (const char *)sub_100304E0(v14, "Reply/Msg", v21);
    v25 = (const char *)sub_100304E0(v14, "Reply/IP", v20);
    if ( String1a && v15 )
    {
      if ( !_stricmp(String1a, "True") )
      {
        sub_10037B20(
          3,
          "If_Packet.c",
          (int)"IsiNotifyReconnectToSvr",
          456,
          (int)"[Network] Connect to Svr:[%s]:%u successful",
          (int)v25);
        sub_100380F0(
          3,
          "If_Packet.c",
          "IsiNotifyReconnectToSvr",
          456,
          "[Network] Connect to Svr:[%s]:%u successful",
          v25,
          v4);
        lpMem = (LPCVOID)1;
      }
      else
      {
        sub_10037B20(
          1,
          "If_Packet.c",
          (int)"IsiNotifyReconnectToSvr",
          461,
          (int)"[Network] Connect to Svr:[%s/%s]:%u fail = [%s]",
          (int)ArgList);
        sub_100380F0(
          1,
          "If_Packet.c",
          "IsiNotifyReconnectToSvr",
          461,
          "[Network] Connect to Svr:[%s/%s]:%u fail = [%s]",
          ArgList,
          AddressString,
          v4,
          v15);
      }
    }
    if ( a2 )
      *a2 = v14;
  }
  sub_1002AFA0(v29);
  v16 = lpMem;
  if ( lpMem )
  {
    lpMem = nullptr;
    v17 = (const void *)IsiBuildXmlPacket("HeartTest");
    IsiSendEx("HeartTest", (int)v17, &lpMem, 1, 3000);
    if ( v17 )
      sub_1002FA00(v17);
    if ( lpMem )
      sub_1002FA00(lpMem);
    v18 = (const void *)sub_100303D0("Head", 0, "If_Packet.c", "IsiBuildRequestWebHead", 116);
    v19 = v18;
    if ( v18 )
    {
      sub_1002FFB0(v18, "AgtReqstAui", "Head/TradeCode", v23);
      sub_1002FFB0(v19, "SwitchNetwork", "Head/WhatToDo", v24);
      IsiSendWebPacket(v19, 0, 0);
      sub_1002FA00(v19);
      return v16;
    }
  }
  return v16;
}


==============================================================================
// StartAssWebSocketServer  0x100277e0  (log function name)
// range 0x100277e0 - 0x10027a14  size=564
int sub_100277E0()
{
  int v0; // ebx
  DWORD TickCount; // eax
  const void *v2; // eax
  const void *v3; // esi
  const char *v4; // edi
  char *String1; // [esp+Ch] [ebp-40Ch]
  LPVOID lpMem; // [esp+10h] [ebp-408h] BYREF
  char Buffer[1024]; // [esp+14h] [ebp-404h] BYREF

  v0 = 0;
  lpMem = nullptr;
  memset(Buffer, 0, sizeof(Buffer));
  sub_10037B20(
    3,
    "IsaNetwork.c",
    (int)"StartAssWebSocketServer",
    213,
    (int)"[Network] Start WebSocket Accept Port:[%s:%d]",
    (int)"127.0.0.1");
  sub_100380F0(
    3,
    "IsaNetwork.c",
    "StartAssWebSocketServer",
    213,
    "[Network] Start WebSocket Accept Port:[%s:%d]",
    "127.0.0.1",
    36610);
  sub_100065C0(
    Buffer,
    0x400u,
    "<Request><WSIP>%s</WSIP><WSPort>%d</WSPort><WSSIP>%s</WSSIP><WSSPort>%d</WSSPort><CertPath>%s</CertPath><KeyPath>%s<"
    "/KeyPath><KeyPSW>%s</KeyPSW></Request>",
    (char)"127.0.0.1");
  TickCount = GetTickCount();
  sub_10028400(
    TickCount,
    (int)"_IsaCtrlCmd",
    (int)"<Head><Command>StartWebSocketAccept</Command></Head>",
    (int)Buffer,
    0,
    (int)&lpMem);
  if ( lpMem )
  {
    v2 = (const void *)sub_1002FE60(*((_DWORD *)lpMem + 28), "IsaNetwork.c", "StartAssWebSocketServer", 225);
    v3 = v2;
    if ( v2 )
    {
      String1 = (char *)sub_100304E0(v2, "Reply/Result");
      v4 = (const char *)sub_100304E0(v3, "Reply/Msg");
      if ( String1 && v4 )
      {
        if ( !_stricmp(String1, "True") )
        {
          sub_10037B20(
            3,
            "IsaNetwork.c",
            (int)"StartAssWebSocketServer",
            234,
            (int)"[Network] Listen WebSocket Port:[%s:%d] successful",
            (int)"127.0.0.1");
          sub_100380F0(
            3,
            "IsaNetwork.c",
            "StartAssWebSocketServer",
            234,
            "[Network] Listen WebSocket Port:[%s:%d] successful",
            "127.0.0.1",
            36610);
          v0 = 1;
        }
        else
        {
          sub_10037B20(
            1,
            "IsaNetwork.c",
            (int)"StartAssWebSocketServer",
            239,
            (int)"[Network] Listen WebSocket Port:[%s:%d] fail = [%s]",
            (int)"127.0.0.1");
          sub_100380F0(
            1,
            "IsaNetwork.c",
            "StartAssWebSocketServer",
            239,
            "[Network] Listen WebSocket Port:[%s:%d] fail = [%s]",
            "127.0.0.1",
            36610,
            v4);
        }
      }
      sub_1002FA00(v3);
    }
    sub_1002AFA0(lpMem);
  }
  return v0;
}


==============================================================================
// IsiAddIsfRecv  0x100265a0  (log function name)
// range 0x100265a0 - 0x10026694  size=244
void __cdecl IsiAddIsfRecv(unsigned __int8 *Str2, int a2)
{
  unsigned __int8 *v2; // esi
  int v3; // esi
  unsigned __int8 *v4; // ecx

  if ( dword_10096B30 )
  {
    EnterCriticalSection(&CriticalSection);
    v2 = dword_10096B38;
    if ( dword_10096B38 )
    {
      while ( _mbsicmp(v2, Str2) )
      {
        v2 = *((unsigned __int8 **)v2 + 33);
        if ( !v2 )
          goto LABEL_5;
      }
      *((_DWORD *)v2 + 32) = a2;
      LeaveCriticalSection(&CriticalSection);
    }
    else
    {
LABEL_5:
      v3 = sub_100367F0(0x88u, (int)"IsaFuncLoad.c", (int)"IsiAddIsfRecv", 681);
      sub_1002C660((char *)v3, 128, (char *)Str2);
      v4 = dword_10096B38;
      *(_DWORD *)(v3 + 128) = a2;
      *(_DWORD *)(v3 + 132) = v4;
      dword_10096B38 = (unsigned __int8 *)v3;
      sub_10037B20(
        3,
        "IsaFuncLoad.c",
        (int)"IsiAddIsfRecv",
        689,
        (int)"[IsaFuncLoad] Add TradeCode Recv: [%s] [%x]",
        (int)Str2);
      sub_100380F0(
        3,
        "IsaFuncLoad.c",
        "IsiAddIsfRecv",
        689,
        "[IsaFuncLoad] Add TradeCode Recv: [%s] [%x]",
        (const char *)Str2,
        a2);
      LeaveCriticalSection(&CriticalSection);
    }
  }
}


```

## IsaDriver.dll

```c
=== IsaDriver.dll : 2 targets ===

==============================================================================
// SetDriverPolicy  0x10006bf0  (log function name)
// range 0x10006bf0 - 0x10006d48  size=344
DWORD __stdcall SetDriverPolicy(const char *a1, DWORD dwIoControlCode, HKEY phkResult, BYTE *a4, DWORD a5)
{
  const char *v5; // esi
  int v6; // ecx
  int v7; // eax
  void *v8; // eax
  void *v9; // esi
  DWORD cbData; // [esp+Ch] [ebp-10Ch]
  CHAR SubKey[260]; // [esp+10h] [ebp-108h] BYREF

  memset(SubKey, 0, sizeof(SubKey));
  if ( !a1 || !phkResult )
    return 0;
  v5 = "Modify";
  if ( !a5 )
    v5 = "Delete";
  sub_1000ED00(
    3,
    "IsaDriver.c",
    (int)"SetDriverPolicy",
    256,
    (int)"[IsaDriver] SetDriverPolicy [%s] Type:[%s] is %s",
    (int)a1);
  sub_1000F2D0(
    3,
    "IsaDriver.c",
    "SetDriverPolicy",
    256,
    "[IsaDriver] SetDriverPolicy [%s] Type:[%s] is %s",
    a1,
    (const char *)phkResult,
    v5);
  sub_100010B0(v6, (int)SubKey, (int)"SYSTEM\\CurrentControlSet\\Services\\%s\\Parameters", (int)a1);
  if ( a5 )
    v7 = sub_1000E120(HKEY_LOCAL_MACHINE, SubKey, phkResult, a4, 3u, a5);
  else
    v7 = sub_1000DCC0(HKEY_LOCAL_MACHINE, SubKey, phkResult);
  cbData = v7;
  if ( dwIoControlCode )
  {
    v8 = (void *)sub_1000BB10(a1);
    v9 = v8;
    if ( v8 )
    {
      sub_1000BB90(v8, dwIoControlCode, nullptr, 0);
      sub_1000B3E0(v9);
    }
  }
  return cbData;
}


==============================================================================
// UnNeedDriver  0x10006590  (log function name)
// range 0x10006590 - 0x100066b7  size=295
int __stdcall UnNeedDriver(char *String1, HKEY phkResult)
{
  int v2; // edi

  v2 = 0;
  if ( !String1 || !phkResult )
    return 0;
  sub_1000ED00(
    3,
    "IsaDriver.c",
    (int)"UnNeedDriver",
    137,
    (int)"[IsaDriver] UnNeedDriver [%s] Policy:[%s]",
    (int)String1);
  sub_1000F2D0(
    3,
    "IsaDriver.c",
    "UnNeedDriver",
    137,
    "[IsaDriver] UnNeedDriver [%s] Policy:[%s]",
    String1,
    (const char *)phkResult);
  if ( !_stricmp(String1, "IsdUsb") )
  {
    if ( sub_10006EC0((int)"IsdUsb", phkResult) )
      return sub_10007380();
  }
  else if ( !_stricmp(String1, "IsdTdi") )
  {
    if ( sub_10006EC0((int)"IsdTdi", phkResult) )
      return sub_100073F0();
  }
  else if ( !_stricmp(String1, "IsdFile_ASM") )
  {
    if ( sub_10006EC0((int)"IsdFile_ASM", phkResult) )
      return sub_10007450();
  }
  else if ( !_stricmp(String1, "IsdNet") )
  {
    if ( sub_10006EC0((int)"IsdNet", phkResult) )
      return sub_100074B0();
  }
  return v2;
}


```

## ZtpModuleFunc.dll

```c
=== ZtpModuleFunc.dll : 6 targets ===

==============================================================================
// SetLoginRet  0x10063bb0  (log function name)
// range 0x10063bb0 - 0x100645e3  size=2611
char __stdcall SetLoginRet(const char *a1, char **a2)
{
  const void *v2; // edi
  void *v3; // esi
  const void *v4; // esi
  int v5; // eax
  const char *v6; // eax
  int v7; // eax
  const void *v8; // esi
  int v9; // eax
  int (__cdecl *v10)(const char *, const char *); // esi
  const char *v11; // eax
  const char *v12; // edx
  const char *v13; // eax
  char *v14; // esi
  const char *v15; // eax
  const char *v16; // edx
  int v17; // eax
  const char *v18; // eax
  const char *v19; // edx
  const char *v20; // eax
  const char *v21; // eax
  const char *v22; // edx
  const char *v23; // eax
  const char *v24; // edx
  unsigned int v25; // ecx
  int v26; // eax
  void **v27; // eax
  const char *v28; // eax
  bool v29; // cl
  size_t *v30; // esi
  int v31; // eax
  _Thrd_id_t v32; // eax
  _Thrd_id_t Id; // ecx
  _Thrd_id_t v34; // eax
  int v35; // eax
  const char *v36; // eax
  void **v37; // eax
  char *v38; // eax
  char *v39; // esi
  void *v40; // ecx
  char v42; // [esp-14h] [ebp-90h]
  char v43; // [esp-14h] [ebp-90h]
  char v44; // [esp-14h] [ebp-90h]
  char v45; // [esp-14h] [ebp-90h]
  char v46; // [esp-14h] [ebp-90h]
  char v47; // [esp-Ch] [ebp-88h]
  char v48; // [esp-8h] [ebp-84h]
  unsigned int v49; // [esp-4h] [ebp-80h]
  char v50; // [esp+0h] [ebp-7Ch]
  char v51; // [esp+0h] [ebp-7Ch]
  char v52; // [esp+0h] [ebp-7Ch]
  char v53; // [esp+0h] [ebp-7Ch]
  char v54; // [esp+0h] [ebp-7Ch]
  char v55; // [esp+0h] [ebp-7Ch]
  char v56; // [esp+0h] [ebp-7Ch]
  char v57; // [esp+0h] [ebp-7Ch]
  int v58; // [esp+0h] [ebp-7Ch]
  char v59; // [esp+0h] [ebp-7Ch]
  int v60; // [esp+0h] [ebp-7Ch]
  char v61; // [esp+0h] [ebp-7Ch]
  size_t v62; // [esp+10h] [ebp-6Ch]
  int v63; // [esp+10h] [ebp-6Ch]
  _Mtx_t v64; // [esp+18h] [ebp-64h]
  _Mtx_t v65; // [esp+18h] [ebp-64h]
  _Mtx_t v66; // [esp+18h] [ebp-64h]
  struct _Mtx_internal_imp_t *v67; // [esp+18h] [ebp-64h]
  int v68; // [esp+1Ch] [ebp-60h]
  size_t Size; // [esp+20h] [ebp-5Ch]
  _Cnd_t v70; // [esp+24h] [ebp-58h]
  struct _Cnd_internal_imp_t *v71; // [esp+24h] [ebp-58h]
  char v72; // [esp+29h] [ebp-53h]
  bool v73; // [esp+2Ah] [ebp-52h]
  char v74; // [esp+2Bh] [ebp-51h]
  unsigned __int8 v75; // [esp+2Bh] [ebp-51h]
  void *Block[5]; // [esp+2Ch] [ebp-50h] BYREF
  unsigned int v77; // [esp+40h] [ebp-3Ch]
  _Thrd_t v78; // [esp+44h] [ebp-38h] BYREF
  char String1[32]; // [esp+4Ch] [ebp-30h] BYREF
  int v80; // [esp+78h] [ebp-4h]

  v2 = nullptr;
  v74 = 0;
  Block[4] = nullptr;
  v77 = 15;
  LOBYTE(Block[0]) = 0;
  sub_10004720(Block, &unk_1008E02C, 4u);
  v3 = &unk_10085F55;
  v80 = 0;
  if ( a1 )
    LOBYTE(v3) = (_BYTE)a1;
  sub_1006A300(2, "ZtpLoginRetFunc.cpp", (int)"SetLoginRet", 100, aSetloginret_1, (char)v3);
  sub_1006A8D0(2, (int)"ZtpLoginRetFunc.cpp", (int)"SetLoginRet", 100, aSetloginret_1, (char)v3);
  v4 = (const void *)sub_1006CBE0("ASM", 0, "ZtpLoginRetFunc.cpp", "SetLoginRet", 102);
  v68 = (int)v4;
  if ( !v4 )
  {
    sub_10004720(Block, &unk_1008E058, 0x1Au);
    goto LABEL_81;
  }
  if ( strlen(a1) )
  {
    v5 = sub_1006C900(a1, "ZtpLoginRetFunc.cpp", "SetLoginRet", 115);
    v2 = (const void *)v5;
    if ( !v5 )
    {
      sub_10004720(Block, &unk_1008E08C, 0x16u);
      goto LABEL_80;
    }
    if ( sub_1006CDD0(v5, "ASM/id", v50) )
      IsiDeleteDb(&unk_10085F55, "NeedSetLoginRet");
    v6 = (const char *)sub_1006CDD0((int)v2, "ASM/TokenReNew", v51);
    if ( v6 && *v6 && atoi(v6) == 1 )
    {
      v64 = nullptr;
      v70 = (_Cnd_t)IsiBuildRequestWebHead("AgtReqstAui", "SrvMsgNotice");
      if ( !v70 )
      {
        sub_1006A300(
          1,
          "ZtpLoginRetFunc.cpp",
          (int)"NotifyTokenReNewToAssUI",
          64,
          "IsiBuildRequestWebHead failed.",
          v52);
        sub_1006A8D0(
          1,
          (int)"ZtpLoginRetFunc.cpp",
          (int)"NotifyTokenReNewToAssUI",
          64,
          "IsiBuildRequestWebHead failed.",
          v42);
LABEL_23:
        sub_1006A300(1, "ZtpLoginRetFunc.cpp", (int)"SetLoginRet", 135, "NotifyTokenReNewToAssUI Failed.", v52);
        sub_1006A8D0(1, (int)"ZtpLoginRetFunc.cpp", (int)"SetLoginRet", 135, "NotifyTokenReNewToAssUI Failed.", v45);
        goto LABEL_24;
      }
      v7 = sub_1006CBE0("ASM", 0, "ZtpLoginRetFunc.cpp", "NotifyTokenReNewToAssUI", 67);
      v8 = (const void *)v7;
      if ( v7 )
      {
        sub_1006C980(v7, (int)"TokenReNew", "ASM/WhatToDo", v52);
        v64 = (_Mtx_t)IsiSendWebPacket(v70, v8, 0);
        if ( !v64 )
        {
          sub_1006A300(
            1,
            "ZtpLoginRetFunc.cpp",
            (int)"NotifyTokenReNewToAssUI",
            79,
            "IsiSendWebPacket To AssUI Failed.",
            v52);
          sub_1006A8D0(
            1,
            (int)"ZtpLoginRetFunc.cpp",
            (int)"NotifyTokenReNewToAssUI",
            79,
            "IsiSendWebPacket To AssUI Failed.",
            v44);
        }
      }
      else
      {
        sub_1006A300(1, "ZtpLoginRetFunc.cpp", (int)"NotifyTokenReNewToAssUI", 70, "cutil_xml_new failed.", v52);
        sub_1006A8D0(1, (int)"ZtpLoginRetFunc.cpp", (int)"NotifyTokenReNewToAssUI", 70, "cutil_xml_new failed.", v43);
      }
      sub_1006C720(v70);
      if ( v8 )
        sub_1006C720(v8);
      if ( !v64 )
        goto LABEL_23;
    }
LABEL_24:
    v9 = sub_1006CE70((int)v2, "ASM/LoginRet", v52);
    v10 = stricmp;
    v62 = v9;
    v72 = 0;
    v75 = 1;
    v73 = 0;
    if ( v9 == 1 )
    {
      v11 = (const char *)sub_1006CDD0((int)v2, "ASM/UserID", v53);
      v12 = v11;
      if ( v11 && strlen(v11) )
        IsiWriteDb_s(&unk_10085F55, "UserID", v12, strlen(v12));
      v13 = (const char *)sub_1006CDD0((int)v2, "ASM/token", v54);
      v14 = (char *)v13;
      v65 = (_Mtx_t)v13;
      if ( v13 && strlen(v13) )
      {
        if ( dword_100A0868 )
        {
          v49 = strlen(v14);
          v14 = (char *)v65;
          if ( !(unsigned __int8)sub_1000F680(v65, v49) )
          {
            sub_1006A300(2, "ZtpLoginRetFunc.cpp", (int)"SetLoginRet", 156, (char *)&byte_1008E104, (char)v65);
            sub_1006A8D0(2, (int)"ZtpLoginRetFunc.cpp", (int)"SetLoginRet", 156, (char *)&byte_1008E104, (char)v65);
            v72 = 1;
          }
        }
        sub_10004720(&dword_100A0858, v14, strlen(v14));
        IsiWriteDb_s(&unk_10085F55, "Token", v14, strlen(v14));
      }
      v15 = (const char *)sub_1006CDD0((int)v2, "ASM/PriorLink", v55);
      v16 = v15;
      if ( v15 && strlen(v15) )
      {
        v17 = atoi(v16);
        IsiWriteDb_l(&unk_10085F55, "PriorLink", v17);
      }
      v18 = (const char *)sub_1006CDD0((int)v2, "ASM/VpnType", v56);
      v19 = v18;
      if ( v18 && strlen(v18) )
        IsiWriteDb_s(&unk_10085F55, "VpnType", v19, strlen(v19));
      v20 = (const char *)sub_1006CDD0((int)v2, "ASM/ZtpUser", v57);
      if ( v20 )
      {
        v73 = atoi(v20) != 0;
        IsiWriteDb_l(&unk_10085F55, "ZtpUserByServer", v73);
      }
      else if ( IsiReadDb_l(&unk_10085F55, "ZtpUserByServer") == -1 )
      {
        v73 = sub_1000DCA0(v58) != 0;
        IsiWriteDb_l(&unk_10085F55, "ZtpUserByServer", v73);
        IsiDeleteDb(&unk_10085F55, "ZtpUser");
      }
      else
      {
        v73 = IsiReadDb_l(&unk_10085F55, "ZtpUserByServer") == 1;
      }
      v21 = (const char *)sub_1006CDD0((int)v2, "ASM/IPIsInException", v58);
      v22 = v21;
      if ( v21 && strlen(v21) )
      {
        v75 = atoi(v22) == 0;
        IsiWriteDb_l(&unk_10085F55, "NeedSPA", v75);
      }
      else
      {
        v75 = IsiReadDb_l(&unk_10085F55, "NeedSPA") != 0;
        sub_1006A300(2, "ZtpLoginRetFunc.cpp", (int)"SetLoginRet", 206, (char *)&byte_1008E184, v75);
        sub_1006A8D0(2, (int)"ZtpLoginRetFunc.cpp", (int)"SetLoginRet", 206, (char *)&byte_1008E184, v75);
      }
      v23 = (const char *)sub_1006CDD0((int)v2, "ASM/SwitchMode", v59);
      v24 = v23;
      if ( v23 )
      {
        v25 = strlen(v23);
        v10 = stricmp;
        if ( v25 )
        {
          v26 = stricmp(v24, "InternalFirst");
          IsiWriteDb_l(&unk_10085F55, "PriorLink", -(v26 != 0));
        }
        goto LABEL_57;
      }
    }
    else
    {
      if ( v9 )
      {
LABEL_57:
        Size = sub_1006CE70((int)v2, "ASM/WaitResult", v53);
        v28 = (const char *)sub_1006CDD0((int)v2, "ASM/VpnType", v48);
        if ( v28 )
        {
          v29 = v10(v28, "vpn") == 0;
        }
        else
        {
          memset(String1, 0, sizeof(String1));
          v29 = IsiReadDb_s(&unk_10085F55, "VpnType", String1, 16) > 0 && !v10(String1, "vpn");
        }
        LOBYTE(v66) = v75;
        BYTE2(v66) = v73;
        BYTE1(v66) = v29;
        HIBYTE(v66) = v72;
        v30 = (size_t *)operator new(8u);
        *v30 = v62;
        v30[1] = (size_t)v66;
        LOBYTE(v80) = 1;
        memset(&String1[12], 0, 20);
        sub_1000F3B0(v60);
        *(_DWORD *)&String1[12] = &std::_LaunchPad<std::unique_ptr<std::tuple<_lambda_8f4f1183b7d81fbb968f0df53053d774_>>>::`vftable';
        *(_DWORD *)&String1[28] = v30;
        LOBYTE(v80) = 2;
        sub_1000F510(&String1[12], &v78);
        if ( *(_DWORD *)&String1[28] )
          sub_100692F6(*(void **)&String1[28]);
        LOBYTE(v80) = 3;
        v71 = *(struct _Cnd_internal_imp_t **)&String1[16];
        v67 = *(struct _Mtx_internal_imp_t **)&String1[20];
        v31 = Mtx_unlock(*(_Mtx_t *)&String1[20]);
        if ( v31 )
          std::_Throw_C_error(v31);
        Mtx_destroy(v67);
        Cnd_destroy(v71);
        LOBYTE(v80) = 4;
        if ( Size == 1 )
        {
          if ( !v78._Id )
          {
            std::_Throw_Cpp_error(1);
            if ( !v78._Id )
              std::_Throw_Cpp_error(1);
          }
          v32 = Thrd_id();
          Id = v78._Id;
          if ( v78._Id == v32 )
          {
            std::_Throw_Cpp_error(5);
            Id = v78._Id;
          }
          if ( Thrd_join((_Thrd_t)__PAIR64__(Id, (unsigned int)v78._Hnd), nullptr) )
            std::_Throw_Cpp_error(2);
        }
        else
        {
          v34 = v78._Id;
          if ( !v78._Id )
          {
            std::_Throw_Cpp_error(1);
            v34 = v78._Id;
          }
          v35 = Thrd_detach((_Thrd_t)__PAIR64__(v34, (unsigned int)v78._Hnd));
          if ( v35 )
            std::_Throw_C_error(v35);
        }
        v78._Id = 0;
        v78._Hnd = nullptr;
        v74 = 1;
        goto LABEL_80;
      }
      IsiDeleteDb(&unk_10085F55, "UserID");
      IsiDeleteDb(&unk_10085F55, "Token");
      IsiDeleteDb(&unk_10085F55, "PriorLink");
      IsiDeleteDb(&unk_10085F55, "VpnType");
      IsiDeleteDb("AsmAssistant", "VirtualIP");
      dword_100A0868 = 0;
      v27 = &dword_100A0858;
      if ( (unsigned int)dword_100A086C >= 0x10 )
        v27 = (void **)dword_100A0858;
      *(_BYTE *)v27 = 0;
    }
    v10 = stricmp;
    goto LABEL_57;
  }
  sub_10004720(Block, &unk_1008E074, 0x14u);
LABEL_80:
  v4 = (const void *)v68;
LABEL_81:
  v36 = "true";
  if ( !v74 )
    v36 = "false";
  sub_1006C980((int)v4, (int)v36, "ASM/Result", v50);
  v37 = Block;
  if ( v77 >= 0x10 )
    v37 = (void **)Block[0];
  sub_1006C980((int)v4, (int)v37, "ASM/ResultMsg", v47);
  if ( a2 )
  {
    v63 = sub_1006C810((int)v4, nullptr, 0);
    v38 = (char *)GlobalAlloc(0, v63 + 1);
    v39 = v38;
    if ( v38 )
    {
      memset(v38, 0, v63 + 1);
      sub_1006C810(v68, v39, v63);
      *a2 = v39;
    }
    else
    {
      sub_1006A300(1, "ZtpLoginRetFunc.cpp", (int)"SetLoginRet", 370, "SetLoginRet-maybe no more memory", v61);
      sub_1006A8D0(1, (int)"ZtpLoginRetFunc.cpp", (int)"SetLoginRet", 370, "SetLoginRet-maybe no more memory", v46);
      *a2 = nullptr;
    }
    v4 = (const void *)v68;
  }
  if ( v2 )
    sub_1006C720(v2);
  if ( v4 )
    sub_1006C720(v4);
  if ( v77 >= 0x10 )
  {
    v40 = Block[0];
    if ( v77 + 1 >= 0x1000 )
    {
      v40 = *((void **)Block[0] - 1);
      if ( (unsigned int)((char *)Block[0] - (char *)v40 - 4) > 0x1F )
        invalid_parameter_noinfo_noreturn();
    }
    sub_100692F6(v40);
  }
  return v74;
}


==============================================================================
// PostSPAToServer  0x10067830  (log function name)
// range 0x10067830 - 0x100681ee  size=2494
bool __stdcall PostSPAToServer(int ArgList, _DWORD *a2)
{
  int v2; // eax
  void *v3; // esi
  int v4; // esi
  int v5; // edi
  int v6; // eax
  bool v7; // cl
  int v8; // eax
  void *v9; // esi
  void *v10; // edx
  int v11; // eax
  void *v12; // edx
  int v13; // eax
  void *WebPortIn; // eax
  _DWORD *v15; // edi
  int v16; // esi
  _DWORD *v17; // esi
  void *ASMServerPortIn; // eax
  char v19; // al
  void *v20; // edx
  const char *v21; // eax
  void **v22; // eax
  int (*v23)(void); // edi
  int Error; // esi
  const char *v25; // ecx
  unsigned int v26; // eax
  void *v27; // eax
  _DWORD *v28; // esi
  char *v29; // ecx
  int AgentID; // eax
  int v31; // esi
  int v32; // eax
  int v33; // edi
  HGLOBAL v34; // esi
  const void *v35; // edi
  void *v36; // ecx
  int v37; // eax
  int v39; // [esp-38h] [ebp-1E8h]
  char v40; // [esp-14h] [ebp-1C4h]
  char v41; // [esp-14h] [ebp-1C4h]
  size_t v42; // [esp-10h] [ebp-1C0h]
  char v43; // [esp-Ch] [ebp-1BCh]
  char v44; // [esp+0h] [ebp-1B0h]
  char v45; // [esp+0h] [ebp-1B0h]
  char v46; // [esp+0h] [ebp-1B0h]
  char v47; // [esp+0h] [ebp-1B0h]
  char TickCount; // [esp+Ch] [ebp-1A4h]
  LPCVOID lpMem; // [esp+14h] [ebp-19Ch]
  LPCVOID v50; // [esp+18h] [ebp-198h]
  HANDLE IcmpHandle; // [esp+1Ch] [ebp-194h] BYREF
  bool v52; // [esp+23h] [ebp-18Dh]
  _BYTE Src[56]; // [esp+24h] [ebp-18Ch] BYREF
  _DWORD v54[4]; // [esp+5Ch] [ebp-154h] BYREF
  _BYTE v55[24]; // [esp+74h] [ebp-13Ch] BYREF
  _BYTE v56[144]; // [esp+8Ch] [ebp-124h] BYREF
  IPAddr DestinationAddress[2]; // [esp+11Ch] [ebp-94h]
  void *Block[4]; // [esp+124h] [ebp-8Ch] BYREF
  int v59; // [esp+134h] [ebp-7Ch]
  unsigned int v60; // [esp+138h] [ebp-78h]
  char *cp[3]; // [esp+13Ch] [ebp-74h] BYREF
  int v62[2]; // [esp+148h] [ebp-68h] BYREF
  unsigned int v63; // [esp+150h] [ebp-60h]
  LPVOID ReplyBuffer; // [esp+154h] [ebp-5Ch] BYREF
  char Str[16]; // [esp+158h] [ebp-58h] BYREF
  __int128 v66; // [esp+168h] [ebp-48h]
  __int64 v67; // [esp+178h] [ebp-38h]
  char RequestData[15]; // [esp+180h] [ebp-30h] BYREF
  __int128 v69; // [esp+18Fh] [ebp-21h]
  char v70; // [esp+19Fh] [ebp-11h]
  int v71; // [esp+1ACh] [ebp-4h]

  if ( dword_100AB910 > *(_DWORD *)(*((_DWORD *)NtCurrentTeb()->ThreadLocalStoragePointer + TlsIndex) + 4) )
  {
    _Init_thread_header(&dword_100AB910);
    if ( dword_100AB910 == -1 )
    {
      Mtx_init_in_situ((_Mtx_t)&unk_100AB914, 2);
      atexit(sub_100806D0);
      _Init_thread_footer(&dword_100AB910);
    }
  }
  DestinationAddress[1] = 0;
  DestinationAddress[0] = (IPAddr)&unk_100AB914;
  v2 = Mtx_lock((_Mtx_t)&unk_100AB914);
  if ( v2 )
    std::_Throw_C_error(v2);
  LOBYTE(DestinationAddress[1]) = 1;
  v71 = 0;
  TickCount = GetTickCount();
  sub_1006A300(2, "ZtpSPAFunc.cpp", (int)"PostSPAToServer", 419, "PostSPAToServer-----%d Enter", TickCount);
  sub_1006A8D0(2, (int)"ZtpSPAFunc.cpp", (int)"PostSPAToServer", 419, "PostSPAToServer-----%d Enter", TickCount);
  lpMem = nullptr;
  v59 = 0;
  v60 = 15;
  LOBYTE(Block[0]) = 0;
  sub_10004720(Block, &unk_1008E02C, 4u);
  LOBYTE(v71) = 1;
  v67 = 0;
  *(_OWORD *)Str = 0;
  v66 = 0;
  sub_10050A10();
  LOBYTE(v71) = 2;
  v3 = &unk_10085F55;
  v52 = 0;
  if ( ArgList )
    LOBYTE(v3) = ArgList;
  sub_1006A300(2, "ZtpSPAFunc.cpp", (int)"PostSPAToServer", 431, (char *)&byte_1008E88C, (char)v3);
  sub_1006A8D0(2, (int)"ZtpSPAFunc.cpp", (int)"PostSPAToServer", 431, (char *)&byte_1008E88C, (char)v3);
  v4 = sub_1006CBE0("ASM", 0, "ZtpSPAFunc.cpp", "PostSPAToServer", 433);
  v50 = (LPCVOID)v4;
  if ( !v4 )
  {
    sub_10004720(Block, byte_1008E898, 0xEu);
    goto LABEL_42;
  }
  v5 = sub_1006C900(ArgList, "ZtpSPAFunc.cpp", "PostSPAToServer", 440);
  lpMem = (LPCVOID)v5;
  if ( !v5 )
  {
    sub_10004720(Block, byte_1008E8A8, 0xAu);
    goto LABEL_42;
  }
  IsiGetServerIP(Str);
  if ( !sub_1006B5B0(Str) )
  {
    v8 = sub_1006CDD0(v5, "ASM/SPAType", v44);
    v9 = &unk_10085F55;
    v10 = &unk_10085F55;
    if ( v8 )
      v10 = (void *)v8;
    sub_10004720(v54, v10, strlen((const char *)v10));
    v11 = sub_1006CDD0((int)lpMem, "ASM/AuthData", v45);
    v12 = &unk_10085F55;
    if ( v11 )
      v12 = (void *)v11;
    sub_10004720(v55, v12, strlen((const char *)v12));
    v13 = sub_1006CDD0((int)lpMem, "ASM/DevData", v46);
    if ( v13 )
      v9 = (void *)v13;
    sub_10004720(v56, v9, strlen((const char *)v9));
    v62[0] = 0;
    v62[1] = 0;
    v63 = 0;
    LOBYTE(v71) = 3;
    WebPortIn = (void *)IsiGetWebPortIn();
    ReplyBuffer = WebPortIn;
    if ( !WebPortIn || WebPortIn == (void *)-1 )
    {
      IcmpHandle = (HANDLE)443;
      sub_10052300(0, &IcmpHandle);
      v15 = (_DWORD *)v63;
      v16 = v62[1];
      IcmpHandle = (HANDLE)80;
      if ( v63 != v62[1] )
      {
        *(_DWORD *)v62[1] = 80;
        v17 = (_DWORD *)(v16 + 4);
        v62[1] = (int)v17;
LABEL_28:
        ASMServerPortIn = (void *)IsiGetASMServerPortIn();
        ReplyBuffer = ASMServerPortIn;
        if ( !ASMServerPortIn || ASMServerPortIn == (void *)-1 )
        {
          IcmpHandle = (HANDLE)37527;
          if ( v15 == v17 )
          {
            sub_10052300(v17, &IcmpHandle);
          }
          else
          {
            *v17 = 37527;
            v62[1] = (int)(v17 + 1);
          }
        }
        else if ( v15 == v17 )
        {
          sub_10052300(v17, &ReplyBuffer);
        }
        else
        {
          *v17 = ASMServerPortIn;
          v62[1] = (int)(v17 + 1);
        }
        ReplyBuffer = (LPVOID)sub_10066CE0(Src, (int)v62, (int)Block);
        if ( IsiGetUseEx() )
        {
          if ( ((unsigned __int8)ReplyBuffer & 2) == 0 )
          {
LABEL_38:
            v19 = 0;
LABEL_39:
            v52 = v19;
            v20 = &unk_1008E02C;
            if ( !v19 )
              v20 = &unk_1008E8F0;
            sub_10004720(Block, v20, strlen((const char *)v20));
            sub_1006A300(2, "ZtpSPAFunc.cpp", (int)"PostSPAToServer", 499, aPostspa_0, (char)ReplyBuffer);
            sub_1006A8D0(2, (int)"ZtpSPAFunc.cpp", (int)"PostSPAToServer", 499, aPostspa_0, (char)ReplyBuffer);
            v4 = (int)v50;
            sub_100672B0((char)v50, v39);
            LOBYTE(v71) = 2;
            sub_1000F610(v62);
            goto LABEL_42;
          }
        }
        else if ( ((unsigned __int8)ReplyBuffer & 1) == 0 )
        {
          goto LABEL_38;
        }
        v19 = 1;
        goto LABEL_39;
      }
      sub_10052300(v62[1], &IcmpHandle);
    }
    else
    {
      sub_10052300(0, &ReplyBuffer);
    }
    v17 = (_DWORD *)v62[1];
    v15 = (_DWORD *)v63;
    goto LABEL_28;
  }
  v6 = sub_1006F720((char)Str);
  v7 = v6 != 0;
  v52 = v6 != 0;
  if ( v6 )
    goto LABEL_43;
  sub_10004720(Block, &unk_1008E8B4, 0x12u);
  sub_10004120(Block, Str);
  sub_10004120(Block, "]");
LABEL_42:
  v7 = v52;
LABEL_43:
  v21 = "true";
  if ( !v7 )
    v21 = "false";
  sub_1006C980(v4, (int)v21, "ASM/Result", v44);
  v22 = Block;
  if ( v60 >= 0x10 )
    v22 = (void **)Block[0];
  sub_1006C980(v4, (int)v22, "ASM/ResultMsg", v43);
  v23 = IsiIsOnline;
  if ( !v52 )
  {
    v62[1] = 0;
    v63 = 15;
    LOBYTE(cp[0]) = 0;
    sub_10004720(cp, Str, strlen(Str));
    ReplyBuffer = nullptr;
    Error = 0;
    IcmpHandle = IcmpCreateFile();
    if ( IcmpHandle != (HANDLE)-1 )
    {
      v25 = (const char *)cp;
      if ( v63 >= 0x10 )
        v25 = cp[0];
      v26 = inet_addr(v25);
      strcpy(RequestData, "ABCDEFGHIJKLMN");
      DestinationAddress[1] = v26;
      v69 = 0;
      v70 = 0;
      v27 = malloc(0x100u);
      ReplyBuffer = v27;
      if ( v27 )
      {
        memset(v27, 0, 0x100u);
        v28 = ReplyBuffer;
        if ( IcmpSendEcho(
               IcmpHandle,
               DestinationAddress[1],
               RequestData,
               strlen(RequestData),
               nullptr,
               ReplyBuffer,
               0x100u,
               0x1F4u) )
        {
          Error = v28[1];
        }
        else
        {
          Error = WSAGetLastError();
        }
      }
      if ( IcmpHandle )
        IcmpCloseHandle(IcmpHandle);
    }
    free(ReplyBuffer);
    if ( v63 >= 0x10 )
    {
      v29 = cp[0];
      if ( v63 + 1 >= 0x1000 )
      {
        v29 = *((char **)cp[0] - 1);
        if ( (unsigned int)(cp[0] - v29 - 4) > 0x1F )
          invalid_parameter_noinfo_noreturn();
      }
      sub_100692F6(v29);
    }
    v62[1] = 0;
    v63 = 15;
    LOBYTE(cp[0]) = 0;
    if ( Error == 1231 || Error == 11050 )
    {
      v4 = (int)v50;
      sub_1006C980((int)v50, (int)"false", "ASM/IsPrepared", v47);
      goto LABEL_76;
    }
    goto LABEL_75;
  }
  AgentID = IsiGetAgentID();
  if ( (!AgentID || AgentID == 0xFFFFFFF) && (unsigned __int8)sub_1000F680("Auth", 4) )
  {
    v31 = 0;
    if ( !IsiIsOnline() )
    {
      do
      {
        v32 = v31++;
        if ( v32 >= 60 )
          break;
        Sleep(0x1F4u);
      }
      while ( !IsiIsOnline() );
      v23 = IsiIsOnline;
    }
    IsiUpdateAgentInfo();
LABEL_75:
    v4 = (int)v50;
  }
LABEL_76:
  if ( (v23() != 0) == v52 )
    IsiNotifyAgentStateToAssUI();
  if ( !a2 )
    goto LABEL_81;
  v33 = sub_1006C810(v4, nullptr, 0);
  v34 = GlobalAlloc(0, v33 + 1);
  if ( !v34 )
  {
    sub_1006A300(1, "ZtpSPAFunc.cpp", (int)"PostSPAToServer", 550, "maybe no more memory", v47);
    sub_1006A8D0(1, (int)"ZtpSPAFunc.cpp", (int)"PostSPAToServer", 550, "maybe no more memory", v40);
    *a2 = 0;
LABEL_81:
    v35 = v50;
    goto LABEL_82;
  }
  memset(v34, 0, v33 + 1);
  v42 = v33;
  v35 = v50;
  sub_1006C810((int)v50, (char *)v34, v42);
  *a2 = v34;
LABEL_82:
  if ( lpMem )
    sub_1006C720(lpMem);
  if ( v35 )
    sub_1006C720(v35);
  if ( byte_100AB770 && v52 )
  {
    sub_1006A300(2, "ZtpSPAFunc.cpp", (int)"PostSPAToServer", 572, (char *)&byte_1008E94C, v47);
    sub_1006A8D0(2, (int)"ZtpSPAFunc.cpp", (int)"PostSPAToServer", 572, (char *)&byte_1008E94C, v41);
    byte_100A07C4 = 1;
  }
  sub_1006A300(2, "ZtpSPAFunc.cpp", (int)"PostSPAToServer", 576, "PostSPAToServer-----%d Leave", TickCount);
  sub_1006A8D0(2, (int)"ZtpSPAFunc.cpp", (int)"PostSPAToServer", 576, "PostSPAToServer-----%d Leave", TickCount);
  sub_10053640(Src);
  LOBYTE(v71) = 0;
  if ( v60 >= 0x10 )
  {
    v36 = Block[0];
    if ( v60 + 1 >= 0x1000 )
    {
      v36 = *((void **)Block[0] - 1);
      if ( (unsigned int)((char *)Block[0] - (char *)v36 - 4) > 0x1F )
        invalid_parameter_noinfo_noreturn();
    }
    sub_100692F6(v36);
  }
  v59 = 0;
  v60 = 15;
  LOBYTE(Block[0]) = 0;
  v71 = 4;
  v37 = Mtx_unlock((_Mtx_t)&unk_100AB914);
  if ( v37 )
    std::_Throw_C_error(v37);
  return v52;
}


==============================================================================
// TestServerLinkable  0x10065790  (log function name)
// range 0x10065790 - 0x10066773  size=4067
int __thiscall sub_10065790(char *Src)
{
  int v2; // eax
  int v3; // ecx
  int *v4; // esi
  int v5; // eax
  int v6; // ecx
  void **v7; // ecx
  size_t v8; // eax
  char *v9; // ecx
  int v10; // ecx
  void **v11; // ecx
  size_t v12; // eax
  int v13; // ecx
  int v14; // ecx
  _DWORD *v15; // esi
  unsigned int v16; // edi
  char v17; // bl
  void **v18; // eax
  void **v19; // eax
  void **v20; // eax
  unsigned int v21; // esi
  char v22; // di
  void **v23; // eax
  void **v24; // eax
  void **v25; // eax
  HANDLE *v26; // ebx
  char *v27; // edi
  _DWORD *ThreadLocalStoragePointer; // eax
  int v29; // ecx
  void **v30; // eax
  size_t v31; // esi
  int v32; // eax
  void *v33; // eax
  HANDLE *v34; // edi
  void *v35; // eax
  HANDLE *v36; // esi
  void **v37; // eax
  _DWORD *v38; // eax
  void *v39; // eax
  HANDLE *v40; // esi
  void **v41; // eax
  _DWORD *v42; // eax
  void **v43; // eax
  void *v44; // eax
  HANDLE *v45; // esi
  void **v46; // eax
  _DWORD *v47; // esi
  void *v48; // eax
  HANDLE *v49; // esi
  void **v50; // eax
  _DWORD *v51; // eax
  void *v52; // eax
  void **v53; // eax
  _DWORD *v54; // eax
  char LastError; // al
  char v56; // al
  int v57; // esi
  unsigned int v58; // eax
  bool v59; // cc
  HANDLE *v60; // edi
  unsigned int v61; // ebx
  int v62; // esi
  HANDLE *v63; // eax
  void *v64; // ecx
  void *v65; // ecx
  _BYTE v67[24]; // [esp+10h] [ebp-2D8h] BYREF
  int v68; // [esp+28h] [ebp-2C0h]
  int v69; // [esp+2Ch] [ebp-2BCh]
  int v70; // [esp+30h] [ebp-2B8h]
  int v71; // [esp+34h] [ebp-2B4h]
  int Db_l; // [esp+38h] [ebp-2B0h]
  PVOID WebPortIn; // [esp+3Ch] [ebp-2ACh]
  PVOID Context; // [esp+40h] [ebp-2A8h]
  char *v75; // [esp+44h] [ebp-2A4h]
  void *Block[2]; // [esp+48h] [ebp-2A0h]
  void *v77[4]; // [esp+50h] [ebp-298h] BYREF
  size_t v78; // [esp+60h] [ebp-288h]
  unsigned int v79; // [esp+64h] [ebp-284h]
  void *Srca[4]; // [esp+68h] [ebp-280h] BYREF
  size_t Size; // [esp+78h] [ebp-270h]
  unsigned int v82; // [esp+7Ch] [ebp-26Ch]
  char v83[4]; // [esp+80h] [ebp-268h] BYREF
  char *v84; // [esp+84h] [ebp-264h] BYREF
  __int64 v85; // [esp+88h] [ebp-260h] BYREF
  char *v86; // [esp+90h] [ebp-258h]
  char v87; // [esp+94h] [ebp-254h] BYREF
  char v88; // [esp+95h] [ebp-253h] BYREF
  char v89; // [esp+96h] [ebp-252h] BYREF
  char v90; // [esp+97h] [ebp-251h] BYREF
  char String2[256]; // [esp+98h] [ebp-250h] BYREF
  char String1[256]; // [esp+198h] [ebp-150h] BYREF
  char v93[64]; // [esp+298h] [ebp-50h] BYREF
  int v94; // [esp+2E4h] [ebp-4h]

  memset(v93, 0, sizeof(v93));
  memset(String1, 0, 0xFEu);
  memset(String2, 0, 0xFEu);
  IsiGetServerDomainIPv4In(v93);
  WebPortIn = (PVOID)IsiGetWebPortIn();
  Context = (PVOID)IsiGetWebPortEx();
  Db_l = IsiReadDb_l(&unk_10085F55, "ServerPortIn");
  v71 = IsiReadDb_l(&unk_10085F55, "ServerPortEx");
  IsiReadDb_s(&unk_10085F55, "WebProtocolIn", String1, 254);
  IsiReadDb_s(&unk_10085F55, "WebProtocolEx", String2, 254);
  Size = 0;
  v82 = 15;
  LOBYTE(Srca[0]) = 0;
  v94 = 1;
  v78 = 0;
  v79 = 15;
  LOBYTE(v77[0]) = 0;
  Block[1] = nullptr;
  Block[0] = (void *)sub_10068A50();
  LOBYTE(v94) = 3;
  sub_100042F0(Src);
  v68 = 0;
  v69 = 0;
  v70 = 0;
  v85 = 0;
  v86 = nullptr;
  LOBYTE(v94) = 4;
  v2 = sub_10068B20(v67);
  sub_10068BB0(v83, v3, v2 + 16, v2);
  sub_10066C80(v67);
  sub_10006670(&v85);
  v85 = 0;
  v86 = nullptr;
  v4 = (int *)(Src + 24);
  LOBYTE(v94) = 5;
  v75 = Src + 24;
  sub_100042F0(Src + 24);
  v68 = 0;
  v69 = 0;
  v70 = 0;
  v85 = 0;
  v86 = nullptr;
  LOBYTE(v94) = 6;
  v5 = sub_10068B20(v67);
  sub_10068BB0(v83, v6, v5 + 16, v5);
  sub_10066C80(v67);
  LOBYTE(v94) = 2;
  sub_10006670(&v85);
  if ( (unsigned __int8)sub_1000EB00() )
  {
    sub_1000EF60(&v84, Src);
    if ( v84 != Block[0] )
    {
      v7 = *((void ***)v84 + 10);
      if ( v7 != *((void ***)v84 + 11) )
      {
        if ( Srca != v7 )
        {
          v8 = (size_t)v7[4];
          if ( (unsigned int)v7[5] >= 0x10 )
            v7 = (void **)*v7;
          sub_10004720(Srca, v7, v8);
        }
        LOBYTE(v9) = (_BYTE)Src;
        if ( *((_DWORD *)Src + 5) >= 0x10u )
          v9 = *(char **)Src;
        sub_1006A300(2, "ZtpSPAFunc.cpp", (int)"TestServerLinkable", 35, aTestserverlink_5, (char)v9);
        LOBYTE(v10) = (_BYTE)Src;
        if ( *((_DWORD *)Src + 5) >= 0x10u )
          v10 = *(_DWORD *)Src;
        sub_1006A8D0(2, (int)"ZtpSPAFunc.cpp", (int)"TestServerLinkable", 35, aTestserverlink_5, v10);
      }
    }
    sub_1000EF60(&v84, Src + 24);
    if ( v84 != Block[0] )
    {
      v11 = *((void ***)v84 + 10);
      if ( v11 != *((void ***)v84 + 11) )
      {
        if ( v77 != v11 )
        {
          v12 = (size_t)v11[4];
          if ( (unsigned int)v11[5] >= 0x10 )
            v11 = (void **)*v11;
          sub_10004720(v77, v11, v12);
        }
        LOBYTE(v13) = (_BYTE)Src + 24;
        if ( *((_DWORD *)Src + 11) >= 0x10u )
          v13 = *v4;
        sub_1006A300(2, "ZtpSPAFunc.cpp", (int)"TestServerLinkable", 42, aTestserverlink_6, v13);
        LOBYTE(v14) = (_BYTE)Src + 24;
        if ( *((_DWORD *)Src + 11) >= 0x10u )
          v14 = *v4;
        sub_1006A8D0(2, (int)"ZtpSPAFunc.cpp", (int)"TestServerLinkable", 42, aTestserverlink_6, v14);
      }
    }
  }
  sub_1006A300(
    2,
    "ZtpSPAFunc.cpp",
    (int)"TestServerLinkable",
    46,
    "TestServerLinkable-Start-NeedTestWeb:%d, NeedTestServer:%d, ServerIPIn:%s[%s], ServerIPEx:%s[%s], ServerDomainIPv4In:%s",
    1);
  sub_1006A8D0(
    2,
    (int)"ZtpSPAFunc.cpp",
    (int)"TestServerLinkable",
    46,
    "TestServerLinkable-Start-NeedTestWeb:%d, NeedTestServer:%d, ServerIPIn:%s[%s], ServerIPEx:%s[%s], ServerDomainIPv4In:%s",
    1);
  v15 = v75;
  if ( &v93[strlen(v93) + 1] != &v93[1] )
  {
    if ( *((_DWORD *)Src + 5) >= 0x10u )
      Src = *(char **)Src;
    if ( !sub_1006B4D0(Src) )
    {
      v16 = v82;
      v17 = (char)Srca[0];
      if ( !(unsigned __int8)sub_1000F680(v93, strlen(v93)) )
      {
        v18 = Srca;
        if ( v16 >= 0x10 )
          LOBYTE(v18) = v17;
        sub_1006A300(2, "ZtpSPAFunc.cpp", (int)"TestServerLinkable", 54, (char *)&byte_1008E5A8, (char)v18);
        v19 = Srca;
        if ( v82 >= 0x10 )
          LOBYTE(v19) = Srca[0];
        sub_1006A8D0(2, (int)"ZtpSPAFunc.cpp", (int)"TestServerLinkable", 54, (char *)&byte_1008E5A8, (char)v19);
        Size = 0;
        v20 = Srca;
        if ( v82 >= 0x10 )
          v20 = (void **)Srca[0];
        *(_BYTE *)v20 = 0;
      }
    }
    if ( v15[5] >= 0x10u )
      v15 = (_DWORD *)*v15;
    if ( !sub_1006B4D0(v15) )
    {
      v21 = v79;
      v22 = (char)v77[0];
      if ( (unsigned __int8)sub_1000F680(v93, strlen(v93)) )
      {
        v23 = v77;
        if ( v21 >= 0x10 )
          LOBYTE(v23) = v22;
        sub_1006A300(2, "ZtpSPAFunc.cpp", (int)"TestServerLinkable", 61, (char *)&byte_1008E610, (char)v23);
        v24 = v77;
        if ( v79 >= 0x10 )
          LOBYTE(v24) = v77[0];
        sub_1006A8D0(2, (int)"ZtpSPAFunc.cpp", (int)"TestServerLinkable", 61, (char *)&byte_1008E610, (char)v24);
        v78 = 0;
        v25 = v77;
        if ( v79 >= 0x10 )
          v25 = (void **)v77[0];
        *(_BYTE *)v25 = 0;
      }
    }
  }
  v26 = nullptr;
  v75 = nullptr;
  v27 = nullptr;
  v85 = 0;
  v86 = nullptr;
  LOBYTE(v94) = 7;
  ThreadLocalStoragePointer = NtCurrentTeb()->ThreadLocalStoragePointer;
  v89 = 0;
  v87 = 0;
  v90 = 0;
  v29 = ThreadLocalStoragePointer[TlsIndex];
  v88 = 0;
  if ( dword_100AB8FC > *(_DWORD *)(v29 + 4) )
  {
    _Init_thread_header(&dword_100AB8FC);
    if ( dword_100AB8FC == -1 )
    {
      byte_100AB900 = 0;
      _Init_thread_footer(&dword_100AB8FC);
    }
  }
  v30 = v77;
  if ( v79 >= 0x10 )
    v30 = (void **)v77[0];
  v31 = Size;
  if ( (unsigned __int8)sub_1000F680(v30, v78) )
  {
    if ( WebPortIn == Context )
    {
      v32 = stricmp(String1, String2);
      v31 = Size;
      if ( !v32 )
      {
        if ( !Size )
          goto LABEL_79;
        v33 = operator new(0x48u);
        v34 = (HANDLE *)sub_10066C00(v33);
        *v34 = CreateEventA(nullptr, 1, 0, nullptr);
        v34[1] = nullptr;
        sub_10004720(v34 + 2, String1, strlen(String1));
        sub_10004210(v34 + 8, Srca);
        v34[14] = WebPortIn;
        v84 = &v89;
        sub_10068890(&v84);
        v84 = &v87;
        sub_10068890(&v84);
        sub_1000F0A0(0, v34);
        QueueUserWorkItem(sub_10066BF0, v34, 0);
        v27 = (char *)HIDWORD(v85);
        v26 = (HANDLE *)v85;
        v75 = (char *)v85;
        goto LABEL_78;
      }
    }
  }
  if ( v31 )
  {
    v35 = operator new(0x48u);
    v36 = (HANDLE *)sub_10066C00(v35);
    *v36 = CreateEventA(nullptr, 1, 0, nullptr);
    v36[1] = nullptr;
    sub_10004720(v36 + 2, String1, strlen(String1));
    v37 = Srca;
    if ( v36 + 8 != Srca )
    {
      if ( v82 >= 0x10 )
        v37 = (void **)Srca[0];
      sub_10004720(v36 + 8, v37, Size);
    }
    v36[14] = WebPortIn;
    v84 = &v89;
    v38 = v36[16];
    if ( v36[17] == v38 )
    {
      sub_1000F0A0(v38, &v84);
    }
    else
    {
      *v38 = &v89;
      v36[16] = (char *)v36[16] + 4;
    }
    sub_1000F0A0(0, v36);
    QueueUserWorkItem(sub_10066BF0, v36, 0);
    v26 = (HANDLE *)v85;
    v31 = Size;
    v27 = (char *)HIDWORD(v85);
    v75 = (char *)v85;
  }
  if ( v78 )
  {
    v39 = operator new(0x48u);
    v40 = (HANDLE *)sub_10066C00(v39);
    *v40 = CreateEventA(nullptr, 1, 0, nullptr);
    v40[1] = nullptr;
    sub_10004720(v40 + 2, String2, strlen(String2));
    v41 = v77;
    if ( v40 + 8 != v77 )
    {
      if ( v79 >= 0x10 )
        v41 = (void **)v77[0];
      sub_10004720(v40 + 8, v41, v78);
    }
    v40[14] = Context;
    v84 = &v87;
    v42 = v40[16];
    if ( v40[17] == v42 )
    {
      sub_1000F0A0(v42, &v84);
    }
    else
    {
      *v42 = &v87;
      v40[16] = (char *)v40[16] + 4;
    }
    if ( v86 == v27 )
    {
      sub_1000F0A0(v27, v40);
      v27 = (char *)HIDWORD(v85);
      v26 = (HANDLE *)v85;
      v75 = (char *)v85;
    }
    else
    {
      *(_DWORD *)v27 = *v40;
      v27 += 4;
      HIDWORD(v85) = v27;
    }
    QueueUserWorkItem(sub_10066BF0, v40, 0);
LABEL_78:
    v31 = Size;
  }
LABEL_79:
  v43 = v77;
  if ( v79 >= 0x10 )
    v43 = (void **)v77[0];
  if ( (unsigned __int8)sub_1000F680(v43, v78) && Db_l == v71 )
  {
    if ( !v31 )
      goto LABEL_113;
    v44 = operator new(0x48u);
    v45 = (HANDLE *)sub_10066C00(v44);
    Context = v45;
    *v45 = CreateEventA(nullptr, 1, 0, nullptr);
    v46 = Srca;
    v45[1] = HANDLE_FLAG_INHERIT;
    if ( v45 + 8 != Srca )
    {
      if ( v82 >= 0x10 )
        v46 = (void **)Srca[0];
      sub_10004720(v45 + 8, v46, Size);
    }
    v45[14] = (HANDLE)Db_l;
    v84 = &v90;
    sub_10068890(&v84);
    v84 = &v88;
    sub_10068890(&v84);
    v47 = Context;
    goto LABEL_109;
  }
  if ( v31 )
  {
    v48 = operator new(0x48u);
    v49 = (HANDLE *)sub_10066C00(v48);
    *v49 = CreateEventA(nullptr, 1, 0, nullptr);
    v50 = Srca;
    v49[1] = HANDLE_FLAG_INHERIT;
    if ( v49 + 8 != Srca )
    {
      if ( v82 >= 0x10 )
        v50 = (void **)Srca[0];
      sub_10004720(v49 + 8, v50, Size);
    }
    v49[14] = (HANDLE)Db_l;
    v84 = &v90;
    v51 = v49[16];
    if ( v49[17] == v51 )
    {
      sub_1000F0A0(v51, &v84);
    }
    else
    {
      *v51 = &v90;
      v49[16] = (char *)v49[16] + 4;
    }
    if ( v86 == v27 )
    {
      sub_1000F0A0(v27, v49);
      v27 = (char *)HIDWORD(v85);
      v26 = (HANDLE *)v85;
      v75 = (char *)v85;
    }
    else
    {
      *(_DWORD *)v27 = *v49;
      v27 += 4;
      HIDWORD(v85) = v27;
    }
    QueueUserWorkItem(sub_10066BF0, v49, 0);
  }
  if ( v78 )
  {
    v52 = operator new(0x48u);
    v47 = (_DWORD *)sub_10066C00(v52);
    *v47 = CreateEventA(nullptr, 1, 0, nullptr);
    v53 = v77;
    v47[1] = 1;
    if ( v47 + 8 != v77 )
    {
      if ( v79 >= 0x10 )
        v53 = (void **)v77[0];
      sub_10004720(v47 + 8, v53, v78);
    }
    v47[14] = v71;
    v84 = &v88;
    v54 = (_DWORD *)v47[16];
    if ( (_DWORD *)v47[17] == v54 )
    {
      sub_1000F0A0(v54, &v84);
    }
    else
    {
      *v54 = &v88;
      v47[16] += 4;
    }
LABEL_109:
    if ( v86 == v27 )
    {
      sub_1000F0A0(v27, v47);
      v27 = (char *)HIDWORD(v85);
      v26 = (HANDLE *)v85;
      v75 = (char *)v85;
    }
    else
    {
      *(_DWORD *)v27 = *v47;
      v27 += 4;
    }
    QueueUserWorkItem(sub_10066BF0, v47, 0);
  }
LABEL_113:
  v84 = (char *)(v27 - (char *)v26);
  if ( WaitForMultipleObjects((v27 - (char *)v26) >> 2, v26, 1, 0xFFFFFFFF) == -1 )
  {
    LastError = GetLastError();
    sub_1006A300(1, "ZtpSPAFunc.cpp", (int)"TestServerLinkable", 227, (char *)&byte_10087154, LastError);
    v56 = GetLastError();
    sub_1006A8D0(1, (int)"ZtpSPAFunc.cpp", (int)"TestServerLinkable", 227, (char *)&byte_10087154, v56);
  }
  v57 = 0;
  v58 = (unsigned int)(v84 + 3) >> 2;
  v59 = v26 <= (HANDLE *)v27;
  v60 = v26;
  if ( !v59 )
    v58 = 0;
  v84 = (char *)v58;
  if ( v58 )
  {
    v61 = v58;
    do
    {
      CloseHandle(*v60);
      ++v57;
      ++v60;
    }
    while ( v57 != v61 );
    v26 = (HANDLE *)v75;
  }
  sub_1006A300(
    2,
    "ZtpSPAFunc.cpp",
    (int)"TestServerLinkable",
    235,
    "TestServerLinkable-Finish-bWebInConn:%d, bServInConn:%d, bWebExConn:%d, bServExConn:%d",
    v89);
  sub_1006A8D0(
    2,
    (int)"ZtpSPAFunc.cpp",
    (int)"TestServerLinkable",
    235,
    "TestServerLinkable-Finish-bWebInConn:%d, bServInConn:%d, bWebExConn:%d, bServExConn:%d",
    v89);
  v62 = 0;
  if ( v90 )
    v62 = v89 != 0;
  if ( v88 && v87 )
    v62 |= 2u;
  if ( v26 )
  {
    v63 = v26;
    if ( ((v86 - (char *)v26) & 0xFFFFFFFC) >= 0x1000 )
    {
      v26 = (HANDLE *)*(v26 - 1);
      if ( (unsigned int)((char *)v63 - (char *)v26 - 4) > 0x1F )
        invalid_parameter_noinfo_noreturn();
    }
    sub_100692F6(v26);
  }
  sub_100688C0(&v84, *(_DWORD *)Block[0], Block[0]);
  sub_100692F6(Block[0]);
  if ( v79 >= 0x10 )
  {
    v64 = v77[0];
    if ( v79 + 1 >= 0x1000 )
    {
      v64 = *((void **)v77[0] - 1);
      if ( (unsigned int)((char *)v77[0] - (char *)v64 - 4) > 0x1F )
        invalid_parameter_noinfo_noreturn();
    }
    sub_100692F6(v64);
  }
  v78 = 0;
  v79 = 15;
  LOBYTE(v77[0]) = 0;
  if ( v82 >= 0x10 )
  {
    v65 = Srca[0];
    if ( v82 + 1 >= 0x1000 )
    {
      v65 = *((void **)Srca[0] - 1);
      if ( (unsigned int)((char *)Srca[0] - (char *)v65 - 4) > 0x1F )
        invalid_parameter_noinfo_noreturn();
    }
    sub_100692F6(v65);
  }
  return v62;
}


==============================================================================
// GetAdaptersAddr  0x1005fe00  (log function name)
// range 0x1005fe00 - 0x100601b4  size=948
char __thiscall sub_1005FE00(void *this)
{
  IP_ADAPTER_ADDRESSES_LH *v1; // ebx
  ULONG AdaptersAddresses; // eax
  char v3; // si
  IP_ADAPTER_ADDRESSES_LH *v5; // esi
  IFTYPE IfType; // eax
  PIP_ADAPTER_UNICAST_ADDRESS_LH FirstUnicastAddress; // ebx
  char *v8; // edx
  unsigned int v9; // esi
  int v10; // ecx
  void **v11; // eax
  char *v12; // edi
  void **v13; // esi
  _BYTE *v14; // esi
  PWCHAR Description; // edx
  void **v16; // eax
  void **v17; // eax
  void *v18; // eax
  int v19; // ecx
  _BYTE *v20; // ecx
  void *v21; // ecx
  void *v22; // ecx
  int v23; // [esp+10h] [ebp-94h] BYREF
  IF_INDEX IfIndex; // [esp+18h] [ebp-8Ch] BYREF
  void *Block; // [esp+1Ch] [ebp-88h]
  unsigned int v26; // [esp+30h] [ebp-74h]
  WCHAR WideCharStr[8]; // [esp+34h] [ebp-70h] BYREF
  int v28; // [esp+44h] [ebp-60h]
  int v29; // [esp+48h] [ebp-5Ch]
  IP_ADAPTER_ADDRESSES_LH *v30; // [esp+4Ch] [ebp-58h]
  void *v31; // [esp+50h] [ebp-54h]
  int v32; // [esp+54h] [ebp-50h]
  int v33; // [esp+58h] [ebp-4Ch]
  IP_ADAPTER_ADDRESSES_LH *v34; // [esp+5Ch] [ebp-48h]
  ULONG SizePointer; // [esp+60h] [ebp-44h] BYREF
  void *v36[5]; // [esp+64h] [ebp-40h] BYREF
  unsigned int v37; // [esp+78h] [ebp-2Ch]
  void *Src[4]; // [esp+7Ch] [ebp-28h] BYREF
  int v39; // [esp+8Ch] [ebp-18h]
  unsigned int v40; // [esp+90h] [ebp-14h]
  int v41; // [esp+A0h] [ebp-4h]

  v31 = this;
  SizePointer = 0;
  GetAdaptersAddresses(2u, 6u, nullptr, nullptr, &SizePointer);
  v1 = (IP_ADAPTER_ADDRESSES_LH *)malloc(SizePointer);
  v30 = v1;
  AdaptersAddresses = GetAdaptersAddresses(2u, 6u, nullptr, v1, &SizePointer);
  v3 = AdaptersAddresses;
  if ( AdaptersAddresses )
  {
    sub_1006A300(1, "dllmain.cpp", (int)"GetAdaptersAddr", 305, aNotifyadapterc_23, AdaptersAddresses);
    sub_1006A8D0(1, (int)"dllmain.cpp", (int)"GetAdaptersAddr", 305, aNotifyadapterc_23, v3);
    return 0;
  }
  else
  {
    v34 = v1;
    v5 = v1;
    if ( v1 )
    {
      do
      {
        IfType = v5->IfType;
        if ( IfType == 6 || IfType == 71 )
        {
          v39 = 0;
          v40 = 15;
          LOBYTE(Src[0]) = 0;
          v41 = 0;
          FirstUnicastAddress = v5->FirstUnicastAddress;
          if ( FirstUnicastAddress )
          {
            do
            {
              v8 = inet_ntoa(*(struct in_addr *)&FirstUnicastAddress->Address.lpSockaddr->sa_data[2]);
              v9 = strlen(v8);
              v10 = v39;
              if ( v9 > v40 - v39 )
              {
                LOBYTE(v33) = 0;
                sub_10004EA0(Src, v9, v33, (int)v8, v9);
              }
              else
              {
                v39 += v9;
                v11 = Src;
                if ( v40 >= 0x10 )
                  v11 = (void **)Src[0];
                v12 = (char *)v11 + v10;
                memmove((char *)v11 + v10, v8, v9);
                v12[v9] = 0;
              }
              if ( v40 == v39 )
              {
                LOBYTE(v32) = 0;
                sub_10004EA0(Src, 1, v32, (int)"|", 1u);
              }
              else
              {
                v13 = Src;
                if ( v40 >= 0x10 )
                  v13 = (void **)Src[0];
                v14 = (char *)v13 + v39++;
                memmove(v14, "|", 1u);
                v14[1] = 0;
              }
              FirstUnicastAddress = FirstUnicastAddress->Next;
            }
            while ( FirstUnicastAddress );
            v5 = v34;
          }
          Description = v5->Description;
          v28 = 0;
          v29 = 7;
          WideCharStr[0] = 0;
          sub_1005EB20(WideCharStr, Description, wcslen(Description));
          LOBYTE(v41) = 1;
          sub_10061EC0(v36, WideCharStr);
          LOBYTE(v41) = 3;
          sub_1000D450(WideCharStr);
          v16 = v36;
          if ( v37 >= 0x10 )
            LOBYTE(v16) = v36[0];
          sub_1006A300(2, "dllmain.cpp", (int)"GetAdaptersAddr", 325, aNotifyadapterc_24, (char)v16);
          v17 = v36;
          if ( v37 >= 0x10 )
            LOBYTE(v17) = v36[0];
          sub_1006A8D0(2, (int)"dllmain.cpp", (int)"GetAdaptersAddr", 325, aNotifyadapterc_24, (char)v17);
          IfIndex = v5->IfIndex;
          sub_100042F0(Src);
          LOBYTE(v41) = 4;
          v18 = (void *)sub_10061A10(&IfIndex);
          sub_10061A60((int)&v23, v19, (int)v18 + 16, v18);
          LOBYTE(v41) = 3;
          if ( v26 >= 0x10 )
          {
            v20 = Block;
            if ( v26 + 1 >= 0x1000 )
            {
              v20 = *((_BYTE **)Block - 1);
              if ( (unsigned int)((_BYTE *)Block - v20 - 4) > 0x1F )
LABEL_38:
                invalid_parameter_noinfo_noreturn();
            }
            sub_100692F6(v20);
          }
          LOBYTE(v41) = 0;
          if ( v37 >= 0x10 )
          {
            v21 = v36[0];
            if ( v37 + 1 >= 0x1000 )
            {
              v21 = *((void **)v36[0] - 1);
              if ( (unsigned int)((char *)v36[0] - (char *)v21 - 4) > 0x1F )
                goto LABEL_38;
            }
            sub_100692F6(v21);
          }
          v41 = -1;
          v36[4] = nullptr;
          v37 = 15;
          LOBYTE(v36[0]) = 0;
          if ( v40 >= 0x10 )
          {
            v22 = Src[0];
            if ( v40 + 1 >= 0x1000 )
            {
              v22 = *((void **)Src[0] - 1);
              if ( (unsigned int)((char *)Src[0] - (char *)v22 - 4) > 0x1F )
                goto LABEL_38;
            }
            sub_100692F6(v22);
          }
        }
        v5 = v5->Next;
        v34 = v5;
      }
      while ( v5 );
      v1 = v30;
    }
    free(v1);
    return 1;
  }
}


==============================================================================
// DealAdapterAddrChangeEvent  0x10060210  (log function name)
// range 0x10060210 - 0x10060ba6  size=2454
void __noreturn sub_10060210()
{
  DWORD v0; // ecx
  unsigned int v1; // ebx
  DWORD v2; // esi
  unsigned int v3; // eax
  unsigned int v4; // ebx
  DWORD TickCount; // ebx
  int i; // edi
  IPAddr v7; // eax
  void *v8; // ecx
  _DWORD *v9; // edx
  _DWORD *v10; // ecx
  HANDLE v11; // esi
  int *v12; // eax
  void **v13; // ecx
  size_t v14; // eax
  HANDLE v15; // edi
  int *v16; // eax
  _DWORD *v17; // ecx
  _DWORD *v18; // ecx
  size_t v19; // eax
  bool v20; // cl
  bool v21; // al
  char v22; // bl
  char v23; // si
  _DWORD *v24; // eax
  void **v25; // eax
  void **v26; // ecx
  void *v27; // ecx
  char v28; // si
  char v29; // [esp-14h] [ebp-42Ch]
  char v30; // [esp-14h] [ebp-42Ch]
  char v31; // [esp-14h] [ebp-42Ch]
  char v32; // [esp-14h] [ebp-42Ch]
  char v33; // [esp-14h] [ebp-42Ch]
  char v34; // [esp-14h] [ebp-42Ch]
  int v35; // [esp+0h] [ebp-418h]
  int v36; // [esp+0h] [ebp-418h]
  int v37; // [esp+0h] [ebp-418h]
  int v38; // [esp+4h] [ebp-414h]
  char v39[4]; // [esp+10h] [ebp-408h] BYREF
  char v40[4]; // [esp+14h] [ebp-404h]
  unsigned int v41; // [esp+18h] [ebp-400h]
  int v42; // [esp+1Ch] [ebp-3FCh]
  char ArgList[4]; // [esp+20h] [ebp-3F8h]
  HANDLE hObject; // [esp+24h] [ebp-3F4h] BYREF
  struct _MIB_IFROW pIfRow; // [esp+28h] [ebp-3F0h] BYREF
  __int64 v46; // [esp+384h] [ebp-94h] BYREF
  int v47; // [esp+38Ch] [ebp-8Ch]
  _DWORD v48[4]; // [esp+390h] [ebp-88h] BYREF
  int v49; // [esp+3A0h] [ebp-78h]
  unsigned int v50; // [esp+3A4h] [ebp-74h]
  void *v51[2]; // [esp+3A8h] [ebp-70h] BYREF
  void *Block[4]; // [esp+3B0h] [ebp-68h] BYREF
  size_t Size; // [esp+3C0h] [ebp-58h]
  unsigned int v54; // [esp+3C4h] [ebp-54h]
  char cp[64]; // [esp+3C8h] [ebp-50h] BYREF
  int v56; // [esp+414h] [ebp-4h]

  v49 = 0;
  v50 = 15;
  LOBYTE(v48[0]) = 0;
  v56 = 0;
  v0 = 60000;
  *(_DWORD *)ArgList = -1;
  v42 = 60000;
  v1 = 0;
  while ( 1 )
  {
    v2 = WaitForSingleObject(hEvent, v0);
    if ( v2 )
    {
      v3 = v1;
      v4 = v1 + 1;
      v41 = v4;
      if ( v3 >= 5 )
      {
        sub_1006A300(2, "dllmain.cpp", (int)"DealAdapterAddrChangeEvent", 370, aNotifyadapterc_28, v2);
        sub_1006A8D0(2, (int)"dllmain.cpp", (int)"DealAdapterAddrChangeEvent", 370, aNotifyadapterc_28, v2);
        v42 = 60000;
      }
      else
      {
        sub_1006A300(2, "dllmain.cpp", (int)"DealAdapterAddrChangeEvent", 366, aNotifyadapterc_27, v4);
        sub_1006A8D0(2, (int)"dllmain.cpp", (int)"DealAdapterAddrChangeEvent", 366, aNotifyadapterc_27, v4);
      }
    }
    else
    {
      sub_1006A300(2, "dllmain.cpp", (int)"DealAdapterAddrChangeEvent", 348, aNotifyadapterc_25, v35);
      sub_1006A8D0(2, (int)"dllmain.cpp", (int)"DealAdapterAddrChangeEvent", 348, aNotifyadapterc_25, v29);
      v41 = 0;
      v42 = 5000;
      v46 = 0;
      v47 = 0;
      LOBYTE(v56) = 1;
      sub_100557C0(v36, v38);
      if ( (_DWORD)v46 == HIDWORD(v46) )
      {
        sub_1006A300(2, "dllmain.cpp", (int)"DealAdapterAddrChangeEvent", 357, aNotifyadapterc_26, v35);
        sub_1006A8D0(2, (int)"dllmain.cpp", (int)"DealAdapterAddrChangeEvent", 357, aNotifyadapterc_26, v30);
        hObject = nullptr;
        if ( sub_1006DA70("isaproxy.exe", "-restapi http://127.0.0.1:36666 -reset", 0, &hObject) && hObject )
        {
          sub_1006A300(
            2,
            "CZtpVPNHelper.cpp",
            (int)"CZtpVPNHelper::InvokeIsaProxy",
            551,
            (char *)&byte_1008BCB8,
            (char)"isaproxy.exe");
          sub_1006A8D0(
            2,
            (int)"CZtpVPNHelper.cpp",
            (int)"CZtpVPNHelper::InvokeIsaProxy",
            551,
            (char *)&byte_1008BCB8,
            (char)"isaproxy.exe");
          CloseHandle(hObject);
        }
        else
        {
          GetLastError();
          sub_1006A300(
            1,
            "CZtpVPNHelper.cpp",
            (int)"CZtpVPNHelper::InvokeIsaProxy",
            546,
            (char *)&byte_1008BC70,
            (char)"isaproxy.exe");
          GetLastError();
          sub_1006A8D0(
            1,
            (int)"CZtpVPNHelper.cpp",
            (int)"CZtpVPNHelper::InvokeIsaProxy",
            546,
            (char *)&byte_1008BC70,
            (char)"isaproxy.exe");
        }
        Sleep(0xC8u);
      }
      ResetEvent(hEvent);
      LOBYTE(v56) = 0;
      sub_1005CDD0(&v46);
    }
    TickCount = GetTickCount();
    *(_DWORD *)v40 = TickCount;
    sub_1006A300(2, "dllmain.cpp", (int)"DealAdapterAddrChangeEvent", 375, aNotifyadapterc_29, TickCount);
    sub_1006A8D0(2, (int)"dllmain.cpp", (int)"DealAdapterAddrChangeEvent", 375, aNotifyadapterc_29, TickCount);
    v51[0] = nullptr;
    v51[1] = nullptr;
    v51[0] = (void *)sub_10061750();
    LOBYTE(v56) = 2;
    sub_1005FE00(v51);
    for ( i = 0; ; ++i )
    {
      hObject = nullptr;
      Size = 0;
      v54 = 15;
      LOBYTE(Block[0]) = 0;
      LOBYTE(v56) = 3;
      memset(cp, 0, sizeof(cp));
      IsiGetServerIP(cp);
      v7 = inet_addr(cp);
      if ( !GetBestInterface(v7, (PDWORD)&hObject) )
        break;
      if ( !(i % 10) )
      {
        sub_1006A300(2, "dllmain.cpp", (int)"DealAdapterAddrChangeEvent", 398, aNotifyadapterc_30, (char)cp);
        sub_1006A8D0(2, (int)"dllmain.cpp", (int)"DealAdapterAddrChangeEvent", 398, aNotifyadapterc_30, (char)cp);
      }
      LOBYTE(v56) = 2;
      if ( v54 >= 0x10 )
      {
        v8 = Block[0];
        if ( v54 + 1 >= 0x1000 )
        {
          v8 = *((void **)Block[0] - 1);
          if ( (unsigned int)((char *)Block[0] - (char *)v8 - 4) > 0x1F )
            goto LABEL_81;
        }
        sub_100692F6(v8);
      }
      Sleep(0xBB8u);
    }
    v9 = v51[0];
    v10 = v51[0];
    v11 = hObject;
    v12 = *((int **)v51[0] + 1);
    if ( *((_BYTE *)v12 + 13) )
      goto LABEL_29;
    do
    {
      if ( v12[4] >= (int)hObject )
      {
        v10 = v12;
        v12 = (int *)*v12;
      }
      else
      {
        v12 = (int *)v12[2];
      }
    }
    while ( !*((_BYTE *)v12 + 13) );
    if ( v10 == v51[0] || (int)hObject < v10[4] )
LABEL_29:
      v10 = v51[0];
    if ( v10 != v51[0] )
    {
      v13 = (void **)(v10 + 5);
      if ( Block != v13 )
      {
        v14 = (size_t)v13[4];
        if ( (unsigned int)v13[5] >= 0x10 )
          v13 = (void **)*v13;
        sub_10004720(Block, v13, v14);
        v9 = v51[0];
        v11 = hObject;
      }
    }
    v15 = *(HANDLE *)ArgList;
    if ( *(_DWORD *)ArgList == -1 )
    {
      v16 = (int *)v9[1];
      v15 = v11;
      *(_DWORD *)ArgList = v11;
      v17 = v9;
      if ( *((_BYTE *)v16 + 13) )
        goto LABEL_43;
      do
      {
        if ( v16[4] >= (int)v11 )
        {
          v17 = v16;
          v16 = (int *)*v16;
        }
        else
        {
          v16 = (int *)v16[2];
        }
      }
      while ( !*((_BYTE *)v16 + 13) );
      if ( v17 == v9 || (int)v11 < v17[4] )
LABEL_43:
        v17 = v9;
      if ( v17 != v9 )
      {
        v18 = v17 + 5;
        if ( v48 != v18 )
        {
          v19 = v18[4];
          if ( v18[5] >= 0x10u )
            v18 = (_DWORD *)*v18;
          sub_10004720(v48, v18, v19);
        }
      }
      sub_1006A300(2, "dllmain.cpp", (int)"DealAdapterAddrChangeEvent", 419, aNotifyadapterc_31, (char)v11);
      sub_1006A8D0(2, (int)"dllmain.cpp", (int)"DealAdapterAddrChangeEvent", 419, aNotifyadapterc_31, (char)v11);
      v11 = hObject;
    }
    memset(&pIfRow, 0, sizeof(pIfRow));
    pIfRow.dwIndex = (IF_INDEX)v11;
    GetIfEntry(&pIfRow);
    sub_1006A300(2, "dllmain.cpp", (int)"DealAdapterAddrChangeEvent", 426, aNotifyadapterc_32, (char)cp);
    sub_1006A8D0(2, (int)"dllmain.cpp", (int)"DealAdapterAddrChangeEvent", 426, aNotifyadapterc_32, (char)cp);
    v20 = pIfRow.dwType == 6 || pIfRow.dwType == 71;
    v21 = pIfRow.dwOperStatus == IF_OPER_STATUS_CONNECTED || pIfRow.dwOperStatus == IF_OPER_STATUS_OPERATIONAL;
    v22 = 1;
    if ( v20 )
    {
      if ( v21 )
      {
        v23 = (char)hObject;
        if ( v15 == hObject )
        {
          v24 = v48;
          if ( v50 >= 0x10 )
            v24 = (_DWORD *)v48[0];
          if ( (unsigned __int8)sub_1000F680(v24, v49) )
          {
            sub_1006A300(2, "dllmain.cpp", (int)"DealAdapterAddrChangeEvent", 449, aNotifyadapterc_35, v35);
            sub_1006A8D0(2, (int)"dllmain.cpp", (int)"DealAdapterAddrChangeEvent", 449, aNotifyadapterc_35, v33);
            goto LABEL_76;
          }
        }
        LOBYTE(v15) = ArgList[0];
        sub_1006A300(2, "dllmain.cpp", (int)"DealAdapterAddrChangeEvent", 445, aNotifyadapterc_36, v23);
        sub_1006A8D0(2, (int)"dllmain.cpp", (int)"DealAdapterAddrChangeEvent", 445, aNotifyadapterc_36, (char)hObject);
      }
      else
      {
        sub_1006A300(2, "dllmain.cpp", (int)"DealAdapterAddrChangeEvent", 440, aNotifyadapterc_34, v35);
        sub_1006A8D0(2, (int)"dllmain.cpp", (int)"DealAdapterAddrChangeEvent", 440, aNotifyadapterc_34, v32);
      }
    }
    else
    {
      sub_1006A300(2, "dllmain.cpp", (int)"DealAdapterAddrChangeEvent", 435, aNotifyadapterc_33, v35);
      sub_1006A8D0(2, (int)"dllmain.cpp", (int)"DealAdapterAddrChangeEvent", 435, aNotifyadapterc_33, v31);
      v22 = 0;
    }
    sub_1006A300(2, "dllmain.cpp", (int)"DealAdapterAddrChangeEvent", 453, aNotifyadapterc_37, (char)v15);
    sub_1006A8D0(2, (int)"dllmain.cpp", (int)"DealAdapterAddrChangeEvent", 453, aNotifyadapterc_37, (char)v15);
    *(_DWORD *)ArgList = hObject;
    v25 = Block;
    if ( v54 >= 0x10 )
      v25 = (void **)Block[0];
    sub_10004720(v48, v25, Size);
    if ( dword_100AB76C && v22 )
    {
      sub_1006A300(2, "dllmain.cpp", (int)"DealAdapterAddrChangeEvent", 461, aNotifyadapterc_38, v35);
      sub_1006A8D0(2, (int)"dllmain.cpp", (int)"DealAdapterAddrChangeEvent", 461, aNotifyadapterc_38, v34);
      sub_10053EA0(v37, v38);
    }
    v26 = Block;
    if ( v54 >= 0x10 )
      v26 = (void **)Block[0];
    sub_1005F0D0(v26, v35, v38);
LABEL_76:
    LOBYTE(v56) = 2;
    if ( v54 >= 0x10 )
    {
      v27 = Block[0];
      if ( v54 + 1 >= 0x1000 )
      {
        v27 = *((void **)Block[0] - 1);
        if ( (unsigned int)((char *)Block[0] - (char *)v27 - 4) > 0x1F )
LABEL_81:
          invalid_parameter_noinfo_noreturn();
      }
      sub_100692F6(v27);
    }
    v28 = v40[0];
    sub_1006A300(2, "dllmain.cpp", (int)"DealAdapterAddrChangeEvent", 477, aNotifyadapterc_39, v40[0]);
    sub_1006A8D0(2, (int)"dllmain.cpp", (int)"DealAdapterAddrChangeEvent", 477, aNotifyadapterc_39, v28);
    LOBYTE(v56) = 0;
    sub_100615D0(v39, *(_DWORD *)v51[0], v51[0]);
    sub_100692F6(v51[0]);
    v1 = v41;
    v0 = v42;
  }
}


==============================================================================
// CZtpPolicyHelper::PolicyDealingThread  0x10050b80  (log function name)
// range 0x10050b80 - 0x10051264  size=1764
HANDLE *__cdecl sub_10050B80(HANDLE *Parameter)
{
  HANDLE *v1; // ebx
  DWORD v2; // esi
  DWORD v3; // eax
  DWORD v4; // edi
  HANDLE *v5; // edi
  void **v6; // esi
  _DWORD *v7; // eax
  _DWORD *v8; // eax
  _DWORD *v9; // esi
  _DWORD *v10; // ebx
  _DWORD *v11; // esi
  int v12; // eax
  void *v13; // eax
  int v14; // ecx
  LPCVOID v15; // esi
  HANDLE v16; // eax
  char v18; // [esp+0h] [ebp-18Ch]
  char v19; // [esp+0h] [ebp-18Ch]
  char v20; // [esp+0h] [ebp-18Ch]
  char v21; // [esp+0h] [ebp-18Ch]
  char v22; // [esp+0h] [ebp-18Ch]
  char v23; // [esp+0h] [ebp-18Ch]
  char v24; // [esp+0h] [ebp-18Ch]
  char v25; // [esp+0h] [ebp-18Ch]
  char v26; // [esp+0h] [ebp-18Ch]
  char v27; // [esp+0h] [ebp-18Ch]
  char v28; // [esp+0h] [ebp-18Ch]
  int v29; // [esp+10h] [ebp-17Ch] BYREF
  _DWORD v30[29]; // [esp+14h] [ebp-178h] BYREF
  int v31; // [esp+88h] [ebp-104h] BYREF
  _DWORD v32[2]; // [esp+90h] [ebp-FCh] BYREF
  int v33; // [esp+98h] [ebp-F4h] BYREF
  _DWORD *v34; // [esp+9Ch] [ebp-F0h]
  HANDLE *v35; // [esp+A4h] [ebp-E8h]
  int v36; // [esp+A8h] [ebp-E4h]
  LPCVOID lpMem; // [esp+ACh] [ebp-E0h] BYREF
  char v38; // [esp+B3h] [ebp-D9h]
  int v39; // [esp+B4h] [ebp-D8h] BYREF
  _BYTE v40[20]; // [esp+B8h] [ebp-D4h] BYREF
  int v41; // [esp+CCh] [ebp-C0h]
  int v42; // [esp+D0h] [ebp-BCh]
  char v43; // [esp+D4h] [ebp-B8h]
  int v44; // [esp+E4h] [ebp-A8h]
  int v45; // [esp+E8h] [ebp-A4h]
  char v46; // [esp+ECh] [ebp-A0h]
  int v47; // [esp+FCh] [ebp-90h]
  int v48; // [esp+100h] [ebp-8Ch]
  int v49; // [esp+104h] [ebp-88h]
  int v50; // [esp+108h] [ebp-84h]
  int v51; // [esp+10Ch] [ebp-80h]
  _BYTE v52[20]; // [esp+110h] [ebp-7Ch] BYREF
  int v53; // [esp+124h] [ebp-68h]
  int v54; // [esp+128h] [ebp-64h]
  char v55; // [esp+12Ch] [ebp-60h]
  int v56; // [esp+13Ch] [ebp-50h]
  int v57; // [esp+140h] [ebp-4Ch]
  char v58; // [esp+144h] [ebp-48h]
  int v59; // [esp+154h] [ebp-38h]
  int v60; // [esp+158h] [ebp-34h]
  _DWORD *v61; // [esp+15Ch] [ebp-30h]
  _DWORD *v62; // [esp+160h] [ebp-2Ch]
  int v63; // [esp+164h] [ebp-28h]
  int v64; // [esp+16Ch] [ebp-20h] BYREF
  HANDLE Handles[2]; // [esp+170h] [ebp-1Ch] BYREF
  int v66; // [esp+188h] [ebp-4h]

  v1 = Parameter;
  v35 = Parameter;
  v36 = 0;
  if ( !CreateTimerQueueTimer(Parameter + 6, nullptr, sub_10050500, Parameter, 0, 0x2BF20u, 0) )
  {
    sub_1006A300(
      1,
      "CZtpPolicyHelper.cpp",
      (int)"CZtpPolicyHelper::PolicyDealingThread",
      735,
      (char *)&byte_1008B330,
      v18);
    sub_1006A8D0(
      1,
      (int)"CZtpPolicyHelper.cpp",
      (int)"CZtpPolicyHelper::PolicyDealingThread",
      735,
      (char *)&byte_1008B330,
      v19);
  }
  v33 = 1;
  v34 = nullptr;
  sub_100517A0(&v33);
  v2 = 300000;
  Handles[0] = Parameter[1];
  Handles[1] = Parameter[2];
  while ( 1 )
  {
    v38 = 0;
    v3 = WaitForMultipleObjects(2u, Handles, 0, v2);
    v4 = v3;
    if ( !v3 )
    {
      sub_1006A300(
        2,
        "CZtpPolicyHelper.cpp",
        (int)"CZtpPolicyHelper::PolicyDealingThread",
        752,
        (char *)&byte_1008B370,
        v18);
      sub_1006A8D0(
        2,
        (int)"CZtpPolicyHelper.cpp",
        (int)"CZtpPolicyHelper::PolicyDealingThread",
        752,
        (char *)&byte_1008B370,
        v20);
      v38 = 1;
      ResetEvent(Handles[0]);
      goto LABEL_9;
    }
    if ( v3 == 1 )
      break;
    if ( v3 == 258 )
    {
      sub_1006A300(
        2,
        "CZtpPolicyHelper.cpp",
        (int)"CZtpPolicyHelper::PolicyDealingThread",
        768,
        (char *)&byte_1008B3A0,
        v18);
      sub_1006A8D0(
        2,
        (int)"CZtpPolicyHelper.cpp",
        (int)"CZtpPolicyHelper::PolicyDealingThread",
        768,
        (char *)&byte_1008B3A0,
        v22);
LABEL_9:
      sub_1006A300(
        2,
        "CZtpPolicyHelper.cpp",
        (int)"CZtpPolicyHelper::PolicyDealingThread",
        782,
        (char *)&byte_1008B3F0,
        v21);
      sub_1006A8D0(
        2,
        (int)"CZtpPolicyHelper.cpp",
        (int)"CZtpPolicyHelper::PolicyDealingThread",
        782,
        (char *)&byte_1008B3F0,
        v23);
      v39 = 0;
      v64 = 0;
      IsiGetMultiPolicy("SPolicy_ZtpSafeCheck", &v39, &v64);
      if ( v39 && v64 > 0 )
      {
        v41 = 0;
        v42 = 15;
        v40[4] = 0;
        v44 = 0;
        v45 = 15;
        v43 = 0;
        v47 = 0;
        v48 = 15;
        v46 = 0;
        v49 = 0;
        v50 = 0;
        v51 = 0;
        v66 = 0;
        sub_1004DAF0(v39, v64, v40);
        v53 = 0;
        v54 = 15;
        v52[4] = 0;
        v56 = 0;
        v57 = 15;
        v55 = 0;
        v59 = 0;
        v60 = 15;
        v58 = 0;
        v61 = nullptr;
        v62 = nullptr;
        v63 = 0;
        LOBYTE(v66) = 1;
        sub_1004E290(v1, v40, v52);
        if ( (unsigned __int8)sub_10050390(v52) )
        {
          sub_1006A300(
            2,
            "CZtpPolicyHelper.cpp",
            (int)"CZtpPolicyHelper::PolicyDealingThread",
            819,
            (char *)&byte_1008B45C,
            v18);
          sub_1006A8D0(
            2,
            (int)"CZtpPolicyHelper.cpp",
            (int)"CZtpPolicyHelper::PolicyDealingThread",
            819,
            (char *)&byte_1008B45C,
            v25);
          if ( !v38 )
            goto LABEL_18;
        }
        else
        {
          sub_1006A300(
            2,
            "CZtpPolicyHelper.cpp",
            (int)"CZtpPolicyHelper::PolicyDealingThread",
            807,
            (char *)&byte_1008B438,
            v18);
          sub_1006A8D0(
            2,
            (int)"CZtpPolicyHelper.cpp",
            (int)"CZtpPolicyHelper::PolicyDealingThread",
            807,
            (char *)&byte_1008B438,
            v24);
          v5 = v1 + 9;
          LOBYTE(v66) = 2;
          v6 = (void **)v1[9];
          sub_100515F0(v6[1]);
          *((_DWORD *)*v5 + 1) = v6;
          *(_DWORD *)*v5 = v6;
          v7 = v1[9];
          LOBYTE(v66) = 1;
          v7[2] = v6;
          v8 = v62;
          v9 = v61;
          v1[10] = nullptr;
          lpMem = v8;
          if ( v9 != v8 )
          {
            v10 = lpMem;
            v34 = v30;
            v11 = v9 + 14;
            do
            {
              v29 = *(v11 - 14);
              v30[0] = v29;
              sub_100042F0(v11 - 13);
              v30[7] = *(v11 - 7);
              LOBYTE(v66) = 3;
              sub_100042F0(v11 - 6);
              v30[14] = *v11;
              LOBYTE(v66) = 4;
              sub_100042F0(v11 + 1);
              v30[21] = v11[7];
              LOBYTE(v66) = 5;
              sub_100042F0(v11 + 8);
              v12 = v11[14];
              v36 |= 1u;
              v30[28] = v12;
              LOBYTE(v66) = 6;
              v13 = (void *)sub_10052C80(&v29);
              sub_10052CB0((int)&v31, v14, (int)v13 + 16, v13);
              LOBYTE(v66) = 1;
              sub_1004FC90(v30);
              v11 += 29;
            }
            while ( v11 - 14 != v10 );
            v1 = v35;
          }
        }
        sub_1006A300(
          2,
          "CZtpPolicyHelper.cpp",
          (int)"CZtpPolicyHelper::PolicyDealingThread",
          824,
          (char *)&byte_1008B480,
          v18);
        sub_1006A8D0(
          2,
          (int)"CZtpPolicyHelper.cpp",
          (int)"CZtpPolicyHelper::PolicyDealingThread",
          824,
          (char *)&byte_1008B480,
          v26);
        lpMem = nullptr;
        sub_1004FE20(v52, &lpMem);
        v15 = lpMem;
        IsiSend("ReportPolicyResult", lpMem, 0, 1);
        sub_1006C720(v15);
LABEL_18:
        IsiFreeMemoryMultiPolicy(&v39, v64);
        v2 = 300000;
        sub_100513C0(v52);
        v66 = -1;
        sub_10051270(v40);
      }
      else
      {
        v2 = 2000;
        if ( v4 == 258 )
          v2 = 300000;
        sub_1006A300(
          2,
          "CZtpPolicyHelper.cpp",
          (int)"CZtpPolicyHelper::PolicyDealingThread",
          791,
          (char *)&byte_1008B404,
          (char)"SPolicy_ZtpSafeCheck");
        sub_1006A8D0(
          2,
          (int)"CZtpPolicyHelper.cpp",
          (int)"CZtpPolicyHelper::PolicyDealingThread",
          791,
          (char *)&byte_1008B404,
          (char)"SPolicy_ZtpSafeCheck");
      }
    }
    else if ( *((_BYTE *)v1 + 22) )
    {
      sub_1006A300(
        2,
        "CZtpPolicyHelper.cpp",
        (int)"CZtpPolicyHelper::PolicyDealingThread",
        777,
        (char *)&byte_1008B3E0,
        v3);
      sub_1006A8D0(
        2,
        (int)"CZtpPolicyHelper.cpp",
        (int)"CZtpPolicyHelper::PolicyDealingThread",
        777,
        (char *)&byte_1008B3E0,
        v4);
      v32[0] = 30;
      v32[1] = 0;
      sub_100517A0(v32);
    }
    else
    {
      sub_1006A300(
        2,
        "CZtpPolicyHelper.cpp",
        (int)"CZtpPolicyHelper::PolicyDealingThread",
        772,
        (char *)&byte_1008B3C8,
        v18);
      sub_1006A8D0(
        2,
        (int)"CZtpPolicyHelper.cpp",
        (int)"CZtpPolicyHelper::PolicyDealingThread",
        772,
        (char *)&byte_1008B3C8,
        v27);
    }
  }
  sub_1006A300(
    2,
    "CZtpPolicyHelper.cpp",
    (int)"CZtpPolicyHelper::PolicyDealingThread",
    758,
    (char *)&byte_1008B38C,
    v18);
  sub_1006A8D0(
    2,
    (int)"CZtpPolicyHelper.cpp",
    (int)"CZtpPolicyHelper::PolicyDealingThread",
    758,
    (char *)&byte_1008B38C,
    v28);
  v16 = v1[6];
  if ( v16 != (HANDLE)-1 && DeleteTimerQueueTimer(nullptr, v16, nullptr) )
    v1[6] = (HANDLE)-1;
  *((_BYTE *)v1 + 20) = 0;
  return v1 + 5;
}


```

## IsaSvcProtectServer.exe

```c
=== IsaSvcProtectServer.exe : 2 targets ===

==============================================================================
// IsAssignServiceInstalled  0x402290  (log function name)
// range 0x402290 - 0x4024f0  size=608
unsigned __int8 __thiscall sub_402290(const CHAR *this)
{
  SC_HANDLE v1; // ebx
  SC_HANDLE v3; // eax
  DWORD v4; // eax
  DWORD v5; // eax
  SC_HANDLE v6; // eax
  int v7; // edi
  BOOL v8; // eax
  const char *v9; // edi
  int v10; // esi
  DWORD v12; // [esp-4h] [ebp-64h]
  DWORD v13; // [esp-4h] [ebp-64h]
  DWORD LastError; // [esp-4h] [ebp-64h]
  DWORD pcbBytesNeeded; // [esp+Ch] [ebp-54h] BYREF
  SC_HANDLE hSCObject; // [esp+10h] [ebp-50h]
  int v17; // [esp+14h] [ebp-4Ch]
  unsigned __int8 v18; // [esp+1Bh] [ebp-45h]
  BYTE Buffer[28]; // [esp+1Ch] [ebp-44h] BYREF
  DWORD dwProcessId; // [esp+38h] [ebp-28h]
  struct _SERVICE_STATUS ServiceStatus; // [esp+40h] [ebp-20h] BYREF

  v1 = nullptr;
  v17 = (int)this;
  v18 = 0;
  memset(&ServiceStatus, 0, sizeof(ServiceStatus));
  v3 = OpenSCManagerA(nullptr, nullptr, 0xF003Fu);
  hSCObject = v3;
  if ( v3 )
  {
    v6 = OpenServiceA(v3, this, 0xF003Fu);
    v1 = v6;
    if ( v6 )
    {
      if ( StartServiceA(v6, 0, nullptr) )
      {
        v7 = 30;
        while ( 1 )
        {
          v8 = QueryServiceStatus(v1, &ServiceStatus);
          if ( !v8 || ServiceStatus.dwCurrentState == 4 )
            break;
          Sleep(0x3E8u);
          if ( --v7 < 0 )
            goto LABEL_14;
        }
        if ( !v8 )
        {
LABEL_14:
          GetLastError();
          sub_405D30(
            1,
            "IsaSvcProtectServer.cpp",
            (int)"StartAssignService",
            510,
            (int)"------nCount:[%d] QueryServiceStatus error:[%d]------",
            v7);
          LastError = GetLastError();
          sub_406300(
            1,
            "IsaSvcProtectServer.cpp",
            "StartAssignService",
            510,
            "------nCount:[%d] QueryServiceStatus error:[%d]------",
            v7,
            LastError);
          goto LABEL_15;
        }
        v18 = 1;
      }
      else
      {
        if ( QueryServiceStatusEx(v1, SC_STATUS_PROCESS_INFO, Buffer, 0x24u, &pcbBytesNeeded) && dwProcessId )
          sub_403D40(dwProcessId);
        GetLastError();
        sub_405D30(
          1,
          "IsaSvcProtectServer.cpp",
          (int)"StartAssignService",
          491,
          (int)"------StartService:[%s] failed, error:[%d]------",
          (int)this);
        v13 = GetLastError();
        sub_406300(
          1,
          "IsaSvcProtectServer.cpp",
          "StartAssignService",
          491,
          "------StartService:[%s] failed, error:[%d]------",
          this,
          v13);
      }
    }
    else
    {
      GetLastError();
      sub_405D30(
        1,
        "IsaSvcProtectServer.cpp",
        (int)"StartAssignService",
        475,
        (int)"------OpenService:[%s] failed, error:[%d]------",
        (int)this);
      v12 = GetLastError();
      sub_406300(
        1,
        "IsaSvcProtectServer.cpp",
        "StartAssignService",
        475,
        "------OpenService:[%s] failed, error:[%d]------",
        this,
        v12);
    }
  }
  else
  {
    v4 = GetLastError();
    sub_405D30(
      1,
      "IsaSvcProtectServer.cpp",
      (int)"StartAssignService",
      468,
      (int)"------OpenSCManager failed, error:[%d]------",
      v4);
    v5 = GetLastError();
    sub_406300(
      1,
      "IsaSvcProtectServer.cpp",
      "StartAssignService",
      468,
      "------OpenSCManager failed, error:[%d]------",
      v5);
  }
LABEL_15:
  v9 = "------StartService:[%s] failed------";
  if ( v18 )
    v9 = "------StartService:[%s] success------";
  v10 = 2 * (v18 ^ 1) + 515;
  sub_405D30(3, "IsaSvcProtectServer.cpp", (int)"StartAssignService", v10, (int)v9, v17);
  sub_406300(3, "IsaSvcProtectServer.cpp", "StartAssignService", v10, v9, v17);
  if ( v1 )
    CloseServiceHandle(v1);
  if ( hSCObject )
    CloseServiceHandle(hSCObject);
  return v18;
}


==============================================================================
// ProtectWorkThread  0x401ef0  (log function name)
// range 0x401ef0 - 0x40228c  size=924
int sub_401EF0()
{
  DWORD LastError; // eax
  DWORD v1; // eax
  DWORD v2; // eax
  DWORD v3; // eax
  DWORD v4; // eax
  int v5; // ecx
  int v7; // [esp+0h] [ebp-21Ch]
  int v8; // [esp+0h] [ebp-21Ch]
  BYTE Data[260]; // [esp+10h] [ebp-20Ch] BYREF
  char String1[260]; // [esp+114h] [ebp-108h] BYREF

  sub_405D30(
    3,
    "IsaSvcProtectServer.cpp",
    (int)"ProtectWorkThread",
    372,
    (int)"------IsaSvcProtectServer ProtectWorkThread Enter------",
    v7);
  sub_406300(
    3,
    "IsaSvcProtectServer.cpp",
    "ProtectWorkThread",
    372,
    "------IsaSvcProtectServer ProtectWorkThread Enter------");
  do
  {
    sub_4024F0((int)"IsaSvc_Exe");
    Sleep(0xEA60u);
    if ( OpenEventA(0x100000u, 0, "Global\\IsaHelpRemove") )
      continue;
    memset(Data, 0, sizeof(Data));
    sub_404000(HKEY_LOCAL_MACHINE, "SOFTWARE\\ISA", (LPCSTR)&stru_42A458, Data, 260);
    if ( !Data[0] )
    {
      LastError = GetLastError();
      sub_405D30(
        1,
        "IsaSvcProtectServer.cpp",
        (int)"IsIsaSvrServiceInstalled",
        633,
        (int)"------cutil_reg_ReadValueString IsaSvc name failed, error:[%d]------",
        LastError);
      v1 = GetLastError();
      sub_406300(
        1,
        "IsaSvcProtectServer.cpp",
        "IsIsaSvrServiceInstalled",
        633,
        "------cutil_reg_ReadValueString IsaSvc name failed, error:[%d]------",
        v1);
LABEL_6:
      sub_405D30(
        1,
        "IsaSvcProtectServer.cpp",
        (int)"ProtectWorkThread",
        401,
        (int)"------IsaSvc not installed------",
        v8);
      sub_406300(1, "IsaSvcProtectServer.cpp", "ProtectWorkThread", 401, "------IsaSvc not installed------");
      if ( !(unsigned __int8)sub_4027A0() )
        continue;
      goto LABEL_7;
    }
    if ( !(unsigned __int8)sub_4024F0((int)Data) )
      goto LABEL_6;
LABEL_7:
    memset(String1, 0, sizeof(String1));
    sub_404000(HKEY_LOCAL_MACHINE, "SOFTWARE\\ISA", (LPCSTR)&stru_42A458, (LPBYTE)String1, 260);
    if ( String1[0] )
    {
      if ( (unsigned __int8)sub_402600((int)String1) )
      {
        v5 = dword_437284++;
        if ( v5 == 10 )
        {
          dword_437284 = 0;
          sub_405D30(
            1,
            "IsaSvcProtectServer.cpp",
            (int)"ProtectWorkThread",
            432,
            (int)"------QueryAssignServiceStatus:[%s] ServiceStatus:[%d]------",
            (int)String1);
          sub_406300(
            1,
            "IsaSvcProtectServer.cpp",
            "ProtectWorkThread",
            432,
            "------QueryAssignServiceStatus:[%s] ServiceStatus:[%d]------",
            String1,
            1);
        }
        sub_405D30(
          3,
          "IsaSvcProtectServer.cpp",
          (int)"ProtectWorkThread",
          437,
          (int)"------Repair and Start AsmServiceName:[%s] Enter------",
          (int)String1);
        sub_406300(
          3,
          "IsaSvcProtectServer.cpp",
          "ProtectWorkThread",
          437,
          "------Repair and Start AsmServiceName:[%s] Enter------",
          String1);
        if ( !_stricmp(String1, "IsaSvc_Exe") )
          sub_401C30((char)String1);
        else
          sub_402BE0(String1);
        sub_402290(String1);
      }
      else
      {
        GetLastError();
        sub_405D30(
          1,
          "IsaSvcProtectServer.cpp",
          (int)"ProtectWorkThread",
          425,
          (int)"------QueryAssignServiceStatus:[%s] failed, error:[%d]------",
          (int)String1);
        v4 = GetLastError();
        sub_406300(
          1,
          "IsaSvcProtectServer.cpp",
          "ProtectWorkThread",
          425,
          "------QueryAssignServiceStatus:[%s] failed, error:[%d]------",
          String1,
          v4);
      }
    }
    else
    {
      v2 = GetLastError();
      sub_405D30(
        1,
        "IsaSvcProtectServer.cpp",
        (int)"ProtectWorkThread",
        418,
        (int)"------cutil_reg_ReadValueString IsaSvc name failed, error:[%d]------",
        v2);
      v3 = GetLastError();
      sub_406300(
        1,
        "IsaSvcProtectServer.cpp",
        "ProtectWorkThread",
        418,
        "------cutil_reg_ReadValueString IsaSvc name failed, error:[%d]------",
        v3);
    }
  }
  while ( dword_437260 );
  sub_405D30(
    3,
    "IsaSvcProtectServer.cpp",
    (int)"ProtectWorkThread",
    452,
    (int)"------IsaSvcProtectServer ProtectWorkThread Leave------",
    v8);
  return sub_406300(
           3,
           "IsaSvcProtectServer.cpp",
           "ProtectWorkThread",
           452,
           "------IsaSvcProtectServer ProtectWorkThread Leave------");
}


```
