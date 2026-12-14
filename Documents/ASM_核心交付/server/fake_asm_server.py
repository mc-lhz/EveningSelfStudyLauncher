#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
fake_asm_server.py — 盈高 ASM 准入服务端模拟器（用于协议还原 / 客户端联调）

设计原则：
  1) 不猜格式 —— 每个请求原样落盘（requests.jsonl），以实际收到为准
  2) 未知接口返回空成功，保证客户端流程不被卡死
  3) 已知接口的结构全部来自真实日志（IsaAgent.bin / Session.bin）

用法：
  python fake_asm_server.py                       # 监听 0.0.0.0:80
  python fake_asm_server.py --port 8080
  python fake_asm_server.py --host 10.110.125.20  # 需要先给回环加别名 IP

响应格式（实证）：
  {"errcode":"0","errmsg":"ok","data":{...},"encode":"UTF-8"}
  —— errcode 是字符串，不是数字
"""

import argparse
import base64
import hashlib
import json
import os
import sys
import time
import threading
import struct

from flask import Flask, request, Response, jsonify, send_file

app = Flask(__name__)

REQ_LOG = os.path.join(os.path.dirname(os.path.abspath(__file__)), "requests.jsonl")
AGENT_DIR = r"C:\Windows\SysWOW64\iSagent"   # /download/* 优先回本地已装文件
UPDATE_DIR = r"D:\desktop\update"            # 312 文件安装源
_MANIFEST_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                              "download_manifest.json")
try:
    with open(_MANIFEST_PATH, encoding="utf-8") as _fh:
        _MANIFEST = json.load(_fh)
except Exception:
    _MANIFEST = {}
_log_lock = threading.Lock()
_recent = []          # 内存里保留最近 200 条，便于 /__log 直接看
_recent_lock = threading.Lock()


# ---------------------------------------------------------------- helpers
def jresp(data=None, errcode="0", errmsg="ok", status=200):
    """统一响应体。errcode 必须是字符串。"""
    body = json.dumps(
        {
            "errcode": errcode,
            "errmsg": errmsg,
            "data": data if data is not None else {},
            "encode": "UTF-8",
        },
        ensure_ascii=True,
    ).encode("utf-8")
    return Response(body, status=status, mimetype="application/json")


def _record(entry):
    with _log_lock:
        try:
            with open(REQ_LOG, "a", encoding="utf-8") as f:
                f.write(json.dumps(entry, ensure_ascii=True) + "\n")
        except Exception as e:                    # 落盘失败不影响主流程
            app.logger.warning("log write failed: %s", e)
    with _recent_lock:
        _recent.append(entry)
        del _recent[:-200]


# ---------------------------------------------------------------- 抓包
@app.before_request
def _spy():
    raw = request.get_data(cache=True, as_text=True, parse_form_data=False) or ""
    _record(
        {
            "ts": time.strftime("%F %T"),
            "method": request.method,
            "path": request.path,
            "query": request.query_string.decode("utf-8", "replace"),
            "headers": {k: v for k, v in request.headers.items()},
            "body_len": len(raw),
            "body": raw,
        }
    )


@app.after_request
def _no_cache(resp):
    resp.headers["Cache-Control"] = "no-store"
    return resp


# ---- CLIENTCHECK（注册表单字段由它决定）----
_CC_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "clientcheck.json")
def _load_clientcheck():
    try:
        with open(_CC_PATH, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}

# ---- 认证/入网状态（服务端自己维护，让流程闭环）----
_AUTH_STATE = {"authed": False}

# ---------------------------------------------------------------- 已知接口
# 结构全部来自真实日志，字段名大小写敏感
ROUTES = {
    # 场景：决定客户端走哪套策略
    "scene/getDeviceScene": {
        "SceneID": 39, "SceneName": "来宾接入场景", "Priority": 101,
        "IsAccess": 1, "IsRegistered": 0, "IsAudit": 1, "PolicyID": 7,
        "IsInstallClient": 0, "IsSafeCheck": 0,
        "checkPolicyConfigId": 299, "agentInstallConfigId": 2,
        "IsAuth": 0, "DeviceID": 490496,
    },
    "device/envStatus":     {"IsInternal": 1},
    # ★ netRet 依赖 deviceStatus（1=已入网，0=未入网），缺了会卡在"检测中"
    "device/netStatus": {
        "Result": 0,
        "deviceStatus": 1,
        "lastAuthType": "WebAuth",
        "userName": "",
        "roleCode": "",
        "roleID": "",
        "IsOpenSDCLinkage": "0",
        "DeviceID": "490496",
    },
    "device/reginfo":       {"Result": 0},
    # ★ 完整复刻真实 device/info 响应（字段取自 IsaAgent.bin 的 curl response）
    "device/info": {
        "length": 54,
        "DeviceID": "490496",
        "ZtpDevice": "2",
        "RegistIsInternal": "0",
        "UserName": "",
        "IP": "192.168.142.1",
        "Mac": "10:6F:D9:3D:4E:39",
        "DepartID": "22",
        "RoleID": "",
        "Tel": "",
        "EMail": "",
        "Type": "101",
        "DevName": "DESKTOP-N05OE7F",
        "ComputerName": "WORKGROUP\\DESKTOP-N05OE7F",
        "LocationID": "",
        "AscID": "11:11:11:11:11:11",
        "Registered": 1,
        "RoamFlag": "0",
        "ReRegReason": "",
        "OSName": "Microsoft Windows 10 Pro for Workstations 64-bit",
        "Hard": "SMBIOS:423046H32340340188",
        "GateIP": "10.110.125.20",
        "CutOffStopTime": "1970-01-01 00:00:00",
        "AuditStopTime": "9999-12-31 00:00:00",
        "ForbidGuest": "0",
        "IsAudit": "1",
        "IsAccess": "1",
        "Result": 0,
    },
    "server/lang":          {"Global_lang": "zh", "PCLang": "auto", "MobileLang": "auto"},
    # ★ 认证方式下拉的数据源：前端读 computeServeEntiretyConfig.AUTHPARAM.AllowAuthType
    "server/parameter": {
        "CLIENTCHECK": _load_clientcheck(),
        "AUTHPARAM": {
            "AllowAuthType": ["User", "Guest"],
            "AuthPriority": "0",
            "DefaultAuthType": "User",
            "UserBindDev": "0",
            "IsTrustUser": "0",
            "verifyCode": "0",
            "verifyCodeType": "1",
        },
        "User": {"AuthServer": "Other", "FirstAuthServer": "Other"},
        "ClientAuth": {"IsClientAuth": "1"},
        "ChangePassword": {"IsChangePassword": "0"},
    },
    "server/info": {"AUTHPARAM": {"AllowAuthType": ["User","Guest"], "DefaultAuthType": "User", "AuthPriority": "0", "verifyCode": "0", "verifyCodeType": "1"}, "ServerVersion": "6039.3746"},
    "server/authorization": {"Result": 0},
    "register/submit":      {"Result": 0, "DeviceID": 490496},
    "depart/default":       {"Result": 0},
    "auth/config": {"AUTHPARAM": {"AllowAuthType": ["User","Guest"], "DefaultAuthType": "User", "AuthPriority": "0", "verifyCode": "0", "verifyCodeType": "1"}, "Result": 0},
    "auth/sceneinfo":       {"Result": 0},
    "ztpResource/ztpUserExceed": {"Result": 0},
}


def _auth_response():
    """完整复刻真实 AuthResponse（字段取自 ASS.zip 的注册表 AuthResponse）"""
    return {
        "ID": "45031",
        "UserID": "45031",
        "DeviceID": "490496",
        "UserName": "13606006285",
        "RoleID": "28",
        "Token": "%032x" % (int(time.time() * 1e6) % (16 ** 32)),
        "Tel": "",
        "User": {"MFAServer": "Close"},
        "EMail": "",
        "AuthType": "WebAuth",
        "ZtpUser": "0",
        "DepartID": "22",
        "DepartName": "福建省厦门第一中学",
        "AuthTime": time.strftime("%F %T"),
        "FactorAuth": False,
        "BindAuth": 0,
        "BeforeAuthType": "WebAuth",
        "AuthInterval": "43200",
        "IsAgainReg": "0",
        "LastAuthID": "4801962",
        "SubmitKey": "17847859780503490496",
        "Registered": 1,
        "ReRegReason": "",
        "webKeepalive": "0",
        "code": 200,
        "ztpUserExceed": "",
        "CiscoAccess": False,
        "IsOpenSDCLinkage": "0",
        "passwordMd5": "0167eda7fb4ce0b927f510c881b458f5",
    }

@app.route("/access/<ver>/windows/json/<path:sub>", methods=["GET", "POST", "PUT"])
def api(sub, ver="1.0"):
    for key, data in ROUTES.items():
        if sub.endswith(key) or key in sub:
            return jresp(data)
    if "auth/index" in sub:
        # ★ 真实应答是裸 JSON，没有 errcode/data 包装
        # ★ errcode 用数字 0（前端可能严格比较 '0' !== 0）
        _AUTH_STATE["authed"] = True
        payload = {"errcode": 0, "errmsg": "ok",
                   "data": _auth_response(), "encode": "UTF-8"}
        return Response(json.dumps(payload, ensure_ascii=True).encode("utf-8"),
                        status=200, mimetype="application/json")
    if "accessToken" in sub:
        # 真实应答：errcode 是数字 0，errmsg 是 GBK 的“查询成功”
        did = request.args.get("deviceid", "490496")
        payload = {"errcode": 0, "errmsg": "查询成功",
                   "data": {"AuthTime": str(int(time.time())),
                            "DeviceID": did,
                            "Ttl": "718h51m54s",
                            "UserName": "13859903791",
                            "Uuid": "48201"},
                   "encode": "UTF-8"}
        return Response(json.dumps(payload, ensure_ascii=False).encode("gbk"),
                        status=200, mimetype="application/json")
    if "ztpUser/userinfo" in sub:
        return jresp({"ZtpUser": 0})
    if "check/success" in sub:
        return jresp({"Result": 0})
    return jresp({})          # 兜底：空成功，别把客户端流程卡住


@app.route("/update/upload_file.php", methods=["POST", "GET"])
def upload_file():
    """客户端把日志/资产打包上传到这里。收下但不落盘。"""
    return jresp({"Result": 0})


@app.route("/a/ajax.php", methods=["GET", "POST"])
def ajax():
    """老接口。tradecode=get_server_time 的响应是 **纯文本时间**，不是 JSON。"""
    td = request.args.get("tradecode", "") or ""
    if td == "get_server_time":
        # 真实响应是 __res = "YYYY-MM-DD HH:MM:SS"（带前缀和引号）
        body = '__res = "%s"' % time.strftime("%Y-%m-%d %H:%M:%S")
        return Response(body.encode(), mimetype="text/plain")
    if td == "getdeviceinfoprocess":
        return jresp({"Result": 0})
    return jresp({})


# 1x1 透明 GIF，供 OEM logo 占位（避免前端 img 加载失败触发 writelog 上报）
GIF_1PX = (b"GIF89a\x01\x00\x01\x00\x80\x00\x00\x00\x00\x00\xff\xff\xff!"
           b"\xf9\x04\x01\x00\x00\x00\x00,\x00\x00\x00\x00\x01\x00\x01\x00"
           b"\x00\x02\x02D\x01\x00;")


@app.route("/oem/logo/<path:_p>", methods=["GET"])
def oem_logo(_p):
    """前端会拉 /oem/logo/top.gif 之类，给张占位图。"""
    return Response(GIF_1PX, mimetype="image/gif")


@app.route("/download/<path:p>", methods=["GET", "POST"])
def download(p):
    """更新/资源下载通道：manifest(312) → 本地已装 → 更新源目录 → 占位。"""
    low = p.lower()

    # getip.php：客户端用来自查出口 IP
    if "getip.php" in low:
        ip = request.remote_addr or "127.0.0.1"
        return Response(ip.encode(), mimetype="text/plain")

    # ★ 策略文件：直接回 VM 专用版本（AgentID=490496）
    if low.endswith("securitycheckpolicy.xml") or "securitycheckpolicy" in low:
        vm_pol = r"C:\Users\admin\Documents\ASS_x\vm\SPolicy_VM.xml"
        if os.path.isfile(vm_pol):
            with open(vm_pol, "rb") as fh:
                data = fh.read()
            r = Response(data, mimetype="text/xml")
            r.headers["Content-MD5"] = base64.b64encode(
                hashlib.md5(data).digest()).decode()
            return r

    # 1) manifest 命中：按真实 MD5/字节数返回，并带 Content-MD5
    ent = _MANIFEST.get(p) or _MANIFEST.get(low)
    if ent:
        src = os.path.join(UPDATE_DIR, ent["file"])
        if not os.path.isfile(src):
            src = os.path.join(r"D:\desktop", ent["file"])
        if os.path.isfile(src):
            try:
                with open(src, "rb") as fh:
                    data = fh.read()
                md5 = hashlib.md5(data).hexdigest()
                if ent.get("md5") and md5 != ent["md5"]:
                    app.logger.warning("manifest md5 mismatch %s: %s != %s",
                                       p, md5, ent["md5"])
                r = Response(data, mimetype="application/octet-stream")
                r.headers["Content-MD5"] = base64.b64encode(
                    hashlib.md5(data).digest()).decode()
                r.headers["Content-Length"] = str(len(data))
                return r
            except Exception:
                pass

    # 2) 别名命中（<ip>_<port>_<proto>_<file>.xml 之类）
    base = low.split("_")[-1]
    if base != low:
        ent = _MANIFEST.get(base)
        if ent and os.path.isfile(os.path.join(UPDATE_DIR, ent["file"])):
            try:
                with open(os.path.join(UPDATE_DIR, ent["file"]), "rb") as fh:
                    data = fh.read()
                r = Response(data, mimetype="application/octet-stream")
                r.headers["Content-MD5"] = base64.b64encode(
                    hashlib.md5(data).digest()).decode()
                return r
            except Exception:
                pass

    # 3) 本地 iSagent 里有没有这个文件，有就直接给
    local = os.path.join(AGENT_DIR, p.replace("/", os.sep))
    if os.path.isfile(local):
        try:
            return send_file(local, as_attachment=False)
        except Exception:
            pass

    if low.endswith(".xml"):
        # 未知 .xml 直接 404：返回 51 字节空 MSAC 会让客户端报“配置文件太长”
        return Response(b"", status=404, mimetype="text/plain")
    if low.endswith(".zip"):
        # 最小合法空 zip（EOCD only, 22 字节）—— 让客户端"更新成功"停止重试
        empty_zip = bytes.fromhex(
            "504b0506000000000000000000000000000000000000")
        return Response(empty_zip, mimetype="application/zip")
    if low.endswith((".gif", ".png", ".ico", ".jpg", ".bmp")):
        return Response(GIF_1PX, mimetype="image/gif")
    if low.endswith((".php", ".txt")):
        return Response(b"", mimetype="text/plain")
    return Response(b"", status=404)


@app.route("/access/1.0/windows/json/server/writelog", methods=["POST", "GET"])
def writelog():
    """客户端把前端 JS 错误/日志上报到这里。body 形如 content=<base64>。"""
    return jresp({"Result": 0})


@app.route("/tp/<path:_p>", methods=["GET", "POST"])
def tp(_p):
    return jresp({})


# ---------------------------------------------------------------- 自助查看
@app.route("/__log", methods=["GET"])
def view_log():
    with _recent_lock:
        return jsonify({"count": len(_recent), "recent": _recent[-50:]})


@app.route("/__check", methods=["GET"])
def check():
    return jresp({"alive": 1, "time": time.strftime("%F %T"), "log": REQ_LOG})


# ---------------------------------------------------------------- 兜底
@app.route("/", defaults={"p": ""}, methods=["GET", "POST", "PUT", "HEAD"])
@app.route("/<path:p>", methods=["GET", "POST", "PUT", "HEAD"])
def fallback(p):
    return jresp({})


@app.errorhandler(Exception)
def _err(e):
    app.logger.exception("unhandled: %s", e)
    return jresp({}, errcode="500", errmsg=str(e), status=200)
    # 注意：故意用 200 返回，避免客户端把 5xx 当成"服务器不可达"进入重试风暴


# ---------------------------------------------------------------- main
if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="盈高 ASM 服务端模拟器")
    ap.add_argument("--host", default="0.0.0.0")
    ap.add_argument("--port", type=int, default=80)
    ap.add_argument("--udp-port", type=int, default=36533, help="客户端 UDP 探测端口")
    ap.add_argument("--log", default=None, help="请求日志路径，默认 ./requests.jsonl")
    args = ap.parse_args()

    if args.log:
        REQ_LOG = os.path.abspath(args.log)

    # ---- UDP 探测应答 ----
    # 客户端用 UDP <server>:36533 判断"服务器通不通"
    # （日志原话：UPD ping:[10.110.125.20] Port:[36533] failed → 和服务器不通）
    def udp_echo(port):
        import socket
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
        try:
            s.bind(("0.0.0.0", port))
        except Exception as e:
            print("[udp] bind %d failed: %s" % (port, e))
            return
        print("[udp] listening on 0.0.0.0:%d" % port)
        while True:
            try:
                data, addr = s.recvfrom(4096)
                _record({"ts": time.strftime("%F %T"), "method": "UDP",
                         "path": "/udp:%d" % port, "query": "",
                         "headers": {"from": "%s:%d" % addr}, "body_len": len(data),
                         "body": data.hex()})
                # 客户端探测包：<len:4>"PING"<pad><seq:6>
                # 回 PONG，保留 length 与 seq
                if port == 37527:
                    # SPA 单包授权：回 BuildPostSPARet 期待的 XML
                    resp = b"<ASM><LoginRet>0</LoginRet><WaitResult>1</WaitResult></ASM>"
                elif len(data) >= 8 and data[4:8] == b"PING":
                    resp = data[:4] + b"PONG" + data[8:]
                else:
                    resp = data
                s.sendto(resp, addr)
            except Exception:
                pass

    threading.Thread(target=udp_echo, args=(args.udp_port,), daemon=True).start()
    # SPA 单包授权端口（客户端 PostSPAToServer 打这里）
    threading.Thread(target=udp_echo, args=(37527,), daemon=True).start()

    # ---- TCP 36600 帧协议（IsaNetwork.c StartSvrConnect → 37527）----
    # 帧格式： LENGTH:<n>;VERSION:01;CRYPT:00;SERIAL:<s>;TYPE:<t>;  + <n> 字节 XML
    def tcp36600(port):
        import socket
        s = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        s.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
        try:
            s.bind(("0.0.0.0", port))
            s.listen(16)
        except Exception as e:
            print("[tcp] bind %d failed: %s" % (port, e))
            return
        print("[tcp] listening on 0.0.0.0:%d (36600 frame)" % port)

        def handle(c, a):
            buf = b""
            conn_id = "%s:%d#%d" % (a[0], a[1], int(time.time() * 1000) % 100000)
            try:
                while True:
                    d = c.recv(65535)
                    if not d:
                        break
                    buf += d
                    _record({"ts": time.strftime("%F %T"), "method": "TCPCHUNK",
                             "path": "/tcp:%d" % port, "query": conn_id,
                             "headers": {"conn": conn_id}, "body_len": len(d),
                             "body": d.decode("latin-1")[:400],
                             "hex": d.hex()})

                    # ---- 二进制帧：<len:4 LE><payload>，payload 以 "ASM\x01" 开头 ----
                    while len(buf) >= 4:
                        ln = struct.unpack("<I", buf[:4])[0]
                        if ln < 4 or ln > 1 << 20:
                            buf = b""
                            break
                        if len(buf) < ln:
                            break
                        pay = buf[4:ln]
                        buf = buf[ln:]
                        if pay[:4] != b"ASM5":
                            continue
                        # 头 = ASM\x01 之后到第一个 '<' 之前
                        lt = pay.find(b"<", 4)
                        if lt < 0:
                            head, body = pay, b""
                        else:
                            head, body = pay[:lt], pay[lt:]
                        typ, ser = "", "0"
                        if body:
                            m = re.search(rb"<TradeCode>([^<]*)</TradeCode>", body)
                            if m:
                                typ = m.group(1).decode("gbk", "replace")
                            m2 = re.search(rb"<Serial>(\d+)</Serial>", body)
                            if m2:
                                ser = m2.group(1).decode()
                        _record({"ts": time.strftime("%F %T"), "method": "TCPBIN",
                                 "path": "/tcp:%d" % port,
                                 "query": "TYPE=" + typ,
                                 "headers": {"SERIAL": ser,
                                             "HEADHEX": head[:48].hex()},
                                 "body_len": len(body),
                                 "body": body.decode("gbk", "replace")[:4000],
                                 "hex": body[:64].hex()})
                        if not typ:
                            typ = "NotifyReconnectToSvr"
                        rb = ("<ASM><TradeCode>%s</TradeCode><Result>0</Result>"
                              "<Serial>%s</Serial></ASM>" % (typ, ser)).encode("gbk")
                        # 客户端 PacketCode.c(decode:460) 会对 LENGTH 段做 zlib 解压
                        # → 回帧 payload 必须 zlib 压缩（level 9，与 sub_1003D930 一致）
                        try:
                            body_out = zlib.compress(rb, 9)
                        except Exception:
                            body_out = rb
                        out = ("LENGTH:%d;VERSION:01;CRYPT:00;SERIAL:%s;TYPE:SvrReplyAgt;"
                               % (len(body_out), ser)).encode() + body_out
                        c.sendall(out)
                        continue

                    # ---- 文本帧：LENGTH:<n>;VERSION:01;...;<n> 字节 XML ----
                    if b";" in buf and b"<" not in buf.split(b";", 1)[0]:
                        head, buf = buf.split(b";", 1)
                        kv = dict(x.split(b":", 1) for x in head.split(b";") if b":" in x)
                        ln = int(kv.get(b"LENGTH", b"0") or 0)
                        while len(buf) < ln:
                            more = c.recv(65535)
                            if not more:
                                break
                            buf += more
                        body, buf = buf[:ln], buf[ln:]
                        typ = kv.get(b"TYPE", b"").decode()
                        ser = kv.get(b"SERIAL", b"0").decode()
                        _record({"ts": time.strftime("%F %T"), "method": "TCPTEXT",
                                 "path": "/tcp:%d" % port,
                                 "query": "TYPE=" + typ,
                                 "headers": {"SERIAL": ser},
                                 "body_len": len(body),
                                 "body": body.decode("gbk", "replace")[:4000]})
                        rb = ("<ASM><TradeCode>%s</TradeCode><Result>0</Result></ASM>"
                              % typ).encode("gbk")
                        out = ("LENGTH:%d;VERSION:01;CRYPT:00;SERIAL:%s;TYPE:SvrReplyAgt;"
                               % (len(rb), ser)).encode() + rb
                        c.sendall(out)
            except Exception:
                pass
            finally:
                try:
                    c.close()
                except Exception:
                    pass

        while True:
            try:
                c, a = s.accept()
            except Exception:
                break
            threading.Thread(target=handle, args=(c, a), daemon=True).start()

    threading.Thread(target=tcp36600, args=(37527,), daemon=True).start()

    print("=" * 60)
    print(" fake ASM server")
    print("   listen : http://%s:%d" % (args.host, args.port))
    print("   udp    : %s:%d" % (args.host, args.udp_port))
    print("   log    : %s" % REQ_LOG)
    print("   probe  : http://127.0.0.1:%d/__check" % args.port)
    print("   view   : http://127.0.0.1:%d/__log" % args.port)
    print("=" * 60)

    # threaded=True 必须：客户端是多线程并发（worker + 心跳）
    app.run(host=args.host, port=args.port, threaded=True, debug=False, use_reloader=False)
