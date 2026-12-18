"""Scoped local Adobe Illustrator drawing using the original image-ppt cache."""

from __future__ import annotations

from contextlib import contextmanager
import ctypes
import hashlib
import json
import math
import os
from pathlib import Path, PureWindowsPath
import re
import struct
import sys
import time
import uuid
from xml.etree import ElementTree

HERE = Path(__file__).resolve().parent
REQUEST_ENV = "YANLABS_IMAGE_PPT_ILLUSTRATOR_REQUEST"
RUN_ID = re.compile(r"[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}")
MAX_SVG = 8 * 1024 * 1024
OUTPUTS = {"svg": "master.svg", "ai": "design.ai", "png": "preview.png"}
MUTEX = r"Local\YanLabs.Illustrator.Vector.v1"
SVG_NS = "http://www.w3.org/2000/svg"


class BridgeError(Exception):
    def __init__(self, code, message, *, status="failed"):
        super().__init__(message)
        self.code = code
        self.status = status


def failure(error):
    return {"ok": False, "status": error.status, "verified": False,
            "code": error.code, "message": str(error)}


def ordinary(path):
    for part in (*reversed(path.parents), path):
        facts = part.lstat()
        if part.is_symlink() or getattr(facts, "st_file_attributes", 0) & 0x400:
            raise BridgeError("ILLUSTRATOR_PATH_SCOPE", "任务路径包含链接或目录联接。")
    return path


def scope(request):
    raw = request.get("workspace")
    run_id = request.get("requestId")
    if (not isinstance(raw, str) or not Path(raw).is_absolute() or os.name == "nt" and raw.startswith(("\\", "//"))
            or not isinstance(run_id, str) or not RUN_ID.fullmatch(run_id)):
        raise BridgeError("ILLUSTRATOR_SCOPE", "缺少有效的本对话工作区或原生任务编号。")
    workspace = ordinary(Path(os.path.abspath(raw)))
    if not workspace.is_dir():
        raise BridgeError("ILLUSTRATOR_SCOPE", "本对话工作区不可用。")
    return workspace, run_id, workspace / "illustrator-runs" / run_id


def source_bytes(workspace, relative):
    if not isinstance(relative, str) or len(relative) > 512 or "\\" in relative:
        raise BridgeError("ILLUSTRATOR_SOURCE_SCOPE", "请提交本对话内的相对 SVG 路径。")
    parts = relative.split("/")
    if (not relative.lower().endswith(".svg") or any(part in {"", ".", ".."} for part in parts)
            or any(":" in part or PureWindowsPath(part).is_reserved() or part.endswith((" ", ".")) for part in parts)):
        raise BridgeError("ILLUSTRATOR_SOURCE_SCOPE", "请提交本对话内的相对 SVG 路径。")
    file = ordinary(workspace.joinpath(*parts))
    if not file.is_file():
        raise BridgeError("ILLUSTRATOR_SOURCE_SCOPE", "SVG 文件不存在。")
    with file.open("rb") as stream:
        data = stream.read(MAX_SVG + 1)
    if not data or len(data) > MAX_SVG:
        raise BridgeError("ILLUSTRATOR_SVG_SIZE", "SVG 文件为空或超过 8 MiB。")
    return data


def audit(data):
    try:
        source = data.decode("utf-8-sig")
        source = re.sub(r"^\s*<\?xml\s+[^?]*\?>\s*", "", source, count=1, flags=re.I)
        if re.search(r"<!\s*(?:DOCTYPE|ENTITY)|<\?", source, re.I):
            raise ValueError("XML declarations")
        root = ElementTree.fromstring(source)
    except (UnicodeError, ValueError, ElementTree.ParseError) as error:
        raise BridgeError("ILLUSTRATOR_SVG_INVALID", "需要 UTF-8 SVG，且不能包含外部实体或处理指令。") from error
    if root.tag not in {"svg", "{" + SVG_NS + "}svg"}:
        raise BridgeError("ILLUSTRATOR_SVG_INVALID", "输入文件的根元素必须是 SVG。")
    for element in root.iter():
        name = element.tag.rsplit("}", 1)[-1].lower()
        if (element.tag.startswith("{") and not element.tag.startswith("{" + SVG_NS + "}")) or name in {
            "script", "style", "foreignobject", "image", "feimage", "video", "audio", "iframe", "animate", "set",
        }:
            raise BridgeError("ILLUSTRATOR_VECTOR_UNSUPPORTED", "SVG 包含无法作为本地可编辑矢量导入的元素。")
        for key, value in element.attrib.items():
            attr = key.rsplit("}", 1)[-1].lower()
            links = list(re.finditer(r"url\s*\(([^)]*)\)", value, re.I))
            if (attr.startswith("on") or attr in {"base", "src"}
                    or attr == "href" and not re.fullmatch(r"#[\w.:-]+", value)
                    or re.search(r"@import|javascript:", value, re.I)
                    or any(not re.fullmatch(r"\s*#[\w.:-]+\s*", match[1]) for match in links)):
                raise BridgeError("ILLUSTRATOR_VECTOR_UNSUPPORTED", "SVG 包含脚本、外链或外部资源引用。")


def sha(data):
    return hashlib.sha256(data).hexdigest()


def json_write(path, content):
    temporary = path.with_name(path.name + "." + uuid.uuid4().hex + ".tmp")
    with temporary.open("x", encoding="utf-8") as stream:
        json.dump(content, stream, ensure_ascii=False, allow_nan=False, separators=(",", ":"))
        stream.flush()
        os.fsync(stream.fileno())
    os.replace(temporary, path)


def identity_matches(value, expected):
    return isinstance(value, dict) and isinstance(expected, dict) and all(
        isinstance(value.get(key), value_type) and not isinstance(value.get(key), bool)
        and (value[key] > 0 if value_type is int else re.fullmatch(r"[1-9]\d{0,20}", value[key]))
        and type(expected.get(key)) is value_type and value[key] == expected[key]
        for key, value_type in (("pid", int), ("hwnd", int), ("processStartTicks", str))
    )


def artifact(workspace, directory, kind):
    file = ordinary(directory / OUTPUTS[kind])
    with file.open("rb") as stream:
        header = stream.read(24)
        if (kind == "ai" and not header.startswith(b"%PDF-")
                or kind == "png" and (len(header) < 24 or not header.startswith(b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR")
                                      or not all(struct.unpack(">II", header[16:24])))):
            raise BridgeError("ILLUSTRATOR_ARTIFACT_UNVERIFIED", "Illustrator 原生导出的文件格式无法核对。")
        digest = hashlib.sha256(header)
        count = len(header)
        end = header[-12:]
        for block in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(block)
            count += len(block)
            end = (end + block[-12:])[-12:]
        if kind == "png" and end != b"\x00\x00\x00\x00IEND\xaeB\x60\x82":
            raise BridgeError("ILLUSTRATOR_ARTIFACT_UNVERIFIED", "Illustrator 原生预览文件尚未完整导出。")
    if not count:
        raise BridgeError("ILLUSTRATOR_ARTIFACT_UNVERIFIED", "Illustrator 成果文件为空。")
    return {"kind": kind, "path": file.relative_to(workspace).as_posix(), "sha256": digest.hexdigest(), "size": count}


def journal_path(request, directory, run_id):
    if "receiptRoot" not in request:
        return directory / "receipt.json"
    raw = request["receiptRoot"]
    if not isinstance(raw, str) or not Path(raw).is_absolute() or os.name == "nt" and raw.startswith(("\\", "//")):
        raise BridgeError("ILLUSTRATOR_RECEIPT_SCOPE", "Illustrator 需要有效的客户端回执目录。")
    private = ordinary(Path(os.path.abspath(raw)))
    if not private.is_dir() or private.is_relative_to(directory.parent.parent):
        raise BridgeError("ILLUSTRATOR_RECEIPT_SCOPE", "客户端回执目录必须位于对话工作区之外。")
    return private / (run_id + ".json")


def save_receipt(path, workspace, directory, receipt):
    json_write(path, {**receipt, "workspace": str(workspace)})
    mirror = directory / "receipt.json"
    if path != mirror:
        try:
            json_write(mirror, receipt)
        except OSError:
            # The authoritative main-side receipt remains queryable.
            pass


def status(request):
    workspace, run_id, directory = scope(request)
    path = journal_path(request, directory, run_id)
    if not path.is_file():
        if directory.exists():
            return {"requestId": run_id, **failure(BridgeError("ILLUSTRATOR_RUN_UNCONFIRMED", "原生任务已登记，写入回执尚未确认。", status="unknown"))}
        return {"requestId": run_id, **failure(BridgeError("ILLUSTRATOR_RUN_NOT_FOUND", "没有此对话的 Illustrator 原生任务。", status="missing"))}
    try:
        receipt = json.loads(ordinary(path).read_text(encoding="utf-8"))
        if (receipt.get("schema") != 1 or receipt.get("requestId") != run_id
                or os.path.normcase(receipt.pop("workspace", "")) != os.path.normcase(str(workspace))):
            raise ValueError("receipt identity")
        if receipt.get("status") == "completed":
            actual = [artifact(workspace, directory, kind) for kind in OUTPUTS]
            if (receipt.get("verified") is not True or actual != receipt.get("artifacts")
                    or actual[0]["sha256"] != receipt.get("sourceSha256")):
                raise ValueError("artifact identity")
        return receipt
    except (OSError, BridgeError, ValueError, TypeError):
        return {"requestId": run_id, **failure(BridgeError("ILLUSTRATOR_RUN_UNCONFIRMED", "无法核对原任务回执或原生成果字节。", status="unknown"))}


def geometry(directory):
    # Reuse the original parser and its fontTools dependency from the pinned
    # release/runtime, never an implementation supplied by the SVG.
    product = HERE.parent
    distribution = product.parent.parent
    for root in (distribution / "origin-runtime", distribution / "vendor" / "origin-runtime"):
        site = root / "site-packages"
        if (site / "fontTools" / "__init__.py").is_file():
            sys.path.insert(0, str(site))
            break
    try:
        from prepare_illustrator_cache import prepare
        return prepare(directory / "master.svg", directory / ".geometry", directory.name, 20, 50, 320, 2200)
    except ImportError as error:
        raise BridgeError("ILLUSTRATOR_RUNTIME_MISSING", "客户端缺少随包 Illustrator 几何依赖。") from error
    except (OSError, ValueError) as error:
        raise BridgeError("ILLUSTRATOR_VECTOR_UNSUPPORTED", "这份 SVG 的几何不能由 Illustrator 可编辑绘图通道重建。") from error


def js(value):
    return json.dumps(value, ensure_ascii=True, allow_nan=False, separators=(",", ":"))


def quote_file(path):
    return "new File(" + js(Path(path).as_posix()) + ")"


def base_document(layer):
    return (
        "var name=" + js(layer) + ";var target=null;var sameName=0;"
        "for(var i=0;i<app.documents.length;i++){var d=app.documents[i];"
        "for(var k=0;k<d.layers.length;k++){if(d.layers[k].name===name){"
        "if(target!==null)throw new Error('Duplicate task document');target=d;}}}"
        "if(target===null)throw new Error('Task document is absent');"
    )


def illustrator_render(native, directory, cache, state):
    layer = "YANLABS_" + directory.name.replace("-", "")
    view = cache["view_box"]
    width, height = (float(value) for value in view[2:4])
    if not (math.isfinite(width) and math.isfinite(height) and width > 0 and height > 0):
        raise BridgeError("ILLUSTRATOR_VECTOR_UNSUPPORTED", "SVG 的画布尺寸无效。")
    scale = min(1.0, 4096 / max(width, height))
    width, height = width * scale, height * scale
    if min(width, height) < 1:
        raise BridgeError("ILLUSTRATOR_VECTOR_UNSUPPORTED", "SVG 的画布比例超出 Illustrator 原生预览范围。")
    native.call("var d=app.documents.add(DocumentColorSpace.RGB," + js(width) + "," + js(height)
                + ");d.layers[0].name=" + js(layer) + ";d.activate();app.redraw();return 'OK';")
    runtime = quote_file(HERE / "illustrator_cached_runtime.jsx")
    draw_defaults = {"placement": "center", "maxWidthFraction": 1, "maxHeightFraction": 1,
                     "delayMs": 0, "redrawEvery": 8, "targetLayerName": layer, "rootGroupName": state["root_group_name"]}

    def draw(config):
        # The original cache runner selects by name. Reject duplicate names
        # before calling it, and keep this check in the very same COM call.
        return native.call(base_document(layer) +
                           "for(var i=0;i<app.documents.length;i++){if(app.documents[i].name===target.name)sameName++;}"
                           "if(sameName!==1)throw new Error('Ambiguous task document');target.activate();"
                           "if(typeof $.global.IMAGE_AI_CACHED_CONFIG!=='undefined')throw new Error('Drawing context occupied');"
                           "$.global.IMAGE_AI_CACHED_CONFIG=" + js({**draw_defaults, **config}) + ";"
                           "$.global.IMAGE_AI_CACHED_CONFIG.targetDocumentName=target.name;"
                           "try{return $.evalFile(" + runtime + ");}finally{delete $.global.IMAGE_AI_CACHED_CONFIG;}")

    for batch in state["batches"]:
        batch_file = directory / ".geometry" / ("batch-" + str(batch["index"]) + ".json")
        atoms = [cache["atoms"][index] for index in batch["atom_indices"]]
        json_write(batch_file, {"viewBox": view, "atoms": atoms})
        receipt = draw({"operation": "draw", "batchJsonPath": batch_file.as_posix(), "batchGroupName": batch["group_name"]})
        if not re.search(r"(?:^|\|)total=" + str(len(atoms)) + r"(?:$|\|)", receipt):
            raise BridgeError("ILLUSTRATOR_NATIVE_RECEIPT", "Illustrator 未确认本批绘制的对象数。", status="unknown")
    draw({"operation": "normalize", "batchGroupNames": [batch["group_name"] for batch in state["batches"]]})

    output, preview = directory / "design.ai", directory / "preview"
    result = native.call(
        base_document(layer)
        + "var out=" + quote_file(output) + ";if(out.exists)throw new Error('Task output already exists');"
        + "var saver=new IllustratorSaveOptions();saver.pdfCompatible=true;saver.compressed=true;target.saveAs(out,saver);"
        + "if(target.fullName.fsName.toLowerCase()!==out.fsName.toLowerCase()||!target.saved)"
        + "throw new Error('Native AI save was not verified');"
        + "var p=new ExportOptionsPNG24();p.antiAliasing=true;p.transparency=false;p.artBoardClipping=true;"
        + "target.exportFile(" + quote_file(preview) + ",ExportType.PNG24,p);app.redraw();"
        + "return ['OK',target.pathItems.length,target.textFrames.length,target.rasterItems.length,target.placedItems.length].join('|');"
    ).split("|")
    if len(result) != 5 or not all(part.isdigit() for part in result[1:]):
        raise BridgeError("ILLUSTRATOR_NATIVE_RECEIPT", "Illustrator 未返回原生路径与文字回执。", status="unknown")
    counts = dict(zip(("paths", "textFrames", "rasterItems", "placedItems"), map(int, result[1:])))
    expect_text = sum(atom["kind"] == "text" for atom in cache["atoms"])
    if (counts["textFrames"] != expect_text or counts["rasterItems"] or counts["placedItems"]
            or expect_text < len(cache["atoms"]) and not counts["paths"]):
        raise BridgeError("ILLUSTRATOR_NATIVE_EDITABILITY", "Illustrator 原生对象数量未通过可编辑性核验。")
    return counts


def render(request, native):
    workspace, run_id, directory = scope(request)
    journal = journal_path(request, directory, run_id)
    if directory.exists() or journal.exists():
        original = status(request)
        source_hash = original.get("sourceSha256")
        if source_hash and (original.get("source") != request.get("source")
                            or source_hash != sha(source_bytes(workspace, request.get("source")))):
            return {"requestId": run_id, **failure(BridgeError("ILLUSTRATOR_REQUEST_CONFLICT", "同一原生任务编号的 SVG 字节已变化。"))}
        return original
    try:
        data = source_bytes(workspace, request.get("source"))
        source_hash = sha(data)
        if "sourceSha256" in request and request["sourceSha256"] != source_hash:
            raise BridgeError("ILLUSTRATOR_SOURCE_CHANGED", "SVG 在客户端预检后发生变化，请先核对真实文件。")
        audit(data)
        expected = request.get("expectedIdentity")
        connection = native.connect(launch=False)
        if (connection.get("status") != "connected" or connection.get("verified") is not True
                or not identity_matches(connection.get("identity"), expected)):
            raise BridgeError("ILLUSTRATOR_CONNECTION_CHANGED", "请核对当前对话连接的 Illustrator 窗口后重试。")
        directory.parent.mkdir(exist_ok=True)
        ordinary(directory.parent)
        directory.mkdir()
    except BridgeError as error:
        return {"requestId": run_id, **failure(error), "status": "failed", "notStarted": True}
    except (OSError, ValueError):
        return {"requestId": run_id, "notStarted": True, **failure(BridgeError("ILLUSTRATOR_REQUEST_UNAVAILABLE", "Illustrator 输入或任务目录不可用。"))}
    receipt = {"schema": 1, "requestId": run_id, "source": request["source"], "sourceSha256": source_hash,
               "identity": connection["identity"], "version": connection["version"]}
    save_receipt(journal, workspace, directory, {**receipt, "ok": False, "status": "unknown", "verified": False,
                                               "code": "ILLUSTRATOR_RUN_UNCONFIRMED", "message": "原生绘制已登记，等待本轮回执。"})
    started = False
    try:
        with (directory / "master.svg").open("xb") as stream:
            stream.write(data)
        cache, state = geometry(directory)
        if not cache["atoms"]:
            raise BridgeError("ILLUSTRATOR_VECTOR_UNSUPPORTED", "SVG 没有可在 Illustrator 中绘制的对象。")
        started = True
        completed = illustrator_render(native, directory, cache, state)
        if not native.same_window(expected):
            raise BridgeError("ILLUSTRATOR_CONNECTION_CHANGED", "绘制后 Illustrator 窗口身份无法核对。", status="unknown")
        result = {**receipt, "ok": True, "status": "completed", "verified": True, "native": completed,
                  "artifacts": [artifact(workspace, directory, kind) for kind in OUTPUTS]}
    except BridgeError as error:
        result = {**receipt, **failure(error), **({"notStarted": True} if not started else {})}
    except Exception:
        result = {**receipt, **failure(BridgeError("ILLUSTRATOR_RUN_UNCONFIRMED", "原生结果未确认。已保留任务目录和当前窗口。", status="unknown"))}
    save_receipt(journal, workspace, directory, result)
    return result


def registered_servers():
    import winreg
    root = winreg.HKEY_CLASSES_ROOT
    names = ["Illustrator.Application"]
    try:
        version = winreg.QueryValue(root, r"Illustrator.Application\CurVer")
        if re.fullmatch(r"Illustrator\.Application\.\d+(?:\.\d+)?", version, re.I):
            names.append(version)
    except OSError:
        pass
    servers = {}
    for name in names:
        try:
            clsid = winreg.QueryValue(root, name + r"\CLSID")
            if not re.fullmatch(r"\{[0-9a-fA-F-]{36}\}", clsid):
                continue
            command = os.path.expandvars(winreg.QueryValue(root, rf"CLSID\{clsid}\LocalServer32"))
            match = re.match(r'^\s*(?:"([^"]+)"|(.+?Illustrator\.exe))(?=\s|$)', command, re.I)
            executable = Path(match[1] or match[2]) if match else None
            if executable and executable.is_absolute() and executable.name.casefold() == "illustrator.exe" and executable.is_file():
                servers[name] = str(executable.resolve())
        except OSError:
            continue
    return servers


def plausible_installation():
    for env in ("ProgramFiles", "ProgramW6432"):
        base = os.environ.get(env)
        if base and any((folder / "Support Files" / "Contents" / "Windows" / "Illustrator.exe").is_file()
                        for folder in (Path(base) / "Adobe").glob("Adobe Illustrator*")):
            return True
    return False


def start_ticks(pid):
    from ctypes import wintypes
    kernel = ctypes.WinDLL("kernel32", use_last_error=True)
    kernel.OpenProcess.argtypes = (wintypes.DWORD, wintypes.BOOL, wintypes.DWORD)
    kernel.OpenProcess.restype = wintypes.HANDLE
    handle = kernel.OpenProcess(0x1000, False, pid)
    if not handle:
        return None
    try:
        created, exited, cpu, user = (wintypes.FILETIME() for _ in range(4))
        kernel.GetProcessTimes.argtypes = (wintypes.HANDLE,) + (ctypes.POINTER(wintypes.FILETIME),) * 4
        if not kernel.GetProcessTimes(handle, *(ctypes.byref(item) for item in (created, exited, cpu, user))):
            return None
        if exited.dwHighDateTime or exited.dwLowDateTime:
            return None
        return str((created.dwHighDateTime << 32) | created.dwLowDateTime)
    finally:
        kernel.CloseHandle.argtypes = (wintypes.HANDLE,)
        kernel.CloseHandle(handle)


class WindowsIllustrator:
    def __init__(self):
        if os.name != "nt":
            raise BridgeError("ILLUSTRATOR_PLATFORM_UNSUPPORTED", "此 Illustrator 原生接入需要 Windows。", status="unavailable")
        try:
            import pythoncom
            import win32com.client
            import win32event
            import win32gui
            import win32process
        except ImportError as error:
            raise BridgeError("ILLUSTRATOR_RUNTIME_MISSING", "此运行环境缺少 Windows COM 组件。", status="unavailable") from error
        self.com = win32com.client
        self.pythoncom = pythoncom
        self.event = win32event
        self.gui = win32gui
        self.process = win32process
        self.servers = registered_servers()
        self.app = None
        self.session = ctypes.c_ulong()
        if not ctypes.windll.kernel32.ProcessIdToSessionId(os.getpid(), ctypes.byref(self.session)):
            raise BridgeError("ILLUSTRATOR_WINDOW_UNCONFIRMED", "无法核对当前 Windows 登录会话。", status="unknown")

    @contextmanager
    def exclusive(self):
        self.pythoncom.CoInitialize()
        try:
            handle = self.event.CreateMutex(None, False, MUTEX)
            acquired = self.event.WaitForSingleObject(handle, 0) in (0, 0x80)
            try:
                if not acquired:
                    raise BridgeError("ILLUSTRATOR_BUSY", "本机已有 Illustrator 原生操作正在处理。", status="unknown")
                yield
            finally:
                if acquired:
                    self.event.ReleaseMutex(handle)
                handle.Close()
        finally:
            self.app = None
            self.pythoncom.CoUninitialize()

    def inventory(self):
        try:
            service = self.com.GetObject(r"winmgmts:\\.\root\cimv2")
            rows = service.ExecQuery("SELECT ProcessId,ExecutablePath FROM Win32_Process "
                                     "WHERE Name='Illustrator.exe' AND SessionId=" + str(self.session.value))
            return [(int(row.ProcessId), str(row.ExecutablePath or "")) for row in rows]
        except Exception as error:
            raise BridgeError("ILLUSTRATOR_WINDOW_UNCONFIRMED", "无法读取本登录会话的 Illustrator 进程。", status="unknown") from error

    def window(self, pid):
        handles = []

        def visit(hwnd, _):
            if (self.gui.IsWindowVisible(hwnd) and not self.gui.GetWindow(hwnd, 4)
                    and self.process.GetWindowThreadProcessId(hwnd)[1] == pid
                    # Illustrator replaces the home screen caption with the
                    # opened document's name while retaining its window class.
                    and self.gui.GetClassName(hwnd).casefold() == "illustrator"):
                handles.append(int(hwnd))

        self.gui.EnumWindows(visit, None)
        ticks = start_ticks(pid) if len(handles) == 1 else None
        return {"pid": pid, "hwnd": handles[0], "processStartTicks": ticks} if ticks else None

    def same_window(self, expected):
        rows = self.inventory()
        return len(rows) == 1 and identity_matches(self.window(rows[0][0]), expected)

    def connect(self, launch=False):
        rows = self.inventory()
        if not self.servers:
            if rows or plausible_installation():
                raise BridgeError("ILLUSTRATOR_COM_UNAVAILABLE", "已发现 Illustrator，尚未核对到官方 COM 注册。", status="unavailable")
            raise BridgeError("ILLUSTRATOR_NOT_INSTALLED", "本机没有检测到 Illustrator 安装。", status="not_installed")
        if len(rows) > 1:
            raise BridgeError("ILLUSTRATOR_MULTIPLE_WINDOWS", "检测到多个 Illustrator 实例，无法确认目标窗口。", status="blocked")
        if not rows and not launch:
            return {"ok": True, "status": "disconnected", "verified": False}
        if rows:
            exe = os.path.normcase(rows[0][1])
            names = [name for name, expected in self.servers.items() if os.path.normcase(expected) == exe]
            if not names or not (before := self.window(rows[0][0])):
                raise BridgeError("ILLUSTRATOR_WINDOW_UNCONFIRMED", "当前 Illustrator 主窗口或安装身份尚未核对。", status="unknown")
            for name in names:
                try:
                    self.app = self.com.GetActiveObject(name)
                    break
                except self.pythoncom.com_error:
                    continue
            if self.app is None:
                raise BridgeError("ILLUSTRATOR_COM_UNAVAILABLE", "当前 Illustrator 没有可核对的活动 COM 对象。", status="unavailable")
        else:
            name, executable = next(iter(self.servers.items()))
            before = None
            try:
                self.app = self.com.Dispatch(name)
            except self.pythoncom.com_error as error:
                raise BridgeError("ILLUSTRATOR_START_UNCONFIRMED", "Illustrator 启动回执未确认，请查看本机窗口。", status="unknown") from error
            end = time.monotonic() + 15
            while time.monotonic() < end:
                rows = self.inventory()
                if len(rows) > 1:
                    raise BridgeError("ILLUSTRATOR_MULTIPLE_WINDOWS", "检测到多个 Illustrator 实例。", status="blocked")
                if rows and os.path.normcase(rows[0][1]) == os.path.normcase(executable):
                    before = self.window(rows[0][0])
                    if before:
                        break
                time.sleep(0.15)
            if not before:
                raise BridgeError("ILLUSTRATOR_START_UNCONFIRMED", "Illustrator 主窗口未通过核对，请查看本机启动状态。", status="unknown")
        response = self.call("return ['OK',app.name,app.version].join('|');").split("|")
        if len(response) != 3 or "illustrator" not in response[1].casefold() or not re.fullmatch(r"\d+(?:\.\d+){0,4}", response[2]) or not self.same_window(before):
            raise BridgeError("ILLUSTRATOR_WINDOW_UNCONFIRMED", "Illustrator 窗口与官方 COM 响应未能对应。", status="unknown")
        self.identity = before
        return {"ok": True, "status": "connected", "verified": True, "version": response[2], "identity": before}

    def call(self, body):
        try:
            result = self.app.DoJavaScript("(function(){" + body + "}())")
        except self.pythoncom.com_error as error:
            raise BridgeError("ILLUSTRATOR_COM_UNCONFIRMED", "Illustrator 原生操作回执未确认。", status="unknown") from error
        if not isinstance(result, str):
            raise BridgeError("ILLUSTRATOR_NATIVE_RECEIPT", "Illustrator 未返回本次原生操作回执。", status="unknown")
        if result.startswith(("ERROR|", "PARTIAL|")):
            raise BridgeError("ILLUSTRATOR_NATIVE_REJECTED", "Illustrator 返回绘制错误：" + result[:450])
        if result != "OK" and not result.startswith("OK|"):
            raise BridgeError("ILLUSTRATOR_NATIVE_RECEIPT", "Illustrator 返回了无法核对的原生操作回执。", status="unknown")
        return result


def execute(action, request, native_factory=WindowsIllustrator, *, controlled=False):
    fields = {"inspect": set(), "connect": set(), "status": {"workspace", "requestId"},
              "render": {"workspace", "requestId", "source", "expectedIdentity"}}
    try:
        if controlled and action in {"render", "status"}:
            fields[action].add("receiptRoot")
        if controlled and action == "render":
            fields[action].add("sourceSha256")
        if not isinstance(request, dict) or action not in fields or request.keys() != fields[action]:
            raise BridgeError("ILLUSTRATOR_SCOPE", "Illustrator 请求字段与固定操作不匹配。")
        if action == "status":
            return status(request)
        native = native_factory()
        with native.exclusive():
            if action == "render":
                return render(request, native)
            return native.connect(launch=action == "connect")
    except BridgeError as error:
        return failure(error)
    except (OSError, ValueError, TypeError):
        return failure(BridgeError("ILLUSTRATOR_REQUEST_UNAVAILABLE", "Illustrator 本机请求或路径无法核对。"))
    except Exception:
        return failure(BridgeError("ILLUSTRATOR_REQUEST_UNCONFIRMED", "Illustrator 本机请求结果未确认。", status="unknown"))


def main(arguments):
    allowed = {"inspect", "connect", "render", "status"}
    if len(arguments) not in {1, 2} or arguments[0] not in allowed or len(arguments) == 2 and arguments[1] != "--yanlabs-controlled":
        result = failure(BridgeError("ILLUSTRATOR_SCOPE", "缺少固定 Illustrator 操作。"))
    else:
        try:
            data = os.environ.get(REQUEST_ENV, "") if len(arguments) == 2 else sys.stdin.read(16385)
            if len(data) > 16384:
                raise ValueError("request size")
            result = execute(arguments[0], json.loads(data or "{}"), controlled=len(arguments) == 2)
        except (ValueError, UnicodeError):
            result = failure(BridgeError("ILLUSTRATOR_SCOPE", "Illustrator 请求 JSON 无效。"))
    print(json.dumps(result, ensure_ascii=False, separators=(",", ":")), flush=True)
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
