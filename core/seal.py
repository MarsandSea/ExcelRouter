"""短密钥的本机封存：Windows 自带的数据保护接口（DPAPI，系统接口 crypt32.dll）。

封好的字符串只有同一台电脑上的同一个 Windows 账户解得开：进度文件被拷走、被别的账户读到，都还原不出原来的字节。
技能分几条命令做完一批脱敏时，用它把代号种子存进进度文件（core.desens.Job.to_state / from_state）。
不是 Windows、或系统接口调用失败时，available() 为 False，调用方就不存种子（这一批只能在一次调用里做完）。

ctypes 调用的内存安全（_call）：
  · 只调 crypt32.dll 的 CryptProtectData / CryptUnprotectData 和 kernel32.dll 的 LocalFree 三个函数，都是 Windows 2000 起
    就有、签名没变过的系统接口；每个函数先写明 argtypes / restype，参数类型不对 ctypes 直接报错，不会把错的指针传进去；
  · DLL 按名字加载：Python 3.8 起 ctypes 在 Windows 上只从系统目录等默认安全位置找，不搜当前文件夹，放一个同名 DLL 冒充不了；
  · 输入长度有上限（MAX_BYTES），输入缓冲由 Python 分配并在调用期间一直持有；
  · 系统接口返回失败、返回空指针或长度超过上限时不读内存，直接报错；读出来的字节先复制成 Python 对象，
    再用 LocalFree 释放系统分配的内存（try/finally，出错也释放）；
  · 不加载成功（不是 Windows、DLL 不在、函数不在）一律当作「这台电脑不能用」（available() 为 False），不会崩溃。

Copyright (c) 2026 AbeLin · MIT License
"""
import base64
import ctypes
import sys

_UI_FORBIDDEN = 0x1      # CRYPTPROTECT_UI_FORBIDDEN：不弹任何对话框
MAX_BYTES = 64 * 1024    # 只封短密钥：输入和系统返回的长度都不许超过它（封好后比原文长几百字节）


class _Blob(ctypes.Structure):
    _fields_ = [("cbData", ctypes.c_uint32), ("pbData", ctypes.POINTER(ctypes.c_char))]


def _call(name, data):
    if sys.platform != "win32":
        raise OSError("只在 Windows 上可用")
    if not isinstance(data, bytes) or not data or len(data) > MAX_BYTES:
        raise ValueError(f"只封 1～{MAX_BYTES} 字节的数据")
    crypt32 = ctypes.WinDLL("crypt32.dll", use_last_error=True)
    kernel32 = ctypes.WinDLL("kernel32.dll")
    fn = getattr(crypt32, name)
    fn.argtypes = [ctypes.POINTER(_Blob), ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p,
                   ctypes.c_uint32, ctypes.POINTER(_Blob)]
    fn.restype = ctypes.c_int
    kernel32.LocalFree.argtypes = [ctypes.c_void_p]
    kernel32.LocalFree.restype = ctypes.c_void_p
    buf = ctypes.create_string_buffer(data, len(data))
    src = _Blob(len(data), ctypes.cast(buf, ctypes.POINTER(ctypes.c_char)))
    out = _Blob()
    if not fn(ctypes.byref(src), None, None, None, None, _UI_FORBIDDEN, ctypes.byref(out)):
        raise OSError(f"{name} 失败（错误码 {ctypes.get_last_error()}）")
    addr = ctypes.cast(out.pbData, ctypes.c_void_p).value
    try:
        if not addr or not 0 < out.cbData <= MAX_BYTES + 4096:
            raise OSError(f"{name} 返回的结果不对（空指针或长度异常）")
        return ctypes.string_at(addr, out.cbData)
    finally:
        if addr:
            kernel32.LocalFree(addr)


def seal(data):
    """字节 → 封好的字符串（base64），只有当前 Windows 账户解得开。"""
    return base64.b64encode(_call("CryptProtectData", bytes(data))).decode("ascii")


def unseal(text):
    """seal 的反过程；换了电脑、换了账户或内容被改过时抛 ValueError。"""
    try:
        return _call("CryptUnprotectData", base64.b64decode(text.encode("ascii"), validate=True))
    except (OSError, ValueError, TypeError, AttributeError) as e:
        raise ValueError("解不开：不是这台电脑上这个 Windows 账户封的，或者内容被改过") from e


def available():
    """这台电脑能不能用：试封、试解一次。"""
    try:
        return unseal(seal(b"ok")) == b"ok"
    except (OSError, ValueError, AttributeError):
        return False
