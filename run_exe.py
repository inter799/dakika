# -*- coding: utf-8 -*-
"""
dakika Windows EXE 入口。

职责：
1. 将数据目录固定在 exe 同级的 data/ 下（避免 onefile 临时目录退出即丢失）
2. 修正打包后的模板目录路径
3. 启动内置 Flask 服务，并自动用默认浏览器打开页面
4. 环境变量 DAKIKA_NO_BROWSER=1 可禁止自动打开浏览器（用于测试）

用法：双击 dakika.exe；关闭控制台窗口或按 Ctrl+C 即可停止服务。
"""

import os
import sys
import socket
import threading
import webbrowser
from pathlib import Path

APP_NAME = "dakika"
DEFAULT_PORT = 5000


def _exe_dir() -> Path:
    """exe 所在目录（开发环境下为源码目录）。"""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def _resource_dir() -> Path:
    """打包后的资源解包目录（onefile 的 _MEIPASS）；开发环境下为源码目录。"""
    return Path(getattr(sys, "_MEIPASS", _exe_dir())).resolve()


def _port_available(port: int) -> bool:
    """检测本机 127.0.0.1 端口是否可绑定。"""
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        try:
            s.bind(("127.0.0.1", port))
            return True
        except OSError:
            return False


def _pick_port() -> int:
    """优先使用环境变量 PORT 或 5000；被占用时自动选一个空闲端口。"""
    preferred = DEFAULT_PORT
    env_port = os.environ.get("PORT")
    if env_port:
        try:
            preferred = int(env_port)
        except ValueError:
            pass
    if _port_available(preferred):
        return preferred
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(("127.0.0.1", 0))
        return s.getsockname()[1]


def main() -> None:
    exe_dir = _exe_dir()
    resource_dir = _resource_dir()

    # 数据目录固定在 exe 同级 data/，卸载/升级 exe 不影响题库与上传文件
    data_dir = Path(os.environ.get("DATA_DIR", exe_dir / "data"))
    os.environ["DATA_DIR"] = str(data_dir)
    data_dir.mkdir(parents=True, exist_ok=True)

    if getattr(sys, "frozen", False) and str(resource_dir) not in sys.path:
        # 确保 PyInstaller 解包目录位于模块搜索路径中（定位内置模板/依赖）
        sys.path.insert(0, str(resource_dir))

    import app as dakika_app

    flask_app = dakika_app.app
    templates_dir = resource_dir / "templates"
    if templates_dir.is_dir():
        # 打包后 __file__ 可能位于临时解包目录，这里显式指定模板路径更稳妥
        flask_app.template_folder = str(templates_dir)

    port = _pick_port()
    url = f"http://127.0.0.1:{port}"

    print("=" * 60)
    print("  dakika — 文件上传 → 题目生成器（本地版）")
    print(f"  访问地址: {url}")
    print(f"  数据目录: {data_dir}")
    print("  无需登录、无需联网；关闭本窗口或按 Ctrl+C 停止服务")
    print("=" * 60)

    if os.environ.get("DAKIKA_NO_BROWSER") != "1":
        threading.Timer(1.2, lambda: webbrowser.open(url)).start()

    try:
        flask_app.run(
            host="127.0.0.1",
            port=port,
            debug=False,
            use_reloader=False,
            threaded=True,
        )
    except KeyboardInterrupt:
        print("\n服务已停止。")
    except OSError as exc:
        print(f"\n[错误] 服务启动失败: {exc}")
        input("按回车键退出...")
        sys.exit(1)


if __name__ == "__main__":
    main()
