"""Dify 插件入口：加载 .env 并启动插件运行时。"""
import os
from pathlib import Path

from dify_plugin import DifyPluginEnv, Plugin


def load_extra_env_from_file() -> None:
    """从插件目录下的 .env 读取键值对，在未占用系统环境变量时写入 os.environ。"""
    env_file = Path(__file__).resolve().parent / ".env"
    if not env_file.exists():
        return  # 无 .env 则跳过，依赖系统或宿主注入的环境变量

    for raw_line in env_file.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue  # 空行、注释、非 KEY=VALUE 行均忽略

        key, value = line.split("=", 1)
        key = key.strip()
        value = value.strip().strip('"').strip("'")
        if key and key not in os.environ:
            os.environ[key] = value  # 不覆盖已存在变量，便于宿主优先


load_extra_env_from_file()
# 创建插件实例；Dify 通过 entrypoint 指向本模块并调用 run()
plugin = Plugin(DifyPluginEnv())

if __name__ == "__main__":
    plugin.run()  # 本地调试：python -m main
