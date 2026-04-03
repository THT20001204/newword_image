import os
from pathlib import Path

from dify_plugin import DifyPluginEnv, Plugin


def load_extra_env_from_file() -> None:
    env_file = Path(__file__).resolve().parent / ".env"
    if not env_file.exists():
        return

    for raw_line in env_file.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue

        key, value = line.split("=", 1)
        key = key.strip()
        value = value.strip().strip('"').strip("'")
        if key and key not in os.environ:
            os.environ[key] = value


load_extra_env_from_file()
plugin = Plugin(DifyPluginEnv())

if __name__ == "__main__":
    plugin.run()
