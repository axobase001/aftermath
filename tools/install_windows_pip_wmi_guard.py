from __future__ import annotations

import site
from pathlib import Path

GUARD = '''"""Windows Python 3.13 WMI guard.

Installed by AfterMath development setup because this Python environment hangs
inside platform._wmi queries during pip install. The standard-library fallback
still reports Windows version information.
"""

try:
    import os
    import platform

    if os.name == "nt" and hasattr(platform, "_wmi"):
        platform._wmi = None
except Exception:
    pass
'''


def main() -> None:
    user_site = Path(site.getusersitepackages())
    user_site.mkdir(parents=True, exist_ok=True)
    target = user_site / "sitecustomize.py"
    if target.exists() and "platform._wmi" not in target.read_text(encoding="utf-8", errors="ignore"):
        raise SystemExit(f"Refusing to overwrite existing sitecustomize.py: {target}")
    target.write_text(GUARD, encoding="utf-8")
    print(target)


if __name__ == "__main__":
    main()
