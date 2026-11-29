"""User-local path settings for the two outreach skills. Requires only Python."""
import argparse
from contextlib import contextmanager
import json
import os
from pathlib import Path
import sys
from tempfile import NamedTemporaryFile


def settings_path():
    override = os.environ.get("TAOCI_CONFIG_DIR")
    if override:
        return Path(override).expanduser().resolve() / "settings.json"
    home = Path(os.environ.get("APPDATA") or os.environ.get("XDG_CONFIG_HOME") or Path.home() / ".config")
    return home / "taoci" / "settings.json"


def read_settings():
    path = settings_path()
    if not path.exists():
        return {}
    config = json.loads(path.read_text(encoding="utf-8"))
    if not isinstance(config, dict) or not all(config.get(k) for k in ("data_dir", "workbook", "template")):
        raise ValueError(f"配置文件不完整，请核对 {path}")
    return config


@contextmanager
def config_lock():
    directory = settings_path().parent
    directory.mkdir(parents=True, exist_ok=True)
    with (directory / "settings.lock").open("a+b") as guard:
        guard.seek(0)
        if os.name == "nt":
            import msvcrt
            msvcrt.locking(guard.fileno(), msvcrt.LK_LOCK, 1)
        else:
            import fcntl
            fcntl.flock(guard, fcntl.LOCK_EX)
        try:
            yield
        finally:
            if os.name == "nt":
                guard.seek(0)
                msvcrt.locking(guard.fileno(), msvcrt.LK_UNLCK, 1)
            else:
                fcntl.flock(guard, fcntl.LOCK_UN)


def write_settings(config):
    path = settings_path()
    with NamedTemporaryFile(dir=path.parent, delete=False) as stream:
        temp = Path(stream.name)
        try:
            stream.write((json.dumps(config, ensure_ascii=False, indent=2) + "\n").encode())
        except BaseException:
            stream.close()
            temp.unlink(missing_ok=True)
            raise
    try:
        os.replace(temp, path)
    finally:
        temp.unlink(missing_ok=True)


def data_path(value):
    path = Path(value).expanduser()
    if not path.is_absolute():
        raise ValueError(f"请选择绝对路径：{path}")
    path = path.resolve()
    siblings = Path(__file__).resolve().parents[2]
    for folder in (siblings / "taoci-email", siblings / "taoci-email-summary", settings_path().parent):
        if path == folder or folder in path.parents:
            raise ValueError("请选择安装目录和本机配置目录之外的数据位置。")
    return path


def workbook_path(value, *, existing):
    path = data_path(value)
    if path.suffix.lower() != ".xlsx" or not path.parent.is_dir() or path.is_dir():
        raise ValueError("请选择可访问目录中的 .xlsx 文件。")
    if existing and not path.is_file():
        raise ValueError(f"已选择的汇总表当前不可用：{path}")
    return path


def status():
    cfg = read_settings()
    if not cfg:
        return {"state": "new"}
    missing = []
    for key in ("data_dir", "profile", "template", "workbook"):
        value = cfg.get(key)
        if not value or (key == "template" and value == "default"):
            continue
        path = Path(value)
        if key == "data_dir":
            available = path.is_dir()
        elif key == "workbook" and cfg.get("workbook_pending"):
            available = path.parent.is_dir()
        else:
            available = path.is_file()
        if not available:
            missing.append(key)
    state = "ready" if cfg.get("profile") else "needs_profile"
    return dict(cfg, state="unavailable" if missing else state, missing=missing)


def store_text(directory, title, content, created):
    if not isinstance(content, str) or not content.strip():
        raise ValueError(f"{title}不能为空。")
    # Reserve a free filename, retaining pre-existing files and previous versions.
    body = content.rstrip() + "\n"
    for number in range(1, 10000):
        name = f"{title}.md" if number == 1 else f"{title}-{number}.md"
        path = directory / name
        try:
            stream = path.open("x", encoding="utf-8", newline="\n")
        except FileExistsError:
            if path.is_file() and not path.is_symlink() and path.read_bytes() == body.encode():
                return path
            continue
        created.append(path)
        with stream:
            stream.write(body)
        return path
    raise ValueError(f"请为{title}选择新的文件名。")


def save(changes):
    allowed = {"data_dir", "profile", "profile_text", "template", "template_text", "workbook", "new_workbook"}
    if not isinstance(changes, dict) or not changes or changes.keys() - allowed:
        raise ValueError("请提供有效的配置字段。")
    with config_lock():
        old = read_settings()
        cfg = dict(old)
        root_value = changes.get("data_dir", old.get("data_dir"))
        if not root_value:
            raise ValueError("请先选择资料目录。")
        root = data_path(root_value)
        moved = str(root) != old.get("data_dir")
        if not moved and not root.is_dir():
            raise ValueError(f"资料目录当前不可用：{root}")
        if "new_workbook" in changes and "workbook" in changes:
            raise ValueError("已有表和新建表只能选择一个。")
        for field in ("profile", "template"):
            if field in changes and field + "_text" in changes:
                raise ValueError(f"{field} 的文件与文本只能选择一种。")
            if field in changes:
                value = changes[field]
                if field == "template" and value == "default":
                    cfg[field] = value
                else:
                    path = data_path(value)
                    if not path.is_file():
                        raise ValueError(f"找不到文件：{path}")
                    cfg[field] = str(path)
        if "workbook" in changes:
            cfg.update(workbook=str(workbook_path(changes["workbook"], existing=True)), workbook_pending=False)
        if moved:
            root.mkdir(parents=True, exist_ok=True)
        if "new_workbook" in changes:
            target = workbook_path(changes["new_workbook"], existing=False)
            cfg.update(workbook=str(target), workbook_pending=not target.exists())
        elif "workbook" not in cfg or (moved and old.get("workbook_pending") and
                 old.get("workbook") == str(Path(old["data_dir"]) / "套磁邮件汇总.xlsx") and
                 "workbook" not in changes and not Path(old["workbook"]).exists()):
            target = root / "套磁邮件汇总.xlsx"
            if target.is_dir():
                raise ValueError(f"表格路径已被文件夹占用：{target}")
            cfg.update(workbook=str(target), workbook_pending=not target.exists())
        cfg.update(data_dir=str(root))
        cfg.setdefault("template", "default")
        created = []
        try:
            for field, title in (("profile", "个人档案"), ("template", "邮件模板")):
                if field + "_text" in changes:
                    cfg[field] = str(store_text(root, title, changes[field + "_text"], created))
                elif moved and field not in changes and old.get(field) not in (None, "default"):
                    path = Path(old[field])
                    if path.parent == Path(old["data_dir"]) and path.suffix.lower() == ".md":
                        cfg[field] = str(store_text(root, title, path.read_text(encoding="utf-8-sig"), created))
            write_settings(cfg)
        except BaseException:
            for path in created:
                path.unlink(missing_ok=True)
            raise
    return cfg


def selected_workbook(override=None):
    cfg = read_settings()
    if override is not None:
        requested = data_path(override)
        bound = str(requested) == cfg.get("workbook") and not cfg.get("workbook_pending")
        return workbook_path(requested, existing=bound)
    if not cfg or not Path(cfg["data_dir"]).is_dir():
        raise ValueError("请先选择或重新连接资料目录。")
    return workbook_path(cfg["workbook"], existing=not cfg.get("workbook_pending"))


def mark_workbook_created(path):
    cfg = read_settings()
    if cfg.get("workbook_pending") and cfg.get("workbook") == str(path):
        with config_lock():
            cfg = read_settings()
            if cfg.get("workbook_pending") and cfg.get("workbook") == str(path):
                cfg["workbook_pending"] = False
                write_settings(cfg)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("command", choices=["status", "save"])
    args = parser.parse_args()
    try:
        if args.command == "save":
            save(json.loads(sys.stdin.buffer.read().decode("utf-8-sig")))
        print(json.dumps(status(), ensure_ascii=False))
    except (ValueError, OSError, TypeError) as exc:
        parser.exit(2, f"{exc}\n")
