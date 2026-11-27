# -*- coding: utf-8 -*-
"""Компактный индекс COM API КОМПАС-3D (API5 + API7) с ленивым SQLite-кэшем.

Источники данных:
- библиотеки типов установленного КОМПАС-3D v23 (``kAPI7.tlb``, ``kAPI5.tlb``, ``ksConstants*.tlb``);
- необязательные stub-файлы SDK (``KompasAPI7.pyi``, ``Kompas6API5.pyi``, ``constants.py``).

Оптимизация памяти:
Вместо загрузки всех 1 092 интерфейсов в виде гигантского JSON-словаря (~6 МБ RAM),
``load()`` открывает компактную БД SQLite и возвращает ленивое отображение (``LazyApiIndex``).
Классы и перечисления подгружаются точечно по имени с небольшим LRU-кэшем (64 записи),
что сокращает потребление RAM с ~5.9 МБ до ~0.2 МБ при полной обратной совместимости API.
"""
from collections.abc import Mapping
from functools import lru_cache
import difflib
import json
import os
import re
import sqlite3

_ROOT_DIR = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

STUBS_DIR = os.environ.get("KOMPAS_STUBS_DIR") or os.path.join(_ROOT_DIR, "stubs")
STUB_FILES = {"api7": "KompasAPI7.pyi", "api5": "Kompas6API5.pyi"}
CACHE_PATH = os.path.join(_ROOT_DIR, "logs", "api_index.json")
SQLITE_CACHE_VERSION = 1

_CLASS_RE = re.compile(r"^class (\w+)\(([^)]*)\):(?:\s*#\s*(\S+))?", re.M)
_DEF_RE = re.compile(r"^    def (\w+)\(self(?:, )?([^)]*)\)(?: -> ([^:]+))?:", re.M)
_ENUM_RE = re.compile(r"^class (\w+):\s*#\s*(\S+)", re.M)
_CONST_RE = re.compile(r"^    (\w+)\s*=\s*(-?\d+)\s*\n(?:\s*\"\"\"(.*?)\"\"\")?", re.M | re.S)


def _default_db_path() -> str:
    """Путь к постоянному SQLite-кэшу COM-индекса в ``%LOCALAPPDATA%\\kompas3d-mcp``."""
    base = os.environ.get("LOCALAPPDATA") or os.path.join(_ROOT_DIR, "logs")
    return os.path.join(base, "kompas3d-mcp", "api_index.db")


DB_CACHE_PATH = _default_db_path()


def _first_doc_line(body: str) -> str:
    """Извлекает первую строку заголовка описания интерфейса из stub-файла."""
    m = re.search(r'"""\s*\n\s*##\s*(.+)', body)
    return m.group(1).strip() if m else ""


def parse_stub(text: str, api: str) -> dict:
    """Разбирает Python stub-файл (``.pyi``): базовые интерфейсы, свойства и методы."""
    out = {}
    heads = list(_CLASS_RE.finditer(text))
    for i, h in enumerate(heads):
        body = text[h.end(): heads[i + 1].start() if i + 1 < len(heads) else len(text)]
        bases = [b.strip() for b in h.group(2).split(",") if b.strip() and b.strip() != "IDispatch"]
        cls = {"api": api, "bases": bases, "doc": _first_doc_line(body), "props": {}, "methods": {}}
        prev_prop = False
        for line_m in re.finditer(r"^    (@property|@\w+\.setter|def .*)$", body, re.M):
            line = line_m.group(1)
            if line == "@property":
                prev_prop = True
                continue
            sm = re.match(r"@(\w+)\.setter", line)
            if sm:
                if sm.group(1) in cls["props"]:
                    cls["props"][sm.group(1)]["rw"] = True
                prev_prop = False
                continue
            dm = _DEF_RE.match("    " + line)
            if not dm:
                continue
            name, args, ret = dm.group(1), dm.group(2), (dm.group(3) or "").strip()
            if prev_prop:
                if name not in cls["props"]:
                    cls["props"][name] = {"type": ret, "rw": False}
            elif not name.startswith("_") and name not in cls["props"]:
                arg_names = [a.split(":")[0].split("=")[0].strip() for a in args.split(",") if a.strip()]
                cls["methods"][name] = {"args": arg_names, "ret": ret}
            prev_prop = False
        out[h.group(1)] = cls
    return out


def parse_enums(text: str) -> dict:
    """Разбирает перечисления из ``constants.py`` в словарь ``{Enum: {page, values}}``."""
    out = {}
    heads = list(_ENUM_RE.finditer(text))
    for i, h in enumerate(heads):
        body = text[h.end(): heads[i + 1].start() if i + 1 < len(heads) else len(text)]
        vals = {}
        for c in _CONST_RE.finditer(body):
            vals[c.group(1)] = [int(c.group(2)), (c.group(3) or "").strip()]
        out[h.group(1)] = {"page": h.group(2), "values": vals}
    return out


def _detect_kompas_bin() -> str:
    """Автоматически определяет папку ``Bin`` установленного КОМПАС-3D через реестр Windows."""
    env = os.environ.get("KOMPAS_BIN", "").strip()
    if env and os.path.isdir(env):
        return env
    default = r"C:\Program Files\ASCON\Bin"
    if os.path.isdir(default):
        return default
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"KOMPAS.Application.7\CLSID") as k:
            clsid, _ = winreg.QueryValueEx(k, None)
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, rf"CLSID\{clsid}\LocalServer32") as k:
            cmd, _ = winreg.QueryValueEx(k, None)
        exe = cmd.strip().strip('"').split('"')[0]
        bdir = os.path.dirname(exe)
        if os.path.isdir(bdir):
            return bdir
    except Exception:
        pass
    return env or default


# Библиотеки типов установленного КОМПАС-3D — источник истины по составу членов v23
KOMPAS_BIN = _detect_kompas_bin()
TLB_FILES = {
    "api7": "kAPI7.tlb",
    "api5": "kAPI5.tlb",
    "const": "ksConstants.tlb",
    "const3d": "ksConstants3D.tlb",
}
_IDISPATCH = {
    "QueryInterface", "AddRef", "Release",
    "GetTypeInfoCount", "GetTypeInfo", "GetIDsOfNames", "Invoke",
}


def parse_typelib(path: str, api: str):
    """Читает интерфейсы и перечисления напрямую из COM-файла ``.tlb`` без запуска КОМПАС."""
    import pythoncom
    tl = pythoncom.LoadTypeLib(path)
    classes, enums = {}, {}
    for k in range(tl.GetTypeInfoCount()):
        ti = tl.GetTypeInfo(k)
        ta = ti.GetTypeAttr()
        name = tl.GetDocumentation(k)[0]
        if ta.typekind == pythoncom.TKIND_ENUM:
            vals = {}
            for v in range(ta.cVars):
                vd = ti.GetVarDesc(v)
                vals[ti.GetNames(vd.memid)[0]] = [int(vd.value), ""]
            enums[name] = {"page": "", "values": vals}
            continue
        if ta.typekind not in (pythoncom.TKIND_DISPATCH, pythoncom.TKIND_INTERFACE):
            continue
        props, meths = {}, {}
        for f in range(ta.cFuncs):
            fd = ti.GetFuncDesc(f)
            names = ti.GetNames(fd.memid)
            m = names[0]
            if m in _IDISPATCH:
                continue
            if fd.invkind == pythoncom.INVOKE_FUNC:
                meths[m] = {"args": list(names[1:]), "ret": ""}
            else:
                p = props.setdefault(m, {"type": "", "rw": False, "args": []})
                if fd.invkind == pythoncom.INVOKE_PROPERTYGET:
                    p["args"] = list(names[1:])
                else:
                    p["rw"] = True
                    if not p["args"]:
                        p["args"] = list(names[1:])
        classes[name] = {
            "api": api,
            "bases": [],
            "doc": "",
            "props": props,
            "methods": meths,
            "src": "tlb",
        }
    return classes, enums


def _sources():
    """Возвращает список исходных файлов (stubs + tlb) и их метки времени изменения."""
    files = [os.path.join(STUBS_DIR, f) for f in list(STUB_FILES.values()) + ["constants.py"]]
    files = [f for f in files if os.path.exists(f)]
    files += [p for p in (os.path.join(KOMPAS_BIN, t) for t in TLB_FILES.values()) if os.path.exists(p)]
    return files, [round(os.path.getmtime(f)) for f in files]


def _merge_class(stub: dict, tlb: dict) -> dict:
    """Объединяет описание интерфейса из stub-файла и фактический состав членов из ``.tlb``."""
    out = dict(stub)
    props = {k: dict(v) for k, v in stub["props"].items()}
    for k, v in tlb["props"].items():
        if k in props:
            props[k]["rw"] = props[k]["rw"] or v["rw"]
            props[k]["args"] = v["args"]
        else:
            props[k] = dict(v, inherited_or_new=True)
    meths = dict(stub["methods"])
    for k, v in tlb["methods"].items():
        meths.setdefault(k, v)
        if v["args"]:
            meths[k] = dict(meths[k], args=v["args"])
    out.update(props=props, methods=meths, src="stub+tlb")
    return out


def build() -> dict:
    """Собирает полный индекс классов и перечислений из доступных stubs и ``.tlb``."""
    _, mt = _sources()
    classes = {}
    enums = {}
    for api, fn in STUB_FILES.items():
        sp = os.path.join(STUBS_DIR, fn)
        if os.path.exists(sp):
            with open(sp, encoding="utf-8") as f:
                classes.update(parse_stub(f.read(), api))
    cp = os.path.join(STUBS_DIR, "constants.py")
    if os.path.exists(cp):
        with open(cp, encoding="utf-8") as f:
            enums = parse_enums(f.read())
    for api, fn in TLB_FILES.items():
        p = os.path.join(KOMPAS_BIN, fn)
        if not os.path.exists(p):
            continue
        t_classes, t_enums = parse_typelib(p, api)
        for name, c in t_classes.items():
            classes[name] = _merge_class(classes[name], c) if name in classes else c
        for name, e in t_enums.items():
            if name in enums:
                for v, val in e["values"].items():
                    enums[name]["values"].setdefault(v, val)
            else:
                enums[name] = e
    return {"key": mt, "classes": classes, "enums": enums}


class _SqliteTableMap(Mapping):
    """Ленивое отображение ``имя -> dict`` поверх таблицы SQLite с LRU-кэшем на 64 записи.

    Позволяет обращаться к 1 000+ интерфейсам как к обычному ``dict``,
    удерживая в оперативной памяти только реально запрошенные элементы.
    """

    __slots__ = ("_db_path", "_table", "_names", "_get_cached")

    def __init__(self, db_path: str, table: str, names: tuple):
        self._db_path = db_path
        self._table = table
        self._names = names
        names_set = frozenset(names)

        @lru_cache(maxsize=64)
        def _fetch(name: str):
            if name not in names_set:
                raise KeyError(name)
            con = sqlite3.connect(f"file:{db_path}?mode=ro", uri=True)
            try:
                row = con.execute(
                    f"SELECT payload FROM {table} WHERE name = ?", (name,)
                ).fetchone()
            finally:
                con.close()
            if row is None:
                raise KeyError(name)
            return json.loads(row[0])

        self._get_cached = _fetch

    def __getitem__(self, key: str):
        return self._get_cached(key)

    def __iter__(self):
        return iter(self._names)

    def __len__(self) -> int:
        return len(self._names)

    def __contains__(self, key: object) -> bool:
        return key in self._names


def _write_sqlite_cache(db_path: str, idx: dict) -> None:
    """Атомарно сохраняет собранный индекс в компактную базу SQLite."""
    os.makedirs(os.path.dirname(os.path.abspath(db_path)), exist_ok=True)
    tmp_db = f"{db_path}.{os.getpid()}.tmp"
    if os.path.exists(tmp_db):
        try:
            os.remove(tmp_db)
        except OSError:
            pass
    con = sqlite3.connect(tmp_db)
    try:
        con.execute("PRAGMA journal_mode = OFF")
        con.execute("PRAGMA synchronous = OFF")
        con.execute("CREATE TABLE meta (k TEXT PRIMARY KEY, v TEXT NOT NULL)")
        con.execute("CREATE TABLE classes (name TEXT PRIMARY KEY, payload TEXT NOT NULL)")
        con.execute("CREATE TABLE enums (name TEXT PRIMARY KEY, payload TEXT NOT NULL)")
        con.executemany(
            "INSERT INTO classes (name, payload) VALUES (?, ?)",
            [(k, json.dumps(v, ensure_ascii=False, separators=(",", ":"))) for k, v in idx["classes"].items()],
        )
        con.executemany(
            "INSERT INTO enums (name, payload) VALUES (?, ?)",
            [(k, json.dumps(v, ensure_ascii=False, separators=(",", ":"))) for k, v in idx["enums"].items()],
        )
        meta_val = json.dumps({"v": SQLITE_CACHE_VERSION, "key": idx["key"]}, separators=(",", ":"))
        con.execute("INSERT INTO meta (k, v) VALUES ('meta', ?)", (meta_val,))
        con.commit()
    except Exception:
        con.close()
        try:
            os.remove(tmp_db)
        except OSError:
            pass
        raise
    con.close()
    os.replace(tmp_db, db_path)


def _open_sqlite_cache(db_path: str, expected_key: list):
    """Открывает актуальный SQLite-кэш как ленивый словарь ``{"key", "classes", "enums"}``."""
    if not os.path.isfile(db_path):
        return None
    con = None
    try:
        con = sqlite3.connect(f"file:{db_path}?mode=ro", uri=True)
        row = con.execute("SELECT v FROM meta WHERE k = 'meta'").fetchone()
        if not row:
            return None
        meta = json.loads(row[0])
        if meta.get("v") != SQLITE_CACHE_VERSION or meta.get("key") != expected_key:
            return None
        cls_names = tuple(r[0] for r in con.execute("SELECT name FROM classes ORDER BY name"))
        enum_names = tuple(r[0] for r in con.execute("SELECT name FROM enums ORDER BY name"))
        return {
            "key": expected_key,
            "classes": _SqliteTableMap(db_path, "classes", cls_names),
            "enums": _SqliteTableMap(db_path, "enums", enum_names),
        }
    except (sqlite3.Error, ValueError):
        return None
    finally:
        if con is not None:
            con.close()


_MEM = {"idx": None}


def load(db_path: str = None) -> dict:
    """Загружает ленивый COM-индекс из SQLite-кэша (или пересобирает при изменении ``.tlb``)."""
    _, mt = _sources()
    target_db = db_path or DB_CACHE_PATH
    if _MEM["idx"] is not None and _MEM["idx"]["key"] == mt and db_path is None:
        return _MEM["idx"]

    lazy = _open_sqlite_cache(target_db, mt)
    if lazy is None:
        raw_idx = build()
        try:
            _write_sqlite_cache(target_db, raw_idx)
            lazy = _open_sqlite_cache(target_db, mt) or raw_idx
        except OSError:
            lazy = raw_idx

    if db_path is None:
        _MEM["idx"] = lazy
    return lazy


def mro(idx: dict, cls: str) -> list:
    """Возвращает интерфейс и все его базовые интерфейсы (обход в ширину без повторов)."""
    seen, queue = [], [cls]
    classes = idx["classes"]
    while queue:
        c = queue.pop(0)
        if c in seen or c not in classes:
            continue
        seen.append(c)
        queue.extend(classes[c]["bases"])
    return seen


def member(idx: dict, cls: str, name: str):
    """Возвращает описание члена интерфейса с учётом наследования, либо ``None``."""
    classes = idx["classes"]
    for c in mro(idx, cls):
        d = classes[c]
        if name in d["props"]:
            return dict(d["props"][name], kind="prop", owner=c)
        if name in d["methods"]:
            return dict(d["methods"][name], kind="method", owner=c)
    return None


def members(idx: dict, cls: str) -> dict:
    """Возвращает все свойства и методы интерфейса с учётом базовых классов."""
    classes = idx["classes"]
    props, meths = {}, {}
    for c in reversed(mro(idx, cls)):
        props.update(classes[c]["props"])
        meths.update(classes[c]["methods"])
    return {"props": props, "methods": meths}


def similar(names, name: str, n: int = 5) -> list:
    """Подбирает похожие имена интерфейсов/методов для подсказки при опечатке."""
    low = {x.lower(): x for x in names}
    hits = difflib.get_close_matches(name.lower(), list(low), n=n, cutoff=0.6)
    sub = [x for x in names if name.lower() in x.lower() and low.get(x.lower()) not in hits]
    return [low[h] for h in hits] + sub[: max(0, n - len(hits))]


def o3d_interfaces(idx: dict) -> dict:
    """Сопоставляет значения ``ksObj3dTypeEnum`` с именами API7-интерфейсов."""
    out = {}
    classes = idx["classes"]
    enums = idx["enums"]
    ks_obj = enums["ksObj3dTypeEnum"] if "ksObj3dTypeEnum" in enums else {}
    for _, (val, doc) in ks_obj.get("values", {}).items():
        m = re.search(r"API 7:\s*(I\w+)", doc)
        if m and m.group(1) in classes:
            out[val] = m.group(1)
    return out
