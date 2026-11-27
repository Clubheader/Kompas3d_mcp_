# -*- coding: utf-8 -*-
"""Управление COM-подключением и межпроцессной блокировкой КОМПАС-3D.

Основные механизмы:
- Именованный Windows-мьютекс ``Local\\KompasMcpComLock`` защищает единственный
  экземпляр ``KOMPAS.Exe`` от параллельного вмешательства разных сессий MCP-клиентов.
- Контекстный менеджер ``batch_com_session()`` позволяет ``kompas_batch``
  удерживать один COM-контекст и переиспользовать прокси ``(kompas, app7)``
  на протяжении всей цепочки вызовов, убирая лишние ``CoInitialize`` и
  ``GetActiveObject`` на каждом шаге батча.
- ``CoUninitialize()`` намеренно не вызывается при выходе из ``com_context()``:
  COM-прокси в локальных переменных вызывающей функции освобождаются Python
  после ``__exit__``, и снятие апартамента до этого момента приводит к падению процесса.
"""
from contextlib import contextmanager
import threading

import pythoncom
from win32com.client import Dispatch, GetActiveObject, gencache

PROGID_API7 = "KOMPAS.Application.7"
PROGID_API5 = "KOMPAS.Application.5"

# Имя межпроцессного мьютекса и таймаут ожидания (больше бюджета kompas_batch = 240 с)
COM_MUTEX_NAME = "Local\\KompasMcpComLock"
COM_LOCK_WAIT_S = 300.0

_COM_MUTEX = [None]
_COM_ABANDONED = [False]
_TYPED_MODS = {}

# Потоколокальное состояние активного батча: кэшируем глубину захвата и COM-прокси
_TLS = threading.local()


def _com_mutex():
    """Возвращает дескриптор именованного Windows-мьютекса (создаётся один раз на процесс)."""
    import ctypes
    if _COM_MUTEX[0] is None:
        h = ctypes.windll.kernel32.CreateMutexW(None, False, COM_MUTEX_NAME)
        _COM_MUTEX[0] = h or 0
    return _COM_MUTEX[0]


def acquire_com(timeout_s: float = COM_LOCK_WAIT_S) -> None:
    """Захватывает межпроцессную блокировку КОМПАС-3D либо выбрасывает понятную ошибку."""
    import ctypes
    depth = getattr(_TLS, "lock_depth", 0)
    if depth > 0:
        # Внутри активного батча/вложенного вызова мьютекс уже принадлежит этому потоку
        _TLS.lock_depth = depth + 1
        return
    h = _com_mutex()
    if not h:
        _TLS.lock_depth = 1
        return
    r = ctypes.windll.kernel32.WaitForSingleObject(h, int(timeout_s * 1000))
    if r == 0:  # WAIT_OBJECT_0 — штатный захват
        _TLS.lock_depth = 1
        return
    if r == 0x80:  # WAIT_ABANDONED — прошлый владелец аварийно завершился
        _COM_ABANDONED[0] = True
        _TLS.lock_depth = 1
        return
    raise RuntimeError(
        f"КОМПАС занят другим агентом дольше {timeout_s:.0f} с. Повтори вызов; "
        "если повторяется — значит где-то идёт длинная операция, дождись её."
    )


def release_com() -> None:
    """Освобождает межпроцессную блокировку при выходе из самого внешнего уровня."""
    import ctypes
    depth = getattr(_TLS, "lock_depth", 0)
    if depth > 1:
        _TLS.lock_depth = depth - 1
        return
    _TLS.lock_depth = 0
    h = _COM_MUTEX[0]
    if h:
        ctypes.windll.kernel32.ReleaseMutex(h)


def invalidate_batch_cache() -> None:
    """Сбрасывает кэшированные COM-прокси текущей батч-сессии (например, при ошибке COM)."""
    _TLS.typed_api = None
    _TLS.app7 = None


@contextmanager
def com_lock(timeout_s: float = COM_LOCK_WAIT_S):
    """Удерживает межпроцессную блокировку КОМПАС-3D на серию операций."""
    acquire_com(timeout_s)
    try:
        yield
    finally:
        release_com()


@contextmanager
def batch_com_session(timeout_s: float = COM_LOCK_WAIT_S):
    """Сессия пакетного выполнения для ``kompas_batch``.

    Один раз инициализирует COM-апартамент, один раз захватывает Windows-мьютекс и
    кэширует прокси ``(kompas, app7)`` на время батча. При выходе кэш очищается,
    чтобы не удерживать COM-ссылки между запросами.
    """
    pythoncom.CoInitialize()
    acquire_com(timeout_s)
    prev_in_batch = getattr(_TLS, "in_batch", False)
    _TLS.in_batch = True
    _TLS.typed_api = None
    _TLS.app7 = None
    try:
        yield
    finally:
        _TLS.typed_api = None
        _TLS.app7 = None
        _TLS.in_batch = prev_in_batch
        release_com()


@contextmanager
def com_context():
    """Открывает COM-контекст для одного вызова инструмента.

    Если вызов идёт внутри ``batch_com_session()``, повторные системные вызовы
    ``CoInitialize`` и ``WaitForSingleObject`` пропускаются — накладные расходы ~0 мс.
    """
    if getattr(_TLS, "in_batch", False) and getattr(_TLS, "lock_depth", 0) > 0:
        yield
        return
    pythoncom.CoInitialize()
    acquire_com(COM_LOCK_WAIT_S)
    try:
        yield
    finally:
        release_com()


def get_running(progid: str):
    """Возвращает уже запущенный экземпляр COM из ROT или ``None``."""
    try:
        return GetActiveObject(progid)
    except pythoncom.com_error:
        return None


def get_typed_api():
    """Возвращает типизированную пару ``(KompasObject API5, IApplication API7)``.

    Сгенерированные модули ``gencache`` кэшируются один раз на процесс.
    Внутри ``batch_com_session()`` пара прокси переиспользуется между шагами батча,
    убирая повторные обращения к ROT и ``EnsureDispatch``.
    """
    if getattr(_TLS, "in_batch", False) and getattr(_TLS, "typed_api", None) is not None:
        return _TLS.typed_api

    m5 = _TYPED_MODS.get("m5")
    if m5 is None:
        m5 = gencache.EnsureModule("{0422828C-F174-495E-AC5D-D31014DBBE87}", 0, 1, 0)
        _TYPED_MODS["m5"] = m5
    m7 = _TYPED_MODS.get("m7")
    if m7 is None:
        m7 = gencache.EnsureModule("{69AC2981-37C0-4379-84FD-5DD2F3C0A520}", 0, 1, 0)
        _TYPED_MODS["m7"] = m7

    raw5 = get_running(PROGID_API5) or Dispatch(PROGID_API5)
    kompas = m5.KompasObject(
        raw5._oleobj_.QueryInterface(m5.KompasObject.CLSID, pythoncom.IID_IDispatch)
    )
    raw7 = get_running(PROGID_API7)
    app7 = gencache.EnsureDispatch(raw7 if raw7 is not None else PROGID_API7)

    if getattr(_TLS, "in_batch", False):
        _TLS.typed_api = (kompas, app7)
    return kompas, app7
