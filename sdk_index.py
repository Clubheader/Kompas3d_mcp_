# -*- coding: utf-8 -*-
"""Прямой псевдоним модуля ``kompas_mcp.indexes.sdk_index`` для обратной совместимости импортов."""
import sys
import kompas_mcp.indexes.sdk_index as _impl

sys.modules[__name__] = _impl
