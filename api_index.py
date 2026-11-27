# -*- coding: utf-8 -*-
"""Прямой псевдоним модуля ``kompas_mcp.indexes.api_index`` для обратной совместимости импортов."""
import sys
import kompas_mcp.indexes.api_index as _impl

sys.modules[__name__] = _impl
