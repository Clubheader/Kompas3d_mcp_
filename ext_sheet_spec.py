# -*- coding: utf-8 -*-
"""Прямой псевдоним модуля ``kompas_mcp.tools.sheet_spec`` для обратной совместимости импортов."""
import sys
import kompas_mcp.tools.sheet_spec as _impl

sys.modules[__name__] = _impl
