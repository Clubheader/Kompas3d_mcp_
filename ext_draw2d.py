# -*- coding: utf-8 -*-
"""Прямой псевдоним модуля ``kompas_mcp.tools.draw2d`` для обратной совместимости импортов."""
import sys
import kompas_mcp.tools.draw2d as _impl

sys.modules[__name__] = _impl
