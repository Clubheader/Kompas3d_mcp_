# -*- coding: utf-8 -*-
"""Прямой псевдоним модуля ``kompas_mcp.tools.part_ext`` для обратной совместимости импортов."""
import sys
import kompas_mcp.tools.part_ext as _impl

sys.modules[__name__] = _impl
