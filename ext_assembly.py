# -*- coding: utf-8 -*-
"""Прямой псевдоним модуля ``kompas_mcp.tools.assembly_ext`` для обратной совместимости импортов."""
import sys
import kompas_mcp.tools.assembly_ext as _impl

sys.modules[__name__] = _impl
