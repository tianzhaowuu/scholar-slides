"""scholar-slides 的排版引擎。用法见上一级目录的 SKILL.md。"""
from .deck import Deck, TexError
from .latex2omml import omml

__version__ = "1.1.0"
__all__ = ["Deck", "TexError", "omml", "__version__"]
