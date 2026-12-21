"""pptx-templates のレンダラーパッケージ。入口は build_pptx.py（互換シム）とここ。"""
from .core import Theme  # noqa: F401
from .engine import RENDERERS, build, main  # noqa: F401
