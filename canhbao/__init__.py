import os

_P = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "VERSION")
__version__ = open(_P, encoding="utf-8").read().strip() if os.path.exists(_P) else "?"
