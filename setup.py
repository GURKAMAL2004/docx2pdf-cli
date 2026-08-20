"""Compatibility shim.

All project metadata lives in ``pyproject.toml``; this file exists so that
``python setup.py`` invocations and very old tooling keep working.
"""

from setuptools import setup

setup()
