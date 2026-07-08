"""
Resolves the single BD data folder shared by VIAJANTE, saturacao_realizado
and VIAJANTE_ENGENHARIA. All three modules (and the shared updater) call
get_bd_dir() instead of computing their own module-local "BD" path, so they
always read/write the same files.
"""
import os
import sys


def get_bd_dir():
    if getattr(sys, 'frozen', False):
        # All three modules run as the same frozen exe, so the exe's own
        # folder is a stable, shared location regardless of which module
        # (--viajante/--saturacao/--engenharia) is currently dispatched.
        return os.path.join(os.path.dirname(sys.executable), "BD")
    repo_root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(repo_root, "BD")
