"""
Ajuta scripturile sa gaseasca fisierele corect, atat cand ruleaza ca
script Python normal, cat si cand ruleaza ca executabil .exe (creat cu
PyInstaller). Nu trebuie modificat.
"""

import os
import sys


def folder_program():
    """Folderul unde se afla scriptul / executabilul (.exe).
    Aici cautam date_AR.xlsx si tot aici scriem fisierele rezultate."""
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


def folder_resurse():
    """Folderul cu resursele needitabile (AR_model.pdf, Borderou_model.xlsx).
    Cand ruleaza ca .exe, PyInstaller le despacheteaza intr-un folder temporar."""
    if getattr(sys, "frozen", False):
        return getattr(sys, "_MEIPASS", folder_program())
    return os.path.dirname(os.path.abspath(__file__))


def cale_program(nume_fisier):
    """Cale catre un fisier din folderul programului (date_AR.xlsx, fisiere rezultate)."""
    return os.path.join(folder_program(), nume_fisier)


def cale_resursa(nume_fisier):
    """Cale catre un fisier-resursa (AR_model.pdf, Borderou_model.xlsx)."""
    return os.path.join(folder_resurse(), nume_fisier)
