"""
STALLANTIS — Hub de Módulos
Entry point for all STALLANTIS logistics tools.

Dev:    python main.py
Frozen: STALLANTIS.exe  (built from STALLANTIS.spec)

Button actions launch each module as a subprocess of this same script/exe,
passing a --flag so the dispatch block at the top runs the right module.
"""

import sys
import os

# ------------------------------------------------------------------ #
#  DISPATCH — runs when this script is called with a module flag      #
# ------------------------------------------------------------------ #

def _get_base():
    """Root of the VIAJANTE 2.0 folder, frozen or dev."""
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def _dispatch(flag):
    """Set up and run the requested module inside this process."""
    mapping = {
        '--viajante':    'VIAJANTE',
        '--saturacao':   'saturacao_realizado',
        '--engenharia':  'VIAJANTE_ENGENHARIA',
    }
    subfolder = mapping.get(flag)
    if subfolder is None:
        return False

    base = _get_base()

    if getattr(sys, 'frozen', False):
        # Frozen: module code lives inside _MEIPASS subfolder
        module_dir = os.path.join(sys._MEIPASS, subfolder)
    else:
        module_dir = os.path.join(base, subfolder)

    # cd into the module dir so relative paths (BD/, carreta.png, etc.) resolve
    os.chdir(module_dir)
    # Allow 'from DB import ...' absolute imports to find the module's own DB.py
    sys.path.insert(0, module_dir)

    import importlib
    # Alias the module's DB package as bare 'DB' so frozen imports work
    sys.modules['DB'] = importlib.import_module(f'{subfolder}.DB')
    importlib.import_module(f'{subfolder}.main')
    return True


if len(sys.argv) > 1 and sys.argv[1].startswith('--'):
    if _dispatch(sys.argv[1]):
        sys.exit(0)


# ------------------------------------------------------------------ #
#  HUB UI                                                              #
# ------------------------------------------------------------------ #

from tkinter import *
from tkinter import messagebox
import subprocess


class Hub:
    BG        = "#0d0d1a"
    CARD      = "#1a1a2e"
    BTN_BG    = "#16213e"
    BTN_HOVER = "#0f3460"
    FG        = "#e8e8f0"
    MUTED     = "#6e6e8a"
    DIVIDER   = "#252545"
    DISABLED_BG = "#13131f"
    DISABLED_FG = "#3a3a5a"

    def __init__(self, root):
        self.root = root
        root.title("DHL -> STALLANTIS — Hub de Módulos")
        root.geometry("520x555")
        root.configure(bg=self.BG)
        root.resizable(False, False)

        self._build_main()
        self._build_coming_soon()
        self.show_main()

    # ------------------------------------------------------------------ #
    #  Frame: Main menu                                                    #
    # ------------------------------------------------------------------ #
    def _build_main(self):
        self.main_frame = Frame(self.root, bg=self.BG)

        Label(self.main_frame, text="STALLANTIS",
              bg=self.BG, fg=self.FG,
              font=("Segoe UI", 26, "bold")).pack(pady=(36, 2))

        Label(self.main_frame, text="Hub de Módulos Logísticos",
              bg=self.BG, fg=self.MUTED,
              font=("Segoe UI", 11)).pack(pady=(0, 12))

        # Company badges
        logos_frame = Frame(self.main_frame, bg=self.BG)
        logos_frame.pack(pady=(0, 14))

        Label(logos_frame, text="  STELLANTIS  ",
              bg="#003087", fg="#ffffff",
              font=("Segoe UI", 9, "bold"),
              padx=6, pady=4).pack(side=LEFT, padx=8)

        Label(logos_frame, text="  DHL  ",
              bg="#FFCC00", fg="#D40511",
              font=("Segoe UI", 9, "bold"),
              padx=6, pady=4).pack(side=LEFT, padx=8)

        Frame(self.main_frame, bg=self.DIVIDER, height=1).pack(fill=X, padx=50, pady=(0, 24))

        self._make_btn(self.main_frame, "VIAJANTE  PWT / FIASA",
                       lambda: self._launch('--viajante'), enabled=True)
        self._make_btn(self.main_frame, "SATURAÇÃO REALIZADO",
                       lambda: self._launch('--saturacao'), enabled=True)
        self._make_btn(self.main_frame, "VIAJANTE  ENGENHARIA",
                       lambda: self._launch('--engenharia'), enabled=True)
        self._make_btn(self.main_frame, "VIAJANTE  FIAPE",
                       self.show_coming_soon, enabled=False)

        Label(self.main_frame,
              text="Stellantis Logistics  •  v2.0",
              bg=self.BG, fg=self.MUTED,
              font=("Segoe UI", 9)).pack(side=BOTTOM, pady=14)

    def _make_btn(self, parent, text, cmd, enabled):
        bg  = self.BTN_BG     if enabled else self.DISABLED_BG
        fg  = self.FG         if enabled else self.DISABLED_FG
        abg = self.BTN_HOVER  if enabled else self.DISABLED_BG
        cur = "hand2" if enabled else "arrow"

        btn = Button(
            parent, text=text,
            bg=bg, fg=fg,
            activebackground=abg, activeforeground=fg,
            font=("Segoe UI", 13, "bold"),
            relief=FLAT, cursor=cur,
            pady=14, width=28,
            command=cmd,
        )
        btn.pack(fill=X, padx=50, pady=5)

        if enabled:
            btn.bind("<Enter>", lambda e, b=btn: b.config(bg=self.BTN_HOVER))
            btn.bind("<Leave>", lambda e, b=btn: b.config(bg=self.BTN_BG))

    # ------------------------------------------------------------------ #
    #  Frame: Coming soon                                                  #
    # ------------------------------------------------------------------ #
    def _build_coming_soon(self):
        self.cs_frame = Frame(self.root, bg=self.BG)

        Label(self.cs_frame, text="VIAJANTE FIAPE",
              bg=self.BG, fg=self.FG,
              font=("Segoe UI", 22, "bold")).pack(pady=(75, 6))

        Frame(self.cs_frame, bg=self.DIVIDER, height=1).pack(fill=X, padx=60, pady=(0, 30))

        Label(self.cs_frame, text="Em desenvolvimento",
              bg=self.BG, fg=self.MUTED,
              font=("Segoe UI", 14)).pack()

        Label(self.cs_frame, text="Em breve ...",
              bg=self.BG, fg=self.MUTED,
              font=("Segoe UI", 12, "italic")).pack(pady=(4, 45))

        btn = Button(
            self.cs_frame, text="<  Voltar ao Menu",
            bg=self.BTN_BG, fg=self.FG,
            activebackground=self.BTN_HOVER, activeforeground=self.FG,
            font=("Segoe UI", 11, "bold"),
            relief=FLAT, cursor="hand2",
            pady=10, padx=30,
            command=self.show_main,
        )
        btn.pack()
        btn.bind("<Enter>", lambda e: btn.config(bg=self.BTN_HOVER))
        btn.bind("<Leave>", lambda e: btn.config(bg=self.BTN_BG))

    # ------------------------------------------------------------------ #
    #  Navigation                                                          #
    # ------------------------------------------------------------------ #
    def show_main(self):
        self.cs_frame.pack_forget()
        self.main_frame.pack(fill=BOTH, expand=True)

    def show_coming_soon(self):
        self.main_frame.pack_forget()
        self.cs_frame.pack(fill=BOTH, expand=True)

    # ------------------------------------------------------------------ #
    #  Launch — re-run this same script/exe with a flag                   #
    # ------------------------------------------------------------------ #
    def _launch(self, flag):
        base = _get_base()
        if getattr(sys, 'frozen', False):
            cmd = [sys.executable, flag]
        else:
            cmd = [sys.executable, os.path.abspath(__file__), flag]

        try:
            subprocess.Popen(cmd, cwd=base)
        except Exception as exc:
            messagebox.showerror("Erro ao abrir módulo", str(exc))


if __name__ == '__main__':
    root = Tk()
    Hub(root)
    root.mainloop()
