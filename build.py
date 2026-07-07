import PyInstaller.__main__

PyInstaller.__main__.run([
    'main.py',
    '--noconsole',
    '--name=VIAJANTE MODULOS',
    '--icon=VIAJANTE/Viajante.ico',

    # ── VIAJANTE ──────────────────────────────────────────────────────
    '--add-data=VIAJANTE/carreta.png;VIAJANTE',
    '--add-data=VIAJANTE/Viajante.png;VIAJANTE',
    '--add-data=VIAJANTE/Viajante.ico;VIAJANTE',
    '--add-data=VIAJANTE/Update DataBase;VIAJANTE/Update DataBase',

    # ── SATURACAO REALIZADO ───────────────────────────────────────────
    '--add-data=saturacao_realizado/carreta.png;saturacao_realizado',
    '--add-data=saturacao_realizado/Viajante.png;saturacao_realizado',
    '--add-data=saturacao_realizado/Viajante.ico;saturacao_realizado',
    '--add-data=saturacao_realizado/Update DataBase;saturacao_realizado/Update DataBase',

    # ── VIAJANTE ENGENHARIA ───────────────────────────────────────────
    '--add-data=VIAJANTE_ENGENHARIA/carreta.png;VIAJANTE_ENGENHARIA',
    '--add-data=VIAJANTE_ENGENHARIA/Viajante.png;VIAJANTE_ENGENHARIA',
    '--add-data=VIAJANTE_ENGENHARIA/Viajante.ico;VIAJANTE_ENGENHARIA',
    '--add-data=VIAJANTE_ENGENHARIA/scripts;VIAJANTE_ENGENHARIA/scripts',

    # ── hidden imports (dynamic importlib calls + third-party) ────────
    '--hidden-import=VIAJANTE.main',
    '--hidden-import=VIAJANTE.DB',
    '--hidden-import=saturacao_realizado.main',
    '--hidden-import=saturacao_realizado.DB',
    '--hidden-import=VIAJANTE_ENGENHARIA.main',
    '--hidden-import=VIAJANTE_ENGENHARIA.DB',
    '--hidden-import=playwright',
    '--hidden-import=playwright.sync_api',
    '--hidden-import=dotenv',
])
