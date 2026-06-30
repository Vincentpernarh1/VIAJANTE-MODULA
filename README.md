

pyinstaller --noconsole --name "VIAJNATE MODULOS" --icon "VIAJANTE/Viajante.ico" --hidden-import VIAJANTE.main --hidden-import VIAJANTE.DB --hidden-import saturacao_realizado.main --hidden-import saturacao_realizado.DB --hidden-import VIAJANTE_ENGENHARIA.main --hidden-import VIAJANTE_ENGENHARIA.DB --hidden-import playwright --hidden-import playwright.sync_api --hidden-import dotenv --add-data "VIAJANTE;VIAJANTE" --add-data "saturacao_realizado;saturacao_realizado" --add-data "VIAJANTE_ENGENHARIA;VIAJANTE_ENGENHARIA" main.py# VIAJANTE-MODULA
