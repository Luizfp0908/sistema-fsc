#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
atualizar_movs.py - Alimenta as planilhas "Movs - <centro>" ja existentes com o mes novo.

USO MENSAL (todo comeco de mes)
    1) Ponha na pasta "entrada" so os arquivos NOVOS: o txt de estoque do mes
       (ex.: "Estoque Nov26.txt") e os movimentos do mes (xlsx ou txt).
       Varios centros: uma subpasta por centro (entrada/IT01/...) ou o codigo
       do centro no nome do arquivo de estoque.
    2) python atualizar_movs.py
    3) As planilhas em "saida" sao atualizadas. Antes de sobrescrever, uma copia
       vai para "saida/backup".

REGRAS
    - Os dados que ja estavam na planilha sao mantidos (inclusive a aba de
      maquinas, se voce a editou).
    - Se um mes que chega ja existia na planilha, ele SUBSTITUI o antigo (util para
      reenviar um estoque corrigido). Rodar duas vezes com os mesmos arquivos nao
      duplica nada. Para somar em vez de substituir, ponha
      SUBSTITUIR_MES_EXISTENTE = False no gerar_movs.py.
    - Centro sem arquivo novo nao e tocado.
    - Este arquivo precisa ficar na MESMA pasta do gerar_movs.py.
    - Feche as planilhas no Excel antes de rodar.
"""
from gerar_movs import main

if __name__ == "__main__":
    main(atualizar=True)
