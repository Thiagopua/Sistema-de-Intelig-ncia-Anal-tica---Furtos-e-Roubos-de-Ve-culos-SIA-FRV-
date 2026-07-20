# -*- coding: utf-8 -*-
"""
Gerador de Base de Dados Sintética de Exemplo (CVP / Roubos e Furtos)
---------------------------------------------------------------------
Este script gera uma planilha Excel fictícia (`dados_exemplo/ocorrencias_exemplo.xlsx`)
com a estrutura exata de colunas esperada pelo sistema de Inteligência Criminal CVP.

Os dados gerados são 100% sintéticos e simulam dinâmicas criminais realistas para
demonstrar todas as funcionalidades do motor de NLP e correlação:
1. Séries Criminais de ALTA CONFIANÇA (compartilhamento de placas, vulgos e alta coesão temporal).
2. Séries Criminais de MÉDIA CONFIANÇA (vetores taxonômicos idênticos e concentração territorial).
3. Diferenciação precisa entre 'Roubo a Entregador de Delivery' vs. 'Falso Entregador de Aplicativo'.
4. Identificação de modalidades doutrinárias diversas (Saidinha de Banco, Chapolin, Arrastão, etc.).

Autor: Antigravity AI / Polícia Civil
Data: Julho/2026
"""

import os
from pathlib import Path
import pandas as pd
import numpy as np
from datetime import datetime, timedelta

def gerar_ocorrencias_sinteticas():
    pasta_saida = Path(__file__).parent / "dados_exemplo"
    pasta_saida.mkdir(exist_ok=True)
    
    caminho_excel = pasta_saida / "ocorrencias_exemplo.xlsx"
    caminho_csv = pasta_saida / "ocorrencias_exemplo.csv"

    # Data base para simulação coesa (últimos 30 dias)
    hoje = datetime(2026, 7, 15)
    
    registros = []
    bo_counter = 1001

    def add_bo(data_dt, turno, nat, bairro, munic, lat, lon, relato):
        nonlocal bo_counter
        registros.append({
            "NÚMERO_BO": f"2026.00{bo_counter}-PC",
            "DATA_FATO": data_dt.strftime("%Y-%m-%d"),
            "TURNO": turno,
            "NATUREZA": nat,
            "BAIRRO": bairro,
            "MUNICÍPIO": munic,
            "LATITUDE": lat,
            "LONGITUDE": lon,
            "HISTÓRICO_OCORRÊNCIA": relato
        })
        bo_counter += 1

    # =========================================================================
    # SÉRIE #1: ALTA CONFIANÇA - Roubo com garupa / Dupla na moto em Boa Viagem
    # Compartilham: Placa ABC-1234, Vulgo "Fantasma", capacete vermelho, mesma área e horário
    # =========================================================================
    for i in range(5):
        dt = hoje - timedelta(days=12 - i*2)
        lats = -8.1250 + (i * 0.0015)
        lons = -34.9010 + (i * 0.0012)
        relato = (
            f"A vítima caminhava pela via pública quando foi surpreendida por dois indivíduos que chegaram em uma "
            f"motocicleta Honda CG 160 Titan de cor preta, placa ABC-1234. O passageiro (garupa), que usava capacete "
            f"vermelho e empunhava arma de fogo do tipo revólver calibre .38, anunciou o assalto dizendo 'perdeu, passa "
            f"tudo'. Durante a abordagem, o piloto chamou o comparsa pelo vulgo 'Fantasma'. Subtraíram o aparelho "
            f"celular iPhone 14 e a carteira da vítima, fugindo em alta velocidade em direção à comunidade."
        )
        add_bo(dt, "NOITE", "ROUBO A TRANSEUNTE", "BOA VIAGEM", "RECIFE", lats, lons, relato)

    # =========================================================================
    # SÉRIE #2: ALTA CONFIANÇA - Falso Entregador de Aplicativo em Santo Amaro
    # Compartilham: Placa XYZ-9876, Mochila iFood vermelha, abordagem com arma de fogo
    # =========================================================================
    for i in range(4):
        dt = hoje - timedelta(days=20 - i*4)
        lats = -8.0510 + (i * 0.0020)
        lons = -34.8820 - (i * 0.0015)
        relato = (
            f"A vítima aguardava transporte na calçada quando um indivíduo conduzindo uma moto Biz branca, placa XYZ-9876, "
            f"aproximou-se. O suspeito estava trajado com jaqueta escura e carregava nas costas uma mochila térmica vermelha "
            f"de entrega do iFood (bag), simulando ser entregador de aplicativo. Subitamente, sacou uma pistola preta da "
            f"cintura e exigiu a entrega do relógio, aliança de ouro e celular da vítima. Após a subtração, evadiu-se."
        )
        add_bo(dt, "TARDE", "ROUBO A TRANSEUNTE", "SANTO AMARO", "RECIFE", lats, lons, relato)

    # =========================================================================
    # SÉRIE #3: MÉDIA CONFIANÇA - Roubo a Entregador de Delivery em Afogados
    # Vítimas são entregadores de lanche/bag assaltados por dupla em via pública
    # =========================================================================
    for i in range(3):
        dt = hoje - timedelta(days=15 - i*5)
        lats = -8.0780 + (i * 0.0010)
        lons = -34.9150 + (i * 0.0010)
        relato = (
            f"A vítima trabalha como motoboy autônomo fazendo entregas de lanche e informou que, durante uma das entregas no "
            f"bairro, estava com sua motocicleta e a bag (mochila de entrega) nas costas quando foi fechada no trânsito por "
            f"dois elementos em uma moto sem placa. O garupa desceu com arma de fogo em punho, agrediu a vítima com socos "
            f"e subtraiu a motocicleta Honda Fan, além da mochila térmica contendo pedidos e o celular de trabalho da vítima."
        )
        add_bo(dt, "NOITE", "ROUBO DE VEÍCULO", "AFOGADOS", "RECIFE", lats, lons, relato)

    # =========================================================================
    # CASOS INDIVIDUAIS VARIADOS (Para enriquecer o Glossário, Gráficos e Matriz)
    # =========================================================================
    
    # 1. Saidinha de Banco no Centro
    add_bo(
        hoje - timedelta(days=6), "TARDE", "ROUBO A TRANSEUNTE", "CENTRO", "RECIFE", -8.0610, -34.8780,
        "A vítima relata que compareceu à agência bancária do Banco do Brasil e realizou o saque da quantia de R$ 8.000,00. "
        "Logo após sair do banco e caminhar poucos metros na calçada, foi rendida por um homem armado de revólver que "
        "sabia exatamente onde estava o envelope com o dinheiro sacado, dizendo 'passa o envelope do saque logo'. Subtraiu a quantia e fugiu."
    )

    # 2. Arrastão em Restaurante em Boa Viagem
    add_bo(
        hoje - timedelta(days=8), "NOITE", "ROUBO EM ESTABELECIMENTO COMERCIAL", "BOA VIAGEM", "RECIFE", -8.1310, -34.8990,
        "Por volta das 21h30, quatro indivíduos fortemente armados de pistolas e revólveres invadiram a pizzaria e anunciaram "
        "um arrastão. Dois suspeitos renderam os funcionários e pegaram o dinheiro da gaveta do caixa, enquanto os outros dois "
        "passaram mesa por mesa subtraindo os celulares, relógios e joias de todos os clientes no restaurante. Fugiram em um carro preto."
    )

    # 3. Roubo a Motorista de Aplicativo no Pina
    add_bo(
        hoje - timedelta(days=10), "MADRUGADA", "ROUBO DE VEÍCULO", "PINA", "RECIFE", -8.0920, -34.8860,
        "A vítima trabalha como motorista de aplicativo via Uber e 99 Pop e informou que aceitou uma corrida solicitada por "
        "dois homens. Ao chegar no destino final, os supostos passageiros anunciaram o assalto com uma faca no pescoço do "
        "motorista, obrigando-o a descer do veículo. Subtraíram o carro Chevrolet Onix, o dinheiro das corridas e o celular da vítima."
    )

    # 4. Falso Passageiro de Aplicativo na Madalena
    add_bo(
        hoje - timedelta(days=14), "MANHÃ", "ROUBO DE VEÍCULO", "MADALENA", "RECIFE", -8.0530, -34.9080,
        "O motorista de app foi acionado por um passageiro via aplicativo de transporte. No meio do trajeto, o homem sacou "
        "um simulacro de arma de fogo e ameaçou a vítima, anunciando o roubo. O autor subtraiu a carteira e o smartphone, "
        "mas não conseguiu levar o veículo devido ao bloqueador de combustível."
    )

    # 5. Puxão de Celular por Gangue da Bicicleta na Jaqueira
    add_bo(
        hoje - timedelta(days=3), "TARDE", "FURTO POR ARREBATAMENTO", "JAQUEIRA", "RECIFE", -8.0380, -34.9040,
        "A vítima estava se exercitando na pista de cooper do parque e usava o celular na mão quando foi cercada por três "
        "jovens em bicicletas. Um dos elementos passou rapidamente e deu um puxão arrancando o aparelho iPhone 15 da mão "
        "da vítima de forma súbita, evadindo-se pedalando velozmente sem que a vítima conseguisse reagir."
    )

    # 6. Uso de Chapolin em Estacionamento de Shopping em Casa Forte
    add_bo(
        hoje - timedelta(days=5), "TARDE", "FURTO NO INTERIOR DE VEÍCULO", "CASA FORTE", "RECIFE", -8.0340, -34.9220,
        "A vítima estacionou sua caminhonete Toyota Hilux no estacionamento do centro comercial e acionou o controle remoto "
        "para travar as portas. Ao retornar, notou que o veículo não apresentava sinais de arrombamento, mas seu notebook "
        "e mochila haviam sido furtados do banco traseiro. Imagens de segurança mostraram um criminoso usando dispositivo "
        "eletrônico tipo 'chapolin' que bloqueou o sinal do alarme e impediu o travamento das portas."
    )

    # 7. Escalada de Muro em Residência em Parnamirim
    add_bo(
        hoje - timedelta(days=7), "MADRUGADA", "FURTO QUALIFICADO", "PARNAMIRIM", "RECIFE", -8.0370, -34.9120,
        "O proprietário da residência relatou que, durante a madrugada, um criminoso pulou o muro lateral da casa aproveitando "
        "um ponto cego da câmera de vigilância. O invasor subtraiu duas bicicletas de alta performance que estavam na garagem "
        "e ferramentas da área de serviço, escalando novamente o portão de grade para fugir."
    )

    # 8. Roubo em Semáforo com Quebra de Vidro no Derby
    add_bo(
        hoje - timedelta(days=9), "MANHÃ", "ROUBO A TRANSEUNTE", "DERBY", "RECIFE", -8.0560, -34.8990,
        "A vítima conduzia seu veículo pela avenida quando precisou parar no sinal vermelho do semáforo. Um indivíduo a pé "
        "aproximou-se rapidamente e, utilizando uma vela de ignição quebrada, estilhaçou o vidro da janela do passageiro, "
        "subtraindo a bolsa da vítima que estava sobre o banco e correndo em meio ao trânsito parado."
    )

    # 9. Golpe do PIX / Falso Sequestro na Boa Vista
    add_bo(
        hoje - timedelta(days=11), "TARDE", "ESTELIONATO / FRAUDE", "BOA VISTA", "RECIFE", -8.0590, -34.8880,
        "A vítima recebeu uma ligação telefônica de um número desconhecido onde uma voz feminina chorava ao fundo dizendo "
        "'mãe, me ajuda'. Em seguida, um homem assumiu a linha afirmando ter sequestrado a filha da vítima e exigindo uma "
        "transferência imediata via PIX no valor de R$ 3.000,00 para não matá-la. Desesperada, a vítima realizou a transferência "
        "para a chave PIX fornecida e só depois constatou que sua filha estava segura na escola e tratava-se de um golpe."
    )

    # 10. Roubo na Saída da Garagem no Espinheiro
    add_bo(
        hoje - timedelta(days=4), "NOITE", "ROUBO DE VEÍCULO", "ESPINHEIRO", "RECIFE", -8.0440, -34.8960,
        "A vítima chegava em sua residência e aguardava a abertura automática do portão da garagem quando foi surpreendida "
        "por três assaltantes armados de pistola que desceram de um veículo escuro. Renderam a vítima na calçada, exigiram as "
        "chaves do Jeep Compass, o celular e a carteira, fugindo com o veículo subtraído em direção à avenida principal."
    )

    # Cria DataFrame e exporta
    df = pd.DataFrame(registros)
    
    # Salva em Excel com formatação limpa
    df.to_excel(caminho_excel, index=False, engine="openpyxl")
    df.to_csv(caminho_csv, index=False, encoding="utf-8-sig", sep=";")
    
    print(f"✅ Base sintética gerada com sucesso:")
    print(f"   📁 Excel: {caminho_excel} ({len(df)} registros)")
    print(f"   📁 CSV:   {caminho_csv}")
    print(f"\n📊 Distribuição por Natureza:")
    print(df["NATUREZA"].value_counts())
    print(f"\n📍 Distribuição por Bairro:")
    print(df["BAIRRO"].value_counts())

if __name__ == "__main__":
    gerar_ocorrencias_sinteticas()
