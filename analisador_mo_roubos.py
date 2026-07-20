# -*- coding: utf-8 -*-
"""
Analisador Avançado de Modus Operandi (M.O.), Autoria e Padrões Criminalísticos - CVP
====================================================================================
Aplicação de Inteligência Policial de 2ª Geração para elucidação de roubos e furtos.
Utiliza taxonomia criminalística multi-dimensional profunda (importada de dicionarios como
`dicionario1.json` com mais de 90 categorias especializadas de M.O.) para transformar relatos
narrativos não-estruturados (Histórico policial) em matrizes relacionais de alta precisão.

Recursos:
  1. Carregamento dinâmico de taxonomia criminal (`dicionario1.json`).
  2. Mapeamento multi-rótulo em 8 Macro-Dimensões Investigativas:
     - Meio de Coação e Violência
     - Tática e Dinâmica da Abordagem
     - Concurso de Pessoas e Estrutura
     - Locomoção, Veículo e Fuga
     - Disfarce, Ocultação e Simulação
     - Cenário e Local do Crime
     - Perfil e Condição da Vítima
     - Bens e Alvos Subtraídos
  3. Motor de Conexão de Casos e Séries Criminais via similaridade de vetor taxonômico
     + identificação de vulgos/nomes próprios + placas de veículos e sinais fisionômicos.
  4. Geração de Planilha Enriquecida (`INTELIGENCIA_CVP_TAXONOMIA.xlsx`).
  5. Geração de Dashboard HTML Interativo (`painel_inteligencia_roubos_cvp.html`) com filtros
     cruzados por tags do dicionário.

Autor: Antigravity AI (Polícia Civil / Inteligência Investigativa)
Data: Julho/2026
"""

from __future__ import annotations

import os
import re
import sys
import ast
import json
from pathlib import Path
from typing import Dict, List, Any, Tuple, Optional, Set
from collections import Counter, defaultdict

try:
    import pandas as pd
except ImportError:
    print("❌ Erro: Biblioteca 'pandas' não encontrada. Instale com: pip install pandas openpyxl")
    sys.exit(1)

try:
    from extrair_tabela_powerbi import ExtratorTabelaPowerBI
except ImportError:
    ExtratorTabelaPowerBI = None


def _detectar_coluna_bo(df: pd.DataFrame) -> str:
    """
    Identifica a coluna que contem o numero do B.O. de forma robusta.
    Prioriza correspondencias especificas antes de recorrer a "id" como
    palavra isolada, evitando falsos positivos como MO_Peculiaridades_Fisicas.
    """
    for c in df.columns:
        if re.search(r"n[uú]mero", str(c), re.IGNORECASE):
            return c
    for c in df.columns:
        if re.search(r"\bb\.?o\.?\b", str(c), re.IGNORECASE):
            return c
    for c in df.columns:
        if re.search(r"\bid\b", str(c), re.IGNORECASE):
            return c
    return df.columns[0]


class TaxonomiaCriminalCVP:
    """
    Gerencia a taxonomia e o dicionário de Modus Operandi.
    Pode carregar o arquivo `dicionario1.json` (formato dict Python ou JSON puro)
    e agrupar as chaves em Macro-Dimensões estruturadas.
    """

    # Mapeamento das chaves do dicionário para Macro-Dimensões Analíticas
    MACRO_GRUPOS = {
        "Macro_Coacao_Violencia": [
            "arma_de_fogo", "arma_branca", "simulacro", "grave_ameaca", "violencia_fisica",
            "enforcamento", "golpe_na_cabeca", "restricao_liberdade", "vitima_rendida"
        ],
        "Macro_Tatica_Abordagem": [
            "surpresa", "emboscada", "abordagem_frontal", "abordagem_pelas_costas", "abordagem_lateral",
            "vitima_descuidada", "vitima_seguida", "planejamento_previo", "escolha_aleatoria", "atuacao_rapida",
            "durante_embarque", "durante_desembarque", "entrada_residencia", "saida_residencia", "invasao_residencia",
            "arrombamento", "escalada", "chave_falsa", "janela", "telhado", "portao", "porta_aberta"
        ],
        "Macro_Autoria_Concurso": [
            "em_dupla", "em_trio", "quadrilha"
        ],
        "Macro_Locomocao_Fuga": [
            "motocicleta", "bicicleta", "automovel", "caminhonete", "caminhao", "onibus", "taxi",
            "aplicativo_transporte", "a_pe", "fuga_a_pe", "fuga_moto", "fuga_carro", "fuga_sentido_desconhecido",
            "abandono_veiculo"
        ],
        "Macro_Disfarce_Ocultacao": [
            "capacete", "mascara", "disfarce", "uniforme_falso", "identificacao_falsa", "placa_oculta", "placa_anotada"
        ],
        "Macro_Cenario_Local": [
            "estabelecimento_comercial", "posto_combustivel", "farmacia", "joalheria", "banco", "residencia",
            "condominio", "via_publica", "ponto_onibus", "estacionamento", "shopping", "praia", "praca", "escola",
            "hospital", "caixa_eletronico"
        ],
        "Macro_Perfil_Vitima": [
            "vitima_sozinha", "casal", "idoso", "mulher", "crianca", "motorista", "pedestre", "ciclista",
            "entregador", "taxista", "motorista_app"
        ],
        "Macro_Alvo_Subtraido": [
            "subtracao_chaves", "subtracao_documentos", "subtracao_cartoes", "subtracao_dinheiro", "subtracao_joias",
            "subtracao_eletronicos", "subtracao_celulares", "subtracao_bolsas", "furto_bolso", "furto_bolsa",
            "furto_celular", "furto_veiculo", "furto_bicicleta", "furto_carga"
        ],
        "Macro_Outros_Apoio": [
            "uso_comunicacao", "uso_celular", "apoio_externo", "evasao_imediata", "reincidencia_local"
        ]
    }

    def __init__(self, caminho_dicionario: Optional[Path] = None):
        self.taxonomia: Dict[str, List[str]] = {}
        
        # Tenta carregar do arquivo passado ou busca 'dicionario1.json' na pasta local
        if not caminho_dicionario:
            caminho_dicionario = Path(__file__).parent / "dicionario1.json"

        if caminho_dicionario.exists():
            self._carregar_arquivo(caminho_dicionario)
        else:
            print(f"⚠️ Aviso: {caminho_dicionario} não encontrado. Usando dicionário padrão interno.")
            self._carregar_padrao()

        # Compila RegEx otimizado para cada termo (ignorando acertos e plural/singular onde aplicável)
        self.regex_compilado: Dict[str, List[re.Pattern]] = {}
        for categoria, termos in self.taxonomia.items():
            padroes = []
            for termo in termos:
                # Prepara termo para aceitar variações comuns no relato policial (ex: plural s?)
                termo_esc = re.escape(termo.strip())
                # Permite flexibilidade em espaços e plurais/femininos em palavras longas
                termo_esc = termo_esc.replace(r"\ ", r"\s+")
                # Cria regex com fronteira de palavra onde aplicável
                if len(termo.strip()) <= 3:
                    pat = re.compile(rf"\b{termo_esc}\b", re.IGNORECASE)
                else:
                    pat = re.compile(rf"\b{termo_esc}[s]?\b", re.IGNORECASE)
                padroes.append(pat)
            self.regex_compilado[categoria] = padroes

    def _carregar_arquivo(self, caminho: Path):
        for enc in ["utf-8-sig", "utf-8", "cp1252", "latin1"]:
            try:
                conteudo = caminho.read_text(encoding=enc).strip()
                break
            except Exception:
                continue
        else:
            print(f"⚠️ Erro ao ler {caminho.name} com os encodings testados. Carregando taxonomia padrão.", flush=True)
            self._carregar_padrao()
            return

        try:
            # 1. Tenta JSON puro
            if conteudo.startswith("{") and conteudo.endswith("}"):
                try:
                    self.taxonomia = json.loads(conteudo)
                    print(f"📖 Dicionário taxonômico carregado via JSON ({len(self.taxonomia)} categorias): {caminho.name}", flush=True)
                    return
                except json.JSONDecodeError:
                    pass

            # 2. Tenta extrair via exec (seguro para arquivo local do usuário contendo MODUS_OPERANDI = {...})
            local_dict = {}
            try:
                exec(conteudo, {}, local_dict)
                if "MODUS_OPERANDI" in local_dict and isinstance(local_dict["MODUS_OPERANDI"], dict):
                    self.taxonomia = local_dict["MODUS_OPERANDI"]
                    print(f"📖 Dicionário taxonômico policial carregado ({len(self.taxonomia)} categorias): {caminho.name}", flush=True)
                    return
            except Exception as e_exec:
                print(f"[Debug exec] Erro: {e_exec}", flush=True)

            # 3. Tenta literal_eval se houver chaves
            if "MODUS_OPERANDI" in conteudo or "{" in conteudo:
                idx_start = conteudo.find("{")
                idx_end = conteudo.rfind("}") + 1
                if idx_start != -1 and idx_end != -1:
                    dict_str = conteudo[idx_start:idx_end]
                    try:
                        self.taxonomia = ast.literal_eval(dict_str)
                        print(f"📖 Dicionário taxonômico carregado via AST ({len(self.taxonomia)} categorias): {caminho.name}", flush=True)
                        return
                    except Exception as e_ast:
                        print(f"[Debug AST] Erro: {e_ast}", flush=True)

            print(f"⚠️ Estrutura de dicionário não reconhecida em {caminho.name}. Usando padrão.", flush=True)
            self._carregar_padrao()
        except Exception as e:
            print(f"⚠️ Erro ao processar {caminho.name}: {e}. Carregando taxonomia padrão.", flush=True)
            self._carregar_padrao()

    def _carregar_padrao(self):
        # Fallback de segurança com os principais termos se o arquivo for removido
        self.taxonomia = {
            "arma_de_fogo": ["arma de fogo", "revólver", "revolver", "pistola", "rifle", "espingarda"],
            "arma_branca": ["faca", "facão", "canivete", "punhal", "arma branca"],
            "simulacro": ["simulacro", "arma de brinquedo", "arma falsa"],
            "grave_ameaca": ["grave ameaça", "ameaçou", "intimidou", "coagiu"],
            "violencia_fisica": ["agrediu", "espancou", "socos", "chutes", "violência física"],
            "em_dupla": ["dois indivíduos", "em dupla"],
            "em_trio": ["três indivíduos", "em trio"],
            "quadrilha": ["quadrilha", "grupo criminoso"],
            "motocicleta": ["motocicleta", "moto", "garupa"],
            "automovel": ["automóvel", "carro", "veículo"],
            "capacete": ["capacete"],
            "mascara": ["máscara", "encapuzado"],
            "subtracao_celulares": ["celulares", "subtraiu celular", "tomou o celular"],
            "subtracao_veiculo": ["subtraiu o veículo", "furto_veiculo"]
        }


class ExtratorTaxonomicoCVP:
    """
    Motor de Processamento de Linguagem Natural policial que aplica a taxonomia
    completa para extrair vetores multirótulo e identificar peculiaridades.
    """

    def __init__(self, taxonomia: TaxonomiaCriminalCVP):
        self.taxonomia = taxonomia

    def analisar_registro(self, row: pd.Series, reconhecedor_conceitos: Optional[ReconhecedorConceitosMO] = None) -> Dict[str, Any]:
        # Tenta extrair campos de texto narrativo
        historico = ""
        natureza = ""
        turno = ""
        for col in row.index:
            col_low = str(col).lower()
            val = str(row[col]) if pd.notna(row[col]) else ""
            if not val.strip():
                continue
            if "hist" in col_low or "relato" in col_low or "dinamica" in col_low:
                historico = val
            elif "natur" in col_low:
                natureza = val
            elif "turno" in col_low:
                turno = val

        if not historico:
            # Pega a célula contendo o maior texto da linha
            max_l = 0
            for val in row.values:
                if pd.notna(val) and isinstance(val, str) and len(val) > max_l:
                    max_l = len(val)
                    historico = val

        texto_completo = f"{natureza} {historico}".strip()

        # 1. Extração de todas as categorias ativadas na taxonomia
        categorias_ativadas: Set[str] = set()
        termos_encontrados_por_categoria: Dict[str, List[str]] = defaultdict(list)

        for cat, padroes in self.taxonomia.regex_compilado.items():
            for pat in padroes:
                matches = pat.findall(texto_completo)
                if matches:
                    # Desambiguação de 'automovel' quando o termo encontrado for apenas 'veículo' genérico
                    if cat == "automovel":
                        termos = [m[0].lower() if isinstance(m, tuple) else m.lower() for m in matches]
                        # Se achou apenas a palavra 'veículo' e no texto há indicação de moto/duas rodas sem menção a carro
                        if all("ve[ií]culo" in t or "veiculo" in t for t in termos):
                            if re.search(r"\b(ve[ií]culo\s+moto|ve[ií]culo\s+duas\s+rodas|ve[ií]culo\s+pop|ve[ií]culo\s+biz|ve[ií]culo\s+cg|ve[ií]culo\s+bros)\b", texto_completo, re.IGNORECASE) and not re.search(r"\b(carro|autom[oó]vel|caminhonete|quatro\s+rodas|gol|uno|palio|hb20)\b", texto_completo, re.IGNORECASE):
                                continue

                    categorias_ativadas.add(cat)
                    # Adiciona termos casados limpos
                    for m in set(matches):
                        if isinstance(m, tuple):
                            m = m[0]
                        termos_encontrados_por_categoria[cat].append(m.lower())

        # Identifica solitário se não houver concurso detectado
        if not any(c in categorias_ativadas for c in ["em_dupla", "em_trio", "quadrilha"]):
            if re.search(r"\b(0?1|um|solit[aá]rio|sozinho)\s+(indiv[ií]duo|elemento|autor|homem|suspeito)\b", texto_completo, re.IGNORECASE):
                categorias_ativadas.add("solitario")
            elif re.search(r"\b(o\s+indiv[ií]duo|o\s+elemento|o\s+autor|o\s+assaltante|um\s+homem)\b", texto_completo, re.IGNORECASE):
                categorias_ativadas.add("solitario")

        # 2. Mapeamento para as Macro-Dimensões
        macro_resultados: Dict[str, str] = {}
        for macro_nome, cats_macro in self.taxonomia.MACRO_GRUPOS.items():
            ativadas_neste_macro = [c for c in cats_macro if c in categorias_ativadas]
            if ativadas_neste_macro:
                macro_resultados[macro_nome] = " + ".join(sorted(ativadas_neste_macro))
            else:
                macro_resultados[macro_nome] = "NÃO IDENTIFICADO"

        # 3. Extração Fisionômica e Peculiaridades Específicas (Sinais distintivos)
        peculiaridades = []
        # Tatuagens e locais do corpo
        tattoos = re.findall(r"\b(tatuag(em|ens)|tatuado|desenho)\s+[^,.]{3,35}", texto_completo, re.IGNORECASE)
        if tattoos:
            for t in tattoos:
                peculiaridades.append(t[0] if isinstance(t, tuple) else t)
        
        # Mochilas e Bag de Delivery
        bags = re.findall(r"\b(mochila|bag|caixa\s+t[eé]rmica|ifood|rappi|entregador)\s+[^,.]{3,30}", texto_completo, re.IGNORECASE)
        if bags:
            for b in bags:
                peculiaridades.append(b[0] if isinstance(b, tuple) else b)

        # Cores e tipos de capacetes ou vestimentas marcantes
        capacetes = re.findall(r"\bcapacete[s]?\s+([a-zà-ú]{3,15})\b", texto_completo, re.IGNORECASE)
        if capacetes:
            for c in set(capacetes):
                peculiaridades.append(f"Capacete {c.title()}")

        # Vulgos ou nomes citados
        vulgos = re.findall(r"\b(vulgo|conhecido\s+por|chamado\s+de|apelido|alcunha)\s+([A-ZÀ-Úa-zà-ú0-9\s-]{3,20})\b", texto_completo, re.IGNORECASE)
        vulgo_str = ", ".join([v[1].strip().title() for v in vulgos]) if vulgos else ""

        # Placas citadas
        placas = re.findall(r"\b([A-Z]{3}[\s-]?\d[A-Z0-9]\d{2})\b", texto_completo.upper())
        placa_str = ", ".join(set(placas)) if placas else ""

        # Vetor completo delimitado por pipe
        vetor_str = " | ".join(sorted(list(categorias_ativadas))) if categorias_ativadas else "sem_tags_dicionario"

        padrao_mo, desc_mo = ("Padrão Não Específico", "Descrição não disponível")
        if reconhecedor_conceitos:
            padrao_mo, desc_mo = reconhecedor_conceitos.identificar_padroes(texto_completo, categorias_ativadas)

        res = {
            "MO_Padrão_Operacional": padrao_mo,
            "MO_Descrição_Doutrinária": desc_mo,
            "MO_Vetor_Completo": vetor_str,
            "MO_Total_Tags_Ativadas": len(categorias_ativadas),
            "MO_Peculiaridades_Fisicas": " | ".join(set(peculiaridades)) if peculiaridades else "Sem sinais marcantes descritos",
            "MO_Vulgos_Nomes_Citados": vulgo_str,
            "MO_Placas_Citadas": placa_str,
            "Texto_Historico_Resumo": (historico[:350] + "...") if len(historico) > 350 else historico
        }
        res.update(macro_resultados)
        return res


class ReconhecedorConceitosMO:
    """
    Reconhecedor Doutrinário de Padrões e Modalities Criminais.
    Carrega o arquivo `modus_operandi_descricoes.py` e cruza com a narrativa do histórico
    e com os rótulos taxonômicos ativados para classificar o Padrão Operacional exato
    e fornecer a descrição doutrinária correspondente.
    """
    def __init__(self, caminho_descricoes: Optional[Path] = None):
        self.descricoes: List[Dict[str, str]] = []
        if not caminho_descricoes:
            caminho_descricoes = Path(__file__).parent / "modus_operandi_descricoes.py"
        
        if caminho_descricoes.exists():
            for enc in ["utf-8-sig", "utf-8", "cp1252", "latin1"]:
                try:
                    local_dict = {}
                    exec(caminho_descricoes.read_text(encoding=enc), {}, local_dict)
                    if "modus_operandi_descricoes" in local_dict:
                        self.descricoes = local_dict["modus_operandi_descricoes"]
                        print(f"📖 Dicionário de Padrões Operacionais carregado ({len(self.descricoes)} modalidades): {caminho_descricoes.name}", flush=True)
                        break
                except Exception:
                    continue
            else:
                print(f"⚠️ Erro ao carregar {caminho_descricoes.name}. Padrões operacionais desativados.", flush=True)
        
        self.mapa_desc = {d["mo"].lower().strip(): d["descricao"] for d in self.descricoes}
        
    def identificar_padroes(self, texto_historico: str, categorias_ativadas: Set[str]) -> Tuple[str, str]:
        if not self.descricoes:
            return ("Padrão Não Catalogado", "Descrição indisponível no manual doutrinário")
            
        txt_low = texto_historico.lower()
        padroes_achados = []
        
        # 1. Via Pública / Pedestres
        if "arrast" in txt_low or ("via_publica" in categorias_ativadas and ("quadrilha" in categorias_ativadas or "em_trio" in categorias_ativadas) and ("várias vítimas" in txt_low or "diversas vítimas" in txt_low)):
            padroes_achados.append("arrastao em via publica")
        if "saidinha" in txt_low or (("banco" in categorias_ativadas or "caixa_eletronico" in categorias_ativadas or "agência" in txt_low or "saque" in txt_low or "sacar" in txt_low) and ("saía" in txt_low or "saindo" in txt_low or "via_publica" in categorias_ativadas)):
            padroes_achados.append("saidinha de banco")
        if "garupa" in txt_low or ("motocicleta" in categorias_ativadas and ("em_dupla" in categorias_ativadas or "dois indivíduos" in txt_low) and ("desceu" in txt_low or "carona" in txt_low or "garupa" in txt_low)):
            padroes_achados.append("roubo com garupa")
        elif "motocicleta" in categorias_ativadas and "via_publica" in categorias_ativadas:
            # Só marca como roubo com uso de motocicleta se os autores chegaram/fugiram de moto ou em dupla/trio,
            # ou se não for apenas o roubo/furto da motocicleta da vítima sem indicação do veículo dos autores.
            if re.search(r"\b(autor|indiv[ií]duo|suspeito|elemento|assaltante|homem|dupla|trio|chegaram|desceram|fugiram)[^.]{0,60}(moto|motocicleta|biz|bros|cg|fan|garupa)\b", txt_low) or "em_dupla" in categorias_ativadas or "em_trio" in categorias_ativadas:
                padroes_achados.append("roubo com uso de motocicleta")
        if "arrebat" in txt_low or "puxou" in txt_low or "arrancou" in txt_low or "tomou da mão" in txt_low:
            if "celular" in txt_low or "subtracao_celulares" in categorias_ativadas:
                padroes_achados.append("puxao de celular")
            else:
                padroes_achados.append("furto por arrebatamento")
        if "sem[aá]foro" in txt_low or "sinal vermelho" in txt_low or "parado no sinal" in txt_low or "trânsito parado" in txt_low:
            padroes_achados.append("roubo em semaforo")
            
        # Diferenciação prioritária: Vítima Entregador de Delivery vs Falso Entregador (autor disfarçado)
        if re.search(r"\b(v[ií]tima[^.]{0,100}(entreg|lanche|bag|mochila|ifood|rappi|motoboy)|(trabalhav|fazia|realizav|durante)[^.]{0,80}(entreg|lanche)|roubo\s+a\s+entregador|assalto\s+a\s+entregador|latroc[ií]nio[^.]{0,80}entregador|entregador[^.]{0,60}(v[ií]tima|foi\s+abordado|foi\s+atingido|executado|roubado))\b", txt_low):
            padroes_achados.append("roubo a entregador de aplicativo / delivery")
        elif "bag" in txt_low or "ifood" in txt_low or "rappi" in txt_low or "mochila de entrega" in txt_low or "entregador" in categorias_ativadas:
            if "falso" in txt_low or "arma" in txt_low or "roubo" in txt_low or "assalto" in txt_low or "arma_de_fogo" in categorias_ativadas:
                padroes_achados.append("falso entregador de aplicativo")
                
        if "simul" in txt_low or "mão na cintura" in txt_low or "simulacro" in categorias_ativadas:
            padroes_achados.append("simulacao de porte de arma")
        if "distra" in txt_low or "distração" in txt_low or "conversa" in txt_low or "esbarrou" in txt_low or "trombada" in txt_low:
            padroes_achados.append("furto mediante distracao")
        if "bicicleta" in categorias_ativadas and ("em_dupla" in categorias_ativadas or "em_trio" in categorias_ativadas or "quadrilha" in categorias_ativadas or "grupo" in txt_low):
            padroes_achados.append("gangue da bicicleta")
        if "sequestro" in txt_low or "cativeiro" in txt_low or "retenção" in txt_low or "cárcere" in txt_low or "restricao_liberdade" in categorias_ativadas:
            if "pix" in txt_low or "transfer" in txt_low or "cart" in txt_low or "subtracao_cartoes" in categorias_ativadas:
                padroes_achados.append("sequestro relampago")
        if "mata-leão" in txt_low or "mata leão" in txt_low or "estrangul" in txt_low or "gravata" in txt_low or "enforcamento" in categorias_ativadas:
            padroes_achados.append("mata-leao")

        # 2. Veículos e Trânsito
        if "chapolin" in txt_low or "bloqueador de alarme" in txt_low or "não travou" in txt_low:
            padroes_achados.append("uso de chapolin")
        if "quebr" in txt_low and ("vidro" in txt_low or "janela" in txt_low):
            padroes_achados.append("quebra de vidro")
        if "estepe" in txt_low:
            padroes_achados.append("furto de estepe")
        if "catalisador" in txt_low:
            padroes_achados.append("furto de catalisador")
        if "chave mixa" in txt_low or "chave falsa" in categorias_ativadas:
            padroes_achados.append("uso de chave mixa")
        if ("saída" in txt_low or "saindo" in txt_low or "entrando" in txt_low or "chegando" in txt_low) and ("garagem" in txt_low or "portão" in txt_low):
            padroes_achados.append("roubo na saida da garagem")
        if re.search(r"\b(uber|99\s*pop|99\s*app|app\s*99|99\s*t[aá]xi|indrive|in\s*drive|motorista\s+de\s+aplicativo|motorista\s+de\s+app|corrida\s+de\s+app|aplicativo\s+de\s+transporte|motorista_app)\b", txt_low) or "motorista_app" in categorias_ativadas:
            if "passageiro" in txt_low or "solicitou corrida" in txt_low or "falso passageiro" in txt_low:
                padroes_achados.append("falso passageiro de aplicativo")
            elif "roubo a entregador de aplicativo / delivery" not in padroes_achados:
                padroes_achados.append("roubo a motorista de aplicativo")

        # 3. Residências e Condomínios
        if "pulou o muro" in txt_low or "escalou" in txt_low or "escalada" in categorias_ativadas:
            padroes_achados.append("escalada de muro")
        if "arromb" in txt_low and ("casa" in txt_low or "residência" in txt_low or "porta" in txt_low):
            padroes_achados.append("arrombamento")
        if "condomínio" in txt_low or "condominio" in categorias_ativadas:
            if "atrás de morador" in txt_low or "aproveitou o portão" in txt_low or "tailgating" in txt_low:
                padroes_achados.append("tailgating")
            elif "entrada" in txt_low or "entrou junto" in txt_low:
                padroes_achados.append("aproveitamento de entrada de morador")
        if "falso policial" in txt_low or "uniforme falso" in categorias_ativadas:
            padroes_achados.append("falso policial")
        if "pescou" in txt_low or "gancho" in txt_low or "vara" in txt_low or "pela janela" in txt_low:
            padroes_achados.append("pescador de chaves")

        # 4. Comércio, Bancos e Cibernético
        if "explos" in txt_low or "dinamite" in txt_low or "caixa eletrônico" in txt_low or "caixa_eletronico" in categorias_ativadas:
            if "explos" in txt_low:
                padroes_achados.append("explosao de caixa eletronico")
        if "maçarico" in txt_low or "macarico" in txt_low:
            padroes_achados.append("furto com uso de macarico")
        if "prateleira" in txt_low or "escondeu nas roupas" in txt_low or "shoplifting" in txt_low:
            padroes_achados.append("shoplifting")
        if ("subtracao_celulares" in categorias_ativadas or "celular" in txt_low) and ("conta bancária" in txt_low or "aplicativo do banco" in txt_low or "transfer" in txt_low or "pix" in txt_low):
            padroes_achados.append("roubo de celular para invasao bancaria")
        if "pix" in txt_low and ("golpe" in txt_low or "transferiu" in txt_low):
            padroes_achados.append("golpe do pix")
        if "whatsapp" in txt_low and ("clon" in txt_low or "código" in txt_low):
            padroes_achados.append("clonagem de whatsapp")

        # Busca textual direta de cada título de M.O. se ainda não achou ou para enriquecer
        for mo_item in self.descricoes:
            mo_nome = mo_item["mo"].lower().strip()
            if mo_nome in txt_low and mo_nome not in padroes_achados:
                padroes_achados.append(mo_nome)

        # Se depois de tudo ainda estiver vazio, enquadramento por macro-categoria principal
        if not padroes_achados:
            if "arma_de_fogo" in categorias_ativadas:
                padroes_achados.append("abordagem com arma de fogo")
            elif "arma_branca" in categorias_ativadas:
                padroes_achados.append("abordagem com arma branca")
            elif "invasao_residencia" in categorias_ativadas or "residencia" in categorias_ativadas:
                padroes_achados.append("invasao de domicilio")
            elif "estabelecimento_comercial" in categorias_ativadas:
                padroes_achados.append("furto de mercadoria")
            else:
                return ("Padrão Não Específico", "Ocorrência sem especificidade operacional suficiente para classificação no manual doutrinário.")

        titulos = " + ".join([p.upper() for p in set(padroes_achados)])
        descricoes = " || ".join([f"[{p.upper()}]: {self.mapa_desc.get(p, 'Descrição não catalogada no manual.')}" for p in set(padroes_achados)])
        return (titulos, descricoes)


class DetectorSeriesTaxonomicas:
    """
    Motor de Correlação Criminal de Alta Precisão.
    Cruza vetores taxonômicos, território, coerência temporal e sinais distintivos
    (placas, vulgos, peculiaridades físicas) para identificar Séries Criminais de
    mesma autoria, atribuindo a cada série um Índice de Confiança fundamentado em
    evidência objetiva — não apenas em coincidência de categoria.
    """

    # Sem evidência forte (placa/vulgo compartilhados), um intervalo maior que este
    # número de dias entre duas ocorrências consecutivas quebra a série em blocos
    # cronologicamente coesos, evitando correlacionar casos distantes no tempo.
    JANELA_MAX_DIAS = 120

    # Índice de confiança mínimo (0-100) para uma série ser reportada. Eleva a régua
    # de assertividade do motor, descartando correlações fracas.
    CONFIANCA_MINIMA = 25

    @staticmethod
    def _parse_data(valor):
        if not valor or valor == "N/A":
            return pd.NaT
        return pd.to_datetime(valor, format="%Y-%m-%d", errors="coerce")

    @classmethod
    def _subdividir_por_coerencia_temporal(cls, bos: List[Dict[str, Any]]) -> List[List[Dict[str, Any]]]:
        """
        Divide um cluster taxonômico/territorial em blocos cronologicamente coesos.
        Um novo bloco é iniciado quando o intervalo entre ocorrências consecutivas
        excede JANELA_MAX_DIAS e não há placa ou vulgo em comum unindo os casos.
        """
        com_data = [b for b in bos if pd.notna(cls._parse_data(b["data"]))]
        ids_com_data = {id(b) for b in com_data}
        sem_data = [b for b in bos if id(b) not in ids_com_data]

        if len(com_data) < 2:
            return [bos]

        com_data.sort(key=lambda b: cls._parse_data(b["data"]))
        blocos = [[com_data[0]]]

        for anterior, atual in zip(com_data, com_data[1:]):
            gap = (cls._parse_data(atual["data"]) - cls._parse_data(anterior["data"])).days
            placa_comum = bool(anterior["placas"]) and bool(atual["placas"]) and \
                set(p.strip() for p in anterior["placas"].split(",")) & set(p.strip() for p in atual["placas"].split(","))
            vulgo_comum = bool(anterior["vulgos"]) and bool(atual["vulgos"]) and \
                set(v.strip() for v in anterior["vulgos"].split(",")) & set(v.strip() for v in atual["vulgos"].split(","))

            if gap > cls.JANELA_MAX_DIAS and not (placa_comum or vulgo_comum):
                blocos.append([atual])
            else:
                blocos[-1].append(atual)

        # Ocorrências sem data confiável não podem embasar corte temporal; são anexadas
        # ao maior bloco para não se perderem, mas não contam a favor da concentração temporal.
        if sem_data:
            maior_bloco = max(blocos, key=len)
            maior_bloco.extend(sem_data)

        return blocos

    @staticmethod
    def _avaliar_confianca(coacao: str, autoria: str, locomocao: str, bos: List[Dict[str, Any]]) -> Dict[str, Any]:
        """
        Pontua de 0 a 100 a solidez investigativa da série, combinando:
        especificidade do M.O. (quanto mais sub-vetores convergem, mais raro é o acaso),
        evidência dura recorrente (placas/vulgos) e concentração temporal dos fatos.
        """
        pontos = 0
        motivos: List[str] = []

        especificidade = sum(
            len(v.split(" + ")) for v in (coacao, autoria, locomocao) if v != "NÃO IDENTIFICADO"
        )
        pts_especificidade = min(especificidade * 5, 25)
        pontos += pts_especificidade
        if especificidade >= 4:
            motivos.append("M.O. com múltiplos vetores taxonômicos convergentes")

        placas_serie = set(p.strip() for b in bos if b["placas"] for p in b["placas"].split(",") if p.strip())
        vulgos_serie = set(v.strip() for b in bos if b["vulgos"] for v in b["vulgos"].split(",") if v.strip())

        if placas_serie:
            pontos += 30
            motivos.append(f"placa(s) veicular(es) recorrente(s) na série: {', '.join(list(placas_serie)[:3])}")
        if vulgos_serie:
            pontos += 25
            motivos.append(f"vulgo/apelido recorrente citado: {', '.join(list(vulgos_serie)[:3])}")

        datas = sorted(d for d in (DetectorSeriesTaxonomicas._parse_data(b["data"]) for b in bos) if pd.notna(d))
        if len(datas) >= 2:
            amplitude = (datas[-1] - datas[0]).days
            if amplitude <= 30:
                pontos += 20
                motivos.append(f"forte concentração temporal ({amplitude} dias entre 1º e último fato)")
            elif amplitude <= DetectorSeriesTaxonomicas.JANELA_MAX_DIAS:
                pontos += 10
                motivos.append(f"concentração temporal moderada ({amplitude} dias)")
            else:
                motivos.append(f"dispersão temporal de {amplitude} dias — recomenda-se confirmação adicional")

        pontos += min(len(bos) * 2, 15)
        pontos = max(0, min(int(round(pontos)), 100))

        if pontos >= 65:
            nivel = "ALTA"
        elif pontos >= 40:
            nivel = "MÉDIA"
        else:
            nivel = "BAIXA"

        return {"score": pontos, "nivel": nivel, "motivos": motivos}

    @classmethod
    def detectar(cls, df: pd.DataFrame, min_bos: int = 3) -> List[Dict[str, Any]]:
        col_bairro = next((c for c in df.columns if "bairro" in str(c).lower()), None)
        col_municipio = next((c for c in df.columns if "munic" in str(c).lower() or "cidade" in str(c).lower()), None)
        col_turno = next((c for c in df.columns if "turno" in str(c).lower()), None)
        col_bo = _detectar_coluna_bo(df)
        col_data = next((c for c in df.columns if "data" in str(c).lower() and "fato" in str(c).lower()), None)

        # Agrupamentos estratégicos baseados em:
        # (Macro_Coacao_Violencia + Macro_Autoria_Concurso + Macro_Locomocao_Fuga + Bairro + Município)
        # O Município entra na chave porque nomes de bairro se repetem entre cidades
        # diferentes (praticamente toda cidade tem um "Centro") — sem essa distinção,
        # o motor juntaria ocorrências de municípios distintos numa única série falsa.
        clusters = defaultdict(list)

        for idx, row in df.iterrows():
            coacao = row.get("Macro_Coacao_Violencia", "NÃO IDENTIFICADO")
            autoria = row.get("Macro_Autoria_Concurso", "NÃO IDENTIFICADO")
            if autoria == "NÃO IDENTIFICADO" and "solitario" in str(row.get("MO_Vetor_Completo", "")):
                autoria = "solitario"
            locomocao = row.get("Macro_Locomocao_Fuga", "NÃO IDENTIFICADO")
            bairro = str(row[col_bairro]).strip().upper() if col_bairro and pd.notna(row[col_bairro]) else "BAIRRO NÃO INFORMADO"
            municipio = str(row[col_municipio]).strip().upper() if col_municipio and pd.notna(row[col_municipio]) else "MUNICÍPIO NÃO INFORMADO"
            turno = str(row[col_turno]).strip().upper() if col_turno and pd.notna(row[col_turno]) else "TURNO NÃO INFORMADO"
            bo_num = str(row[col_bo]).strip() if pd.notna(row[col_bo]) else f"BO_{idx}"
            data_str = str(row[col_data])[:10] if col_data and pd.notna(row[col_data]) else "N/A"

            # Exige ao menos 2 das 3 dimensões nucleares identificadas para entrar no
            # agrupamento — evita séries "fantasma" sustentadas por um único critério vago.
            dims_identificadas = sum(1 for v in (coacao, autoria, locomocao) if v != "NÃO IDENTIFICADO")
            if dims_identificadas < 2:
                continue

            chave = (coacao, autoria, locomocao, bairro, municipio)
            clusters[chave].append({
                "bo": bo_num,
                "data": data_str,
                "bairro": bairro,
                "municipio": municipio,
                "turno": turno,
                "coacao": coacao,
                "autores": autoria,
                "locomocao": locomocao,
                "disfarce": row.get("Macro_Disfarce_Ocultacao", "NÃO IDENTIFICADO"),
                "alvo": row.get("Macro_Alvo_Subtraido", "NÃO IDENTIFICADO"),
                "peculiaridades": row.get("MO_Peculiaridades_Fisicas", ""),
                "vulgos": row.get("MO_Vulgos_Nomes_Citados", ""),
                "placas": row.get("MO_Placas_Citadas", ""),
                "historico": row.get("Texto_Historico_Resumo", ""),
                "vetor": row.get("MO_Vetor_Completo", "")
            })

        candidatas = []

        for chave, bos in clusters.items():
            if len(bos) < min_bos:
                continue
            coacao, autoria, locomocao, bairro, municipio = chave

            # Coerência temporal: quebra o cluster em blocos cronologicamente plausíveis
            for bloco in cls._subdividir_por_coerencia_temporal(bos):
                if len(bloco) < min_bos:
                    continue

                avaliacao = cls._avaliar_confianca(coacao, autoria, locomocao, bloco)
                if avaliacao["score"] < cls.CONFIANCA_MINIMA:
                    continue

                placas_serie = set(p.strip() for b in bloco if b["placas"] for p in b["placas"].split(",") if p.strip())
                vulgos_serie = set(v.strip() for b in bloco if b["vulgos"] for v in b["vulgos"].split(",") if v.strip())
                pecul_serie = [b["peculiaridades"] for b in bloco if b["peculiaridades"] and "Sem sinais" not in b["peculiaridades"]]

                candidatas.append({
                    "chave": chave,
                    "bairro_foco": bairro,
                    "municipio_foco": municipio,
                    "coacao_mo": coacao,
                    "autoria_mo": autoria,
                    "locomocao_mo": locomocao,
                    "total_ocorrencias": len(bloco),
                    "confianca_score": avaliacao["score"],
                    "confianca_nivel": avaliacao["nivel"],
                    "confianca_motivos": avaliacao["motivos"],
                    "placas_conectadas": ", ".join(sorted(placas_serie)) if placas_serie else "Nenhuma placa anotada na série",
                    "vulgos_citados": ", ".join(sorted(vulgos_serie)) if vulgos_serie else "Nenhum vulgo citado",
                    "sinais_fisionomicos_notados": " | ".join(pecul_serie[:4]) if pecul_serie else "Ver relatos individuais",
                    "lista_bos": sorted(bloco, key=lambda b: b["data"])
                })

        # Ordena por confiança (evidência) e, em seguida, por volume de ocorrências —
        # as séries mais assertivas aparecem primeiro no relatório.
        candidatas.sort(key=lambda s: (s["confianca_score"], s["total_ocorrencias"]), reverse=True)

        series_identificadas = []
        for i, c in enumerate(candidatas, start=1):
            local = c['bairro_foco']
            if c['municipio_foco'] != "MUNICÍPIO NÃO INFORMADO":
                local = f"{c['bairro_foco']} / {c['municipio_foco']}"
            titulo = (
                f"SÉRIE #{i:02d} [{c['total_ocorrencias']} BOs · Confiança {c['confianca_nivel']} ({c['confianca_score']}/100)]: "
                f"{c['autoria_mo'].upper()} em {c['locomocao_mo'].upper()} com {c['coacao_mo'].upper()} -> {local}"
            )
            c["id"] = i
            c["titulo"] = titulo
            del c["chave"]
            series_identificadas.append(c)

        return series_identificadas


def gerar_painel_html(df: pd.DataFrame, series: List[Dict[str, Any]], taxonomia: TaxonomiaCriminalCVP, caminho_saida: Path, reconhecedor: Optional[ReconhecedorConceitosMO] = None):
    """
    Gera o novo Painel Interativo HTML com filtro cruzado por tags taxonômicas e doutrina M.O.
    """
    total_casos = len(df)
    
    # Contagens por Macro Dimensão
    def conta_macro(col):
        cont = Counter()
        for val in df[col].dropna():
            if val != "NÃO IDENTIFICADO" and val != "Padrão Não Específico" and val != "Padrão Não Catalogado":
                for item in str(val).split(" + "):
                    cont[item.strip()] += 1
        return dict(cont.most_common(12))

    coacao_counts = conta_macro("Macro_Coacao_Violencia")
    locomocao_counts = conta_macro("Macro_Locomocao_Fuga")
    autoria_counts = conta_macro("Macro_Autoria_Concurso")
    alvo_counts = conta_macro("Macro_Alvo_Subtraido")
    disfarce_counts = conta_macro("Macro_Disfarce_Ocultacao")
    padrao_counts = conta_macro("MO_Padrão_Operacional") if "MO_Padrão_Operacional" in df.columns else {}

    # Contagem completa (sem corte de top-12) de cada modalidade doutrinária, usada
    # para popular o filtro do mapa com o catálogo inteiro em vez de só as mais comuns.
    padrao_counts_full = Counter()
    if "MO_Padrão_Operacional" in df.columns:
        for val in df["MO_Padrão_Operacional"].dropna():
            if val not in ("NÃO IDENTIFICADO", "Padrão Não Específico", "Padrão Não Catalogado"):
                for item in str(val).split(" + "):
                    padrao_counts_full[item.strip()] += 1

    descricoes_lista = reconhecedor.descricoes if reconhecedor else []
    descricoes_json = json.dumps(descricoes_lista, ensure_ascii=False)

    # Agrupa o catálogo doutrinário completo por categoria (ordem de primeira aparição,
    # que segue a organização temática do manual) para alimentar o filtro do mapa e a
    # enciclopédia com optgroups/seções, em vez de uma lista solta.
    categorias_ordenadas: List[str] = []
    catalogo_por_categoria: Dict[str, List[Dict[str, str]]] = {}
    for item in descricoes_lista:
        cat = item.get("categoria", "OUTROS E ESPECÍFICOS")
        if cat not in catalogo_por_categoria:
            catalogo_por_categoria[cat] = []
            categorias_ordenadas.append(cat)
        catalogo_por_categoria[cat].append(item)

    opcoes_padrao_agrupadas = []
    for cat in categorias_ordenadas:
        itens_ordenados = sorted(catalogo_por_categoria[cat], key=lambda d: d["mo"])
        opts = []
        for item in itens_ordenados:
            valor = item["mo"].upper()
            qtd = padrao_counts_full.get(valor, 0)
            rotulo = f'{item["mo"].upper()} ({qtd} ocorrência{"s" if qtd != 1 else ""})'
            opts.append(f'<option value="{valor}">{rotulo}</option>')
        opcoes_padrao_agrupadas.append(f'<optgroup label="{cat}">' + "".join(opts) + "</optgroup>")
    opcoes_padrao_html = "".join(opcoes_padrao_agrupadas)

    col_bairro = next((c for c in df.columns if "bairro" in str(c).lower()), None)
    col_municipio = next((c for c in df.columns if "munic" in str(c).lower() or "cidade" in str(c).lower()), None)
    if col_bairro and col_municipio:
        # Combina bairro + município antes de contar para não juntar bairros homônimos
        # de cidades diferentes (ex: "Centro" existe em praticamente todo município).
        rotulo_local = (
            df[col_bairro].fillna("BAIRRO NÃO INFORMADO").astype(str).str.strip().str.upper()
            + " / "
            + df[col_municipio].fillna("MUNICÍPIO NÃO INFORMADO").astype(str).str.strip().str.upper()
        )
        top_bairros = rotulo_local.value_counts().head(10).to_dict()
    elif col_bairro:
        top_bairros = df[col_bairro].value_counts().head(10).to_dict()
    else:
        top_bairros = {}

    # JSON para JS
    series_json = json.dumps(series, ensure_ascii=False)
    
    col_bo = _detectar_coluna_bo(df)
    col_data = next((c for c in df.columns if "data" in str(c).lower() and "fato" in str(c).lower()), None)
    col_lat = next((c for c in df.columns if "lat" in str(c).lower()), None)
    col_lon = next((c for c in df.columns if "lon" in str(c).lower() or "long" in str(c).lower()), None)

    geo_list = []
    for idx, row in df.iterrows():
        if col_lat and col_lon and pd.notna(row[col_lat]) and pd.notna(row[col_lon]):
            try:
                lat = float(row[col_lat])
                lon = float(row[col_lon])
                # Validação territorial básica (~ -35 a 10, ~ -75 a -30)
                if -35 <= lat <= 10 and -75 <= lon <= -30:
                    bo_num = str(row[col_bo]) if pd.notna(row[col_bo]) else f"#{idx}"
                    geo_list.append({
                        "bo": bo_num,
                        "lat": lat,
                        "lon": lon,
                        "data": str(row[col_data])[:10] if col_data and pd.notna(row[col_data]) else "N/A",
                        "bairro": str(row[col_bairro]) if col_bairro and pd.notna(row[col_bairro]) else "N/A",
                        "municipio": str(row[col_municipio]) if col_municipio and pd.notna(row[col_municipio]) else "N/A",
                        "coacao": str(row.get("Macro_Coacao_Violencia", "-")),
                        "locomocao": str(row.get("Macro_Locomocao_Fuga", "-")),
                        "autoria": str(row.get("Macro_Autoria_Concurso", "-")),
                        "padrao": str(row.get("MO_Padrão_Operacional", "-")),
                        "padrao_desc": str(row.get("MO_Descrição_Doutrinária", "")),
                        "placas": str(row.get("MO_Placas_Citadas", "")),
                        "vulgos": str(row.get("MO_Vulgos_Nomes_Citados", "")),
                        "peculiaridades": str(row.get("MO_Peculiaridades_Fisicas", "")),
                        "vetor": str(row.get("MO_Vetor_Completo", "")),
                        "historico": str(row.get("Texto_Historico_Resumo", ""))
                    })
            except (ValueError, TypeError):
                continue
    geo_json = json.dumps(geo_list, ensure_ascii=False)

    tabela_amostra = []
    for idx, row in df.iterrows():
        bo_num = str(row[col_bo]) if pd.notna(row[col_bo]) else f"#{idx}"
        tabela_amostra.append({
            "bo": bo_num,
            "data": str(row[col_data])[:10] if col_data and pd.notna(row[col_data]) else "N/A",
            "bairro": str(row[col_bairro]) if col_bairro and pd.notna(row[col_bairro]) else "N/A",
            "municipio": str(row[col_municipio]) if col_municipio and pd.notna(row[col_municipio]) else "N/A",
            "coacao": str(row.get("Macro_Coacao_Violencia", "-")),
            "autoria": str(row.get("Macro_Autoria_Concurso", "-")),
            "locomocao": str(row.get("Macro_Locomocao_Fuga", "-")),
            "disfarce": str(row.get("Macro_Disfarce_Ocultacao", "-")),
            "alvo": str(row.get("Macro_Alvo_Subtraido", "-")),
            "padrao": str(row.get("MO_Padrão_Operacional", "-")),
            "padrao_desc": str(row.get("MO_Descrição_Doutrinária", "")),
            "peculiaridades": str(row.get("MO_Peculiaridades_Fisicas", "")),
            "vulgos": str(row.get("MO_Vulgos_Nomes_Citados", "")),
            "placas": str(row.get("MO_Placas_Citadas", "")),
            "vetor": str(row.get("MO_Vetor_Completo", "")),
            "historico": str(row.get("Texto_Historico_Resumo", ""))
        })
    casos_json = json.dumps(tabela_amostra, ensure_ascii=False)

    # Todas as tags do dicionário para dropdown
    todas_tags = sorted(list(taxonomia.taxonomia.keys()))

    html_template = r"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Inteligência Criminal CVP | Taxonomia Profunda de Roubos</title>
    <script src="https://cdn.jsdelivr.net/npm/chart.js"></script>
    <link rel="stylesheet" href="https://unpkg.com/leaflet@1.9.4/dist/leaflet.css" />
    <script src="https://unpkg.com/leaflet@1.9.4/dist/leaflet.js"></script>
    <link rel="stylesheet" href="https://unpkg.com/leaflet.markercluster@1.5.3/dist/MarkerCluster.css" />
    <link rel="stylesheet" href="https://unpkg.com/leaflet.markercluster@1.5.3/dist/MarkerCluster.Default.css" />
    <script src="https://unpkg.com/leaflet.markercluster@1.5.3/dist/leaflet.markercluster.js"></script>
    <link href="https://fonts.googleapis.com/css2?family=Inter:wght@300;400;600;700&display=swap" rel="stylesheet">
    <style>
        :root {
            --bg-dark: #05070d;
            --bg-dark-2: #0a0f1a;
            --card-bg: #10182b;
            --accent: #3b82f6;
            --accent-2: #6366f1;
            --danger: #ef4444;
            --warning: #f59e0b;
            --success: #10b981;
            --purple: #8b5cf6;
            --text-main: #f8fafc;
            --text-muted: #8b96ac;
            --border: #1c2438;
            --border-soft: rgba(255,255,255,0.07);
            --conf-alta: #10b981;
            --conf-media: #f59e0b;
            --conf-baixa: #64748b;
            --radius-lg: 18px;
            --radius-md: 14px;
            --radius-sm: 10px;
            --shadow-card: 0 10px 26px -8px rgba(0,0,0,0.55);
        }
        * { box-sizing: border-box; margin: 0; padding: 0; }
        html { scroll-behavior: smooth; }
        body {
            font-family: 'Inter', sans-serif;
            background:
                radial-gradient(circle at 10% -10%, rgba(59,130,246,0.10), transparent 42%),
                radial-gradient(circle at 92% 0%, rgba(139,92,246,0.09), transparent 40%),
                var(--bg-dark);
            background-attachment: fixed;
            color: var(--text-main);
            line-height: 1.6;
            padding: 28px;
            max-width: 1640px;
            margin: 0 auto;
            -webkit-font-smoothing: antialiased;
        }
        header {
            background: linear-gradient(135deg, rgba(19,28,46,0.92) 0%, rgba(8,11,20,0.92) 100%);
            border: 1px solid var(--border-soft);
            padding: 26px 30px;
            border-radius: var(--radius-lg);
            margin-bottom: 26px;
            display: flex;
            justify-content: space-between;
            align-items: center;
            flex-wrap: wrap;
            gap: 16px;
            box-shadow: var(--shadow-card);
            position: relative;
            overflow: hidden;
        }
        header::before {
            content: '';
            position: absolute;
            left: 0; right: 0; top: 0;
            height: 3px;
            background: linear-gradient(90deg, var(--accent), var(--purple));
            opacity: 0.9;
        }
        .header-title h1 { font-size: 1.85rem; font-weight: 800; color: #fff; display: flex; align-items: center; gap: 12px; letter-spacing: -0.02em; }
        .header-title span { color: var(--accent); font-weight: 400; font-size: 1.3rem; }
        .header-sub { color: var(--text-muted); font-size: 0.9rem; margin-top: 6px; }
        .header-meta { color: #566178; font-size: 0.76rem; margin-top: 5px; letter-spacing: 0.3px; }
        .badge-system { background: rgba(239, 68, 68, 0.14); color: #fca5a5; padding: 9px 18px; border-radius: 30px; font-size: 0.8rem; font-weight: 700; border: 1px solid rgba(239, 68, 68, 0.35); letter-spacing: 0.6px; display: flex; align-items: center; gap: 9px; }
        .badge-system .dot { width: 8px; height: 8px; border-radius: 50%; background: #f87171; box-shadow: 0 0 8px #f87171; animation: pulse 2s infinite; }
        @keyframes pulse { 0%, 100% { opacity: 1; } 50% { opacity: 0.35; } }

        .kpi-grid {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(220px, 1fr));
            gap: 16px;
            margin-bottom: 26px;
        }
        .kpi-card {
            background: var(--card-bg);
            border: 1px solid var(--border-soft);
            border-radius: var(--radius-md);
            padding: 22px;
            transition: transform 0.2s ease, border-color 0.2s ease, box-shadow 0.2s ease;
        }
        .kpi-card:hover { transform: translateY(-4px); border-color: rgba(59,130,246,0.4); box-shadow: var(--shadow-card); }
        .kpi-title { font-size: 0.75rem; color: var(--text-muted); text-transform: uppercase; font-weight: 700; letter-spacing: 0.6px; margin-bottom: 10px; }
        .kpi-value { font-size: 2.15rem; font-weight: 800; color: #fff; letter-spacing: -0.02em; }
        .kpi-sub { font-size: 0.8rem; color: var(--warning); margin-top: 8px; display: flex; align-items: center; gap: 6px; }

        .tabs { display: flex; gap: 8px; margin-bottom: 26px; border-bottom: 1px solid var(--border-soft); padding-bottom: 12px; flex-wrap: wrap; }
        .tab-btn {
            background: transparent;
            color: var(--text-muted);
            border: 1px solid transparent;
            padding: 11px 22px;
            font-size: 0.92rem;
            font-weight: 600;
            border-radius: 10px;
            cursor: pointer;
            transition: all 0.2s ease;
        }
        .tab-btn.active { background: linear-gradient(135deg, var(--accent), var(--accent-2)); color: #fff; border-color: transparent; box-shadow: 0 6px 16px rgba(59, 130, 246, 0.35); }
        .tab-btn:hover:not(.active) { background: rgba(255,255,255,0.04); color: #fff; }

        .tab-content { display: none; }
        .tab-content.active { display: block; animation: fadeIn 0.35s ease; }
        @keyframes fadeIn { from { opacity: 0; transform: translateY(6px); } to { opacity: 1; transform: translateY(0); } }

        .charts-grid {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(460px, 1fr));
            gap: 18px;
            margin-bottom: 24px;
        }
        .chart-card {
            background: var(--card-bg);
            border: 1px solid var(--border-soft);
            border-radius: var(--radius-md);
            padding: 22px;
        }
        .chart-card h3 { font-size: 1rem; font-weight: 700; margin-bottom: 16px; color: var(--text-main); border-bottom: 1px solid var(--border-soft); padding-bottom: 12px; display: flex; align-items: center; gap: 8px; }

        .series-grid {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(430px, 1fr));
            gap: 18px;
        }
        .serie-card {
            background: var(--card-bg);
            border: 1px solid var(--border-soft);
            border-left: 4px solid var(--danger);
            border-radius: var(--radius-md);
            padding: 22px;
            transition: transform 0.15s ease, box-shadow 0.15s ease;
        }
        .serie-card:hover { transform: translateY(-2px); box-shadow: var(--shadow-card); }
        .serie-card.conf-alta { border-left-color: var(--conf-alta); }
        .serie-card.conf-media { border-left-color: var(--conf-media); }
        .serie-card.conf-baixa { border-left-color: var(--conf-baixa); }
        .serie-header { display: flex; justify-content: space-between; align-items: flex-start; margin-bottom: 12px; gap: 10px; }
        .serie-title { font-size: 0.96rem; font-weight: 700; color: #fca5a5; line-height: 1.4; }
        .serie-badges { display: flex; flex-direction: column; align-items: flex-end; gap: 6px; flex-shrink: 0; }
        .serie-count { background: rgba(239, 68, 68, 0.18); color: #f87171; padding: 4px 12px; border-radius: 20px; font-size: 0.76rem; font-weight: 700; white-space: nowrap; }
        .conf-badge { padding: 4px 12px; border-radius: 20px; font-size: 0.7rem; font-weight: 800; white-space: nowrap; letter-spacing: 0.4px; text-transform: uppercase; }
        .conf-badge.conf-alta { background: rgba(16, 185, 129, 0.16); color: #34d399; border: 1px solid rgba(16, 185, 129, 0.35); }
        .conf-badge.conf-media { background: rgba(245, 158, 11, 0.16); color: #fbbf24; border: 1px solid rgba(245, 158, 11, 0.35); }
        .conf-badge.conf-baixa { background: rgba(100, 116, 139, 0.16); color: #94a3b8; border: 1px solid rgba(100, 116, 139, 0.35); }
        .serie-mo { background: rgba(0,0,0,0.28); padding: 14px; border-radius: var(--radius-sm); margin-bottom: 12px; font-size: 0.86rem; border: 1px solid var(--border-soft); }
        .serie-mo p { margin-bottom: 6px; }
        .serie-mo span { color: var(--text-muted); font-weight: 600; }
        .serie-motivos { font-size: 0.78rem; color: #94a3b8; margin-bottom: 12px; padding-left: 2px; }
        .serie-motivos li { margin-bottom: 4px; list-style: none; position: relative; padding-left: 14px; }
        .serie-motivos li::before { content: '\203A'; position: absolute; left: 0; color: var(--accent); font-weight: 700; }

        .bo-list { max-height: 220px; overflow-y: auto; background: rgba(5, 7, 13, 0.7); padding: 12px; border-radius: var(--radius-sm); font-size: 0.82rem; border: 1px solid var(--border-soft); }
        .bo-item { padding: 8px 4px; border-bottom: 1px solid rgba(255,255,255,0.04); }
        .bo-item:last-child { border-bottom: none; }
        .bo-num { color: #60a5fa; font-weight: 700; }

        .table-container {
            background: var(--card-bg);
            border: 1px solid var(--border-soft);
            border-radius: var(--radius-lg);
            padding: 22px;
            overflow-x: auto;
        }
        .filters-bar {
            display: flex;
            gap: 10px;
            margin-bottom: 18px;
            flex-wrap: wrap;
        }
        .filters-bar input, .filters-bar select {
            background: var(--bg-dark-2);
            border: 1px solid var(--border-soft);
            color: #fff;
            padding: 11px 16px;
            border-radius: var(--radius-sm);
            font-size: 0.86rem;
        }
        .filters-bar input:focus, .filters-bar select:focus { outline: none; border-color: var(--accent); }
        .filters-bar input { flex: 1; min-width: 250px; }
        table { width: 100%; border-collapse: collapse; font-size: 0.85rem; }
        th, td { padding: 13px 14px; text-align: left; border-bottom: 1px solid var(--border-soft); vertical-align: top; }
        th { background: rgba(255,255,255,0.02); color: var(--text-muted); font-weight: 700; text-transform: uppercase; font-size: 0.72rem; letter-spacing: 0.6px; }
        tr:hover td { background: rgba(255,255,255,0.02); }
        .tag { display: inline-block; padding: 3px 10px; border-radius: 12px; font-size: 0.72rem; font-weight: 600; margin: 2px 2px 2px 0; }
        .tag-coacao { background: rgba(239, 68, 68, 0.15); color: #f87171; border: 1px solid rgba(239, 68, 68, 0.3); }
        .tag-locomocao { background: rgba(59, 130, 246, 0.15); color: #60a5fa; border: 1px solid rgba(59, 130, 246, 0.3); }
        .tag-autoria { background: rgba(245, 158, 11, 0.15); color: #fbbf24; border: 1px solid rgba(245, 158, 11, 0.3); }
        .tag-alvo { background: rgba(139, 92, 246, 0.15); color: #c4b5fd; border: 1px solid rgba(139, 92, 246, 0.3); }
        .tag-padrao { background: rgba(236, 72, 153, 0.15); color: #f472b6; border: 1px solid rgba(236, 72, 153, 0.3); font-weight: 700; }
        .tag-vetor { background: rgba(255, 255, 255, 0.04); color: #94a3b8; font-family: 'SFMono-Regular', Consolas, monospace; font-size: 0.7rem; }

        .cat-chips { display: flex; gap: 8px; flex-wrap: wrap; margin-bottom: 22px; }
        .cat-chip {
            background: rgba(255,255,255,0.04);
            color: var(--text-muted);
            border: 1px solid var(--border-soft);
            padding: 7px 16px;
            border-radius: 20px;
            font-size: 0.78rem;
            font-weight: 700;
            letter-spacing: 0.3px;
            cursor: pointer;
            transition: all 0.15s ease;
        }
        .cat-chip:hover { color: #fff; border-color: rgba(59,130,246,0.4); }
        .cat-chip.active { background: linear-gradient(135deg, var(--accent), var(--accent-2)); color: #fff; border-color: transparent; }
        .glossario-secao { margin-bottom: 30px; }
        .glossario-secao-titulo {
            font-size: 0.85rem;
            font-weight: 800;
            letter-spacing: 0.6px;
            color: var(--accent);
            text-transform: uppercase;
            margin-bottom: 14px;
            padding-bottom: 8px;
            border-bottom: 1px solid var(--border-soft);
            display: flex;
            align-items: center;
            gap: 8px;
        }
        .glossario-secao-titulo .count { color: var(--text-muted); font-weight: 600; text-transform: none; letter-spacing: 0; }
        .glossario-grid {
            display: grid;
            grid-template-columns: repeat(auto-fill, minmax(350px, 1fr));
            gap: 16px;
        }
        .glossario-card {
            background: var(--card-bg);
            border: 1px solid var(--border-soft);
            border-radius: var(--radius-md);
            padding: 20px;
            display: flex;
            flex-direction: column;
            justify-content: space-between;
            transition: transform 0.2s ease, border-color 0.2s ease;
        }
        .glossario-card:hover { transform: translateY(-3px); border-color: rgba(59,130,246,0.4); }
        .glossario-title { font-size: 1rem; font-weight: 700; color: #f472b6; text-transform: uppercase; margin-bottom: 10px; display: flex; align-items: center; gap: 8px; letter-spacing: 0.2px; }
        .glossario-desc { font-size: 0.86rem; color: var(--text-muted); line-height: 1.55; margin-bottom: 16px; flex: 1; }
        .glossario-btn {
            background: rgba(59, 130, 246, 0.12);
            color: #60a5fa;
            border: 1px solid rgba(59, 130, 246, 0.3);
            padding: 9px 14px;
            border-radius: var(--radius-sm);
            font-size: 0.8rem;
            font-weight: 600;
            cursor: pointer;
            text-align: center;
            transition: all 0.2s ease;
        }
        .glossario-btn:hover { background: var(--accent); color: #fff; border-color: var(--accent); }

        .dark-popup .leaflet-popup-content-wrapper {
            background: #10182b;
            color: #f8fafc;
            border-radius: 12px;
            border: 1px solid #232d45;
            box-shadow: 0 10px 25px rgba(0,0,0,0.7);
        }
        .dark-popup .leaflet-popup-tip { background: #10182b; }
        .marker-cluster-small { background-color: rgba(59, 130, 246, 0.6); }
        .marker-cluster-small div { background-color: rgba(37, 99, 235, 0.85); color: #fff; font-weight: 700; }
        .marker-cluster-medium { background-color: rgba(245, 158, 11, 0.6); }
        .marker-cluster-medium div { background-color: rgba(217, 119, 6, 0.85); color: #fff; font-weight: 700; }
        .marker-cluster-large { background-color: rgba(239, 68, 68, 0.6); }
        .marker-cluster-large div { background-color: rgba(220, 38, 38, 0.85); color: #fff; font-weight: 700; }

        ::-webkit-scrollbar { width: 10px; height: 10px; }
        ::-webkit-scrollbar-track { background: var(--bg-dark); }
        ::-webkit-scrollbar-thumb { background: #1c2438; border-radius: 10px; }
        ::-webkit-scrollbar-thumb:hover { background: #2a3552; }
    </style>
</head>
<body>

    <header>
        <div class="header-title">
            <div>
                <h1>🛡️ POLÍCIA CIVIL <span>| Inteligência Criminal CVP</span></h1>
                <div class="header-sub">Taxonomia de 2ª Geração (90+ categorias especializadas) aplicada para elucidação de roubos</div>
                <div class="header-meta">Painel gerado em __GERADO_EM__ · Motor de correlação com Índice de Confiança por evidência</div>
            </div>
        </div>
        <div class="badge-system"><span class="dot"></span>TAXONOMIA PROFUNDA ATIVA</div>
    </header>

    <div class="kpi-grid">
        <div class="kpi-card">
            <div class="kpi-title">Total de Ocorrências Analisadas</div>
            <div class="kpi-value">__TOTAL_CASOS__</div>
            <div class="kpi-sub">✨ Base mapeada por NLP e RegEx</div>
        </div>
        <div class="kpi-card">
            <div class="kpi-title">Séries Criminais Detectadas</div>
            <div class="kpi-value" style="color: var(--danger);">__SERIES_COUNT__</div>
            <div class="kpi-sub">🎯 Correlação de M.O., território e coerência temporal</div>
        </div>
        <div class="kpi-card">
            <div class="kpi-title">Séries de Confiança Alta</div>
            <div class="kpi-value" style="color: var(--conf-alta);">__SERIES_ALTA__</div>
            <div class="kpi-sub">🔒 Sustentadas por placa, vulgo ou concentração temporal forte</div>
        </div>
        <div class="kpi-card">
            <div class="kpi-title">Arma de Fogo (Coação Letal)</div>
            <div class="kpi-value" style="color: #f87171;">__COACAO_ARMA__</div>
            <div class="kpi-sub">⚡ __COACAO_ARMA_PERC__% das abordagens criminosas</div>
        </div>
        <div class="kpi-card">
            <div class="kpi-title">Abordagem em Motocicleta</div>
            <div class="kpi-value" style="color: #60a5fa;">__LOCO_MOTO__</div>
            <div class="kpi-sub">🏍️ __LOCO_MOTO_PERC__% dos vetores de mobilidade</div>
        </div>
    </div>

    <div class="tabs">
        <button class="tab-btn active" onclick="switchTab('tab-visao')">📊 Macro-Dimensões do M.O.</button>
        <button class="tab-btn" onclick="switchTab('tab-mapa')">🗺️ Mapa Tático Geo-Espacial [__GEO_COUNT__ Pinos]</button>
        <button class="tab-btn" onclick="switchTab('tab-series')">🚨 Séries Criminais & Autoria [__SERIES_COUNT__]</button>
        <button class="tab-btn" onclick="switchTab('tab-glossario')">📖 Enciclopédia & Glossário [__DESCRICOES_COUNT__ M.O.]</button>
        <button class="tab-btn" onclick="switchTab('tab-tabela')">📑 Matriz Interativa Multi-Rótulo</button>
    </div>

    <div id="tab-visao" class="tab-content active">
        <div class="charts-grid">
            <div class="chart-card">
                <h3>🗡️ Meio de Coação / Violência (`Macro_Coacao_Violencia`)</h3>
                <canvas id="chartCoacao"></canvas>
            </div>
            <div class="chart-card">
                <h3>🏍️ Locomoção e Fuga dos Autores (`Macro_Locomocao_Fuga`)</h3>
                <canvas id="chartLocomocao"></canvas>
            </div>
            <div class="chart-card">
                <h3>👥 Concurso de Pessoas / Estrutura (`Macro_Autoria_Concurso`)</h3>
                <canvas id="chartAutoria"></canvas>
            </div>
            <div class="chart-card">
                <h3>📱 Bens e Alvos Subtraídos (`Macro_Alvo_Subtraido`)</h3>
                <canvas id="chartAlvos"></canvas>
            </div>
            <div class="chart-card">
                <h3>🎭 Disfarces e Ocultação (`Macro_Disfarce_Ocultacao`)</h3>
                <canvas id="chartDisfarce"></canvas>
            </div>
            <div class="chart-card">
                <h3>📖 Top Padrões Operacionais / Doutrinários (`MO_Padrão_Operacional`)</h3>
                <canvas id="chartPadroes"></canvas>
            </div>
            <div class="chart-card">
                <h3>📍 Top 10 Bairros de Concentração CVP</h3>
                <canvas id="chartBairros"></canvas>
            </div>
        </div>
    </div>

    <div id="tab-mapa" class="tab-content">
        <h2 style="margin-bottom: 12px; font-size: 1.3rem; color: #fff;">🗺️ Mapa Tático Geo-Espacial de Ocorrências CVP (__GEO_COUNT__ BOs georreferenciados)</h2>
        <p style="color: var(--text-muted); margin-bottom: 18px;">
            Explore a dispersão geo-espacial dos roubos e furtos na região com agrupamento dinâmico (MarkerCluster). Utilize os filtros abaixo para centralizar o mapa em <b>Modalidades Doutrinárias</b>, <b>Tags Taxonômicas</b> ou para rastrear o raio de ação de uma <b>Série Criminal</b> específica.
        </p>
        <div class="filters-bar" style="margin-bottom: 18px; align-items: center;">
            <select id="mapFilterPadrao" onchange="filterMap()" style="flex: 1; min-width: 220px;">
                <option value="">🗺️ Todas as Modalidades Doutrinárias (Qualquer)</option>
                <!--__OPTIONS_PADRAO__-->
            </select>
            <select id="mapFilterTag" onchange="filterMap()" style="flex: 1; min-width: 220px;">
                <option value="">🏷️ Filtrar por Tag Taxonômica (Qualquer)</option>
                <!--__OPTIONS_TAG__-->
            </select>
            <select id="mapFilterSerie" onchange="filterMap()" style="flex: 1; min-width: 260px;">
                <option value="">🚨 Filtrar por Série Criminal Suspeita (Qualquer)</option>
                <!--__OPTIONS_SERIE__-->
            </select>
            <button onclick="resetMapFilter()" style="background: var(--danger); color: #fff; border: none; padding: 10px 18px; border-radius: 8px; font-weight: 600; cursor: pointer; transition: 0.2s;">Limpar Filtros Geo</button>
        </div>
        <div id="mapContainer" style="width: 100%; height: 650px; border-radius: 14px; border: 1px solid var(--border); box-shadow: 0 10px 25px rgba(0,0,0,0.6);"></div>
    </div>

    <div id="tab-series" class="tab-content">
        <h2 style="margin-bottom: 14px; font-size: 1.3rem; color: #fff;">🚨 Séries Criminais e Conexão Investigativa de Alta Especificidade</h2>
        <p style="color: var(--text-muted); margin-bottom: 22px;">
            O motor correlaciona BOs no mesmo território que compartilham M.O. taxonômico convergente, exige coerência temporal entre os fatos e cruza automaticamente placas anotadas, vulgos/apelidos e peculiaridades físicas ou de vestimenta (ex. bag de delivery, capacetes marcantes, tatuagens). Cada série recebe um Índice de Confiança (0-100) que resume a força da evidência que a sustenta — ordenadas da mais para a menos assertiva.
        </p>
        <div class="series-grid" id="containerSeries"></div>
    </div>

    <div id="tab-glossario" class="tab-content">
        <h2 style="margin-bottom: 14px; font-size: 1.3rem; color: #fff;">📖 Enciclopédia Criminalística & Glossário Doutrinário de Modus Operandi</h2>
        <p style="color: var(--text-muted); margin-bottom: 22px;">
            Consulte as definições operacionais completas das __DESCRICOES_COUNT__ modalidades catalogadas na doutrina policial (`modus_operandi_descricoes.py`), organizadas por categoria temática. Clique no botão para filtrar instantaneamente todas as ocorrências da base enquadradas sob cada padrão.
        </p>
        <div style="margin-bottom: 18px;">
            <input type="text" id="searchGlossario" placeholder="🔍 Pesquisar modalidade, categoria ou palavra-chave (ex: arrastão, chapolin, pix, banco, garupa, residencial)..." onkeyup="filterGlossario()" style="width: 100%; max-width: 650px; background: var(--bg-dark); border: 1px solid var(--border); color: #fff; padding: 12px 18px; border-radius: 10px; font-size: 0.95rem;">
        </div>
        <div class="cat-chips" id="containerCategoriaChips"></div>
        <div id="containerGlossario"></div>
    </div>

    <div id="tab-tabela" class="tab-content">
        <div class="table-container">
            <div class="filters-bar">
                <input type="text" id="filterText" placeholder="🔍 Buscar no Histórico / Nº BO / Bairro / Placa / Vulgo..." onkeyup="filterTable()">
                <select id="filterTag" onchange="filterTable()">
                    <option value="">Filtrar por Tag Taxonômica (Qualquer)</option>
                    <!--__OPTIONS_TAG__-->
                </select>
                <select id="filterCoacao" onchange="filterTable()">
                    <option value="">Meio de Coação</option>
                    <!--__OPTIONS_COACAO__-->
                </select>
                <select id="filterLocomocao" onchange="filterTable()">
                    <option value="">Meio de Locomoção</option>
                    <!--__OPTIONS_LOCOMOCAO__-->
                </select>
            </div>
            <table id="tableOcorrencias">
                <thead>
                    <tr>
                        <th>Nº BO / Data</th>
                        <th>Bairro</th>
                        <th>Macro M.O. & Padrão Doutrinário (`MO_Padrão_Operacional`)</th>
                        <th>Vetor Taxonômico (Tags Ativadas)</th>
                        <th>Sinais Marcantes / Placas / Vulgos</th>
                        <th>Resumo Narrativo</th>
                    </tr>
                </thead>
                <tbody id="tableBody"></tbody>
            </table>
            <div id="tablePagination"></div>
        </div>
    </div>

    <script>
        const seriesData = /*__SERIES_JSON__*/[];
        const casosData = /*__CASOS_JSON__*/[];
        const descricoesData = /*__DESCRICOES_JSON__*/[];
        const geoData = /*__GEO_JSON__*/[];
        let map = null;
        let markerCluster = null;
        let currentFilteredData = casosData;
        let tableLimit = 150;

        function switchTab(tabId) {
            document.querySelectorAll('.tab-btn').forEach(btn => btn.classList.remove('active'));
            document.querySelectorAll('.tab-content').forEach(content => content.classList.remove('active'));
            
            document.getElementById(tabId).classList.add('active');
            event.currentTarget.classList.add('active');

            if (tabId === 'tab-mapa') {
                setTimeout(() => {
                    initMap();
                    if (map) map.invalidateSize();
                }, 100);
            }
        }

        window.addEventListener('DOMContentLoaded', () => {
            Chart.defaults.color = '#94a3b8';
            Chart.defaults.borderColor = '#22304a';

            new Chart(document.getElementById('chartCoacao'), {
                type: 'bar',
                data: {
                    labels: /*__LABELS_COACAO__*/[],
                    datasets: [{ label: 'Ocorrências', data: /*__DATA_COACAO__*/[], backgroundColor: '#ef4444', borderRadius: 6 }]
                },
                options: { indexAxis: 'y', plugins: { legend: { display: false } } }
            });

            new Chart(document.getElementById('chartLocomocao'), {
                type: 'bar',
                data: {
                    labels: /*__LABELS_LOCO__*/[],
                    datasets: [{ label: 'Ocorrências', data: /*__DATA_LOCO__*/[], backgroundColor: '#3b82f6', borderRadius: 6 }]
                },
                options: { indexAxis: 'y', plugins: { legend: { display: false } } }
            });

            new Chart(document.getElementById('chartAutoria'), {
                type: 'doughnut',
                data: {
                    labels: /*__LABELS_AUTORIA__*/[],
                    datasets: [{ data: /*__DATA_AUTORIA__*/[], backgroundColor: ['#f59e0b', '#10b981', '#8b5cf6', '#64748b'] }]
                }
            });

            new Chart(document.getElementById('chartAlvos'), {
                type: 'bar',
                data: {
                    labels: /*__LABELS_ALVOS__*/[],
                    datasets: [{ label: 'Ocorrências', data: /*__DATA_ALVOS__*/[], backgroundColor: '#8b5cf6', borderRadius: 6 }]
                },
                options: { indexAxis: 'y', plugins: { legend: { display: false } } }
            });

            new Chart(document.getElementById('chartDisfarce'), {
                type: 'bar',
                data: {
                    labels: /*__LABELS_DISFARCE__*/[],
                    datasets: [{ label: 'Ocorrências', data: /*__DATA_DISFARCE__*/[], backgroundColor: '#10b981', borderRadius: 6 }]
                },
                options: { plugins: { legend: { display: false } } }
            });

            new Chart(document.getElementById('chartPadroes'), {
                type: 'bar',
                data: {
                    labels: /*__LABELS_PADROES__*/[],
                    datasets: [{ label: 'Ocorrências', data: /*__DATA_PADROES__*/[], backgroundColor: '#f472b6', borderRadius: 6 }]
                },
                options: { indexAxis: 'y', plugins: { legend: { display: false } } }
            });

            new Chart(document.getElementById('chartBairros'), {
                type: 'bar',
                data: {
                    labels: /*__LABELS_BAIRROS__*/[],
                    datasets: [{ label: 'Ocorrências', data: /*__DATA_BAIRROS__*/[], backgroundColor: '#6366f1', borderRadius: 6 }]
                },
                options: { indexAxis: 'y', plugins: { legend: { display: false } } }
            });

            renderSeries();
            renderGlossario(descricoesData);
            renderTable(casosData);
        });

        function initMap() {
            if (map) return;
            let centerLat = -9.40;
            let centerLon = -40.50;
            if (geoData.length > 0) {
                centerLat = geoData.reduce((acc, p) => acc + p.lat, 0) / geoData.length;
                centerLon = geoData.reduce((acc, p) => acc + p.lon, 0) / geoData.length;
            }

            map = L.map('mapContainer').setView([centerLat, centerLon], 12);

            L.tileLayer('https://{s}.basemaps.cartocdn.com/dark_all/{z}/{x}/{y}{r}.png', {
                attribution: '&copy; <a href="https://www.openstreetmap.org/copyright">OpenStreetMap</a> contributors &copy; <a href="https://carto.com/attributions">CARTO</a>',
                subdomains: 'abcd',
                maxZoom: 19
            }).addTo(map);

            markerCluster = L.markerClusterGroup({
                chunkedLoading: true,
                spiderfyOnMaxZoom: true,
                showCoverageOnHover: false,
                zoomToBoundsOnClick: true
            });

            map.addLayer(markerCluster);
            renderMapMarkers(geoData);
        }

        function renderMapMarkers(data) {
            if (!markerCluster) return;
            markerCluster.clearLayers();

            data.forEach(p => {
                const customIcon = L.divIcon({
                    className: 'custom-pin',
                    html: `<div style="background: #3b82f6; width: 14px; height: 14px; border-radius: 50%; border: 2px solid #fff; box-shadow: 0 0 10px #3b82f6;"></div>`,
                    iconSize: [14, 14],
                    iconAnchor: [7, 7]
                });

                const marker = L.marker([p.lat, p.lon], { icon: customIcon });
                
                const popupHtml = `
                    <div style="font-family: 'Inter', sans-serif; color: #f8fafc; max-width: 330px; font-size: 0.84rem;">
                        <div style="background: #0f172a; color: #60a5fa; padding: 10px 14px; margin: -14px -20px 12px -20px; border-radius: 10px 10px 0 0; font-weight: 700; display: flex; justify-content: space-between; align-items: center; border-bottom: 1px solid #334155;">
                            <span>BO ${p.bo}</span>
                            <span style="font-size: 0.76rem; color: #94a3b8;">${p.data}</span>
                        </div>
                        <div style="margin-bottom: 8px;"><b>📍 Bairro:</b> <span style="color: #cbd5e1;">${p.bairro}${p.municipio && p.municipio !== 'N/A' ? ' — ' + p.municipio : ''}</span></div>
                        ${p.padrao !== 'Padrão Não Específico' && p.padrao !== '-' ? `<div style="background: rgba(236, 72, 153, 0.2); color: #f472b6; padding: 5px 10px; border-radius: 6px; font-weight: 700; margin-bottom: 8px; border: 1px solid rgba(236, 72, 153, 0.35);">📌 ${p.padrao}</div>` : ''}
                        <div style="margin-bottom: 6px;"><b>👥 Autoria/Veículo:</b> <span style="color: #fbbf24;">${p.autoria}</span> em <span style="color: #60a5fa;">${p.locomocao}</span></div>
                        <div style="margin-bottom: 8px;"><b>🗡️ Coação:</b> <span style="color: #f87171;">${p.coacao}</span></div>
                        ${p.placas ? `<div style="color: #60a5fa; font-weight: 700; margin-bottom: 4px; background: rgba(59, 130, 246, 0.15); padding: 4px 8px; border-radius: 6px;">🚗 Placa: ${p.placas}</div>` : ''}
                        ${p.vulgos ? `<div style="color: #f43f5e; font-weight: 700; margin-bottom: 4px; background: rgba(244, 63, 94, 0.15); padding: 4px 8px; border-radius: 6px;">🗣️ Vulgo: ${p.vulgos}</div>` : ''}
                        ${p.peculiaridades !== 'Sem sinais marcantes descritos' ? `<div style="color: #fde047; margin-bottom: 8px; font-size: 0.8rem;">🔎 ${p.peculiaridades}</div>` : ''}
                        <div style="background: #090d16; padding: 10px; border-radius: 8px; font-size: 0.78rem; color: #94a3b8; max-height: 130px; overflow-y: auto; border: 1px solid #22304a; line-height: 1.4;">
                            "${p.historico}"
                        </div>
                    </div>
                `;

                marker.bindPopup(popupHtml, { className: 'dark-popup' });
                markerCluster.addLayer(marker);
            });
        }

        function filterMap() {
            const padrao = document.getElementById('mapFilterPadrao').value;
            const tag = document.getElementById('mapFilterTag').value;
            const serieTitulo = document.getElementById('mapFilterSerie').value;

            let filtered = geoData;

            if (padrao) {
                filtered = filtered.filter(p => p.padrao.includes(padrao));
            }
            if (tag) {
                filtered = filtered.filter(p => p.vetor.split(' | ').includes(tag));
            }
            if (serieTitulo) {
                const serieObj = seriesData.find(s => s.titulo.includes(serieTitulo));
                if (serieObj) {
                    const bosSerie = serieObj.lista_bos.map(b => b.bo);
                    filtered = filtered.filter(p => bosSerie.includes(p.bo));
                }
            }

            renderMapMarkers(filtered);
            if (filtered.length > 0 && map) {
                const bounds = L.latLngBounds(filtered.map(p => [p.lat, p.lon]));
                map.fitBounds(bounds, { padding: [50, 50], maxZoom: 15 });
            }
        }

        function resetMapFilter() {
            document.getElementById('mapFilterPadrao').value = '';
            document.getElementById('mapFilterTag').value = '';
            document.getElementById('mapFilterSerie').value = '';
            renderMapMarkers(geoData);
            if (geoData.length > 0 && map) {
                const bounds = L.latLngBounds(geoData.map(p => [p.lat, p.lon]));
                map.fitBounds(bounds, { padding: [50, 50], maxZoom: 13 });
            }
        }

        function renderSeries() {
            const container = document.getElementById('containerSeries');
            if (!seriesData.length) {
                container.innerHTML = '<p style="color: var(--warning);">Nenhuma série criminal detectada nos limiares atuais.</p>';
                return;
            }

            container.innerHTML = seriesData.map(s => {
                const confClass = s.confianca_nivel === 'ALTA' ? 'conf-alta' : (s.confianca_nivel === 'MÉDIA' ? 'conf-media' : 'conf-baixa');
                return `
                <div class="serie-card ${confClass}">
                    <div class="serie-header">
                        <div class="serie-title">${s.titulo}</div>
                        <div class="serie-badges">
                            <div class="serie-count">${s.total_ocorrencias} BOs</div>
                            <div class="conf-badge ${confClass}">Confiança ${s.confianca_nivel} · ${s.confianca_score}/100</div>
                        </div>
                    </div>
                    <div class="serie-mo">
                        <p><span>📍 Bairro Foco:</span> <b>${s.bairro_foco}</b>${s.municipio_foco && s.municipio_foco !== 'MUNICÍPIO NÃO INFORMADO' ? ` <span style="color: var(--text-muted);">— ${s.municipio_foco}</span>` : ''}</p>
                        <p><span>👥 Autoria e Veículo:</span> <b>${s.autoria_mo} em ${s.locomocao_mo}</b></p>
                        <p><span>🗡️ Meio de Coação:</span> <b>${s.coacao_mo}</b></p>
                        <p><span>🚗 Placas Correlacionadas:</span> <b style="color: #60a5fa;">${s.placas_conectadas}</b></p>
                        <p><span>🗣️ Vulgos/Nomes Citados:</span> <b style="color: #f43f5e;">${s.vulgos_citados}</b></p>
                        <p><span>🔎 Sinais Fisionômicos/Específicos:</span> <span style="color: #fde047;">${s.sinais_fisionomicos_notados}</span></p>
                    </div>
                    ${s.confianca_motivos && s.confianca_motivos.length ? `
                    <ul class="serie-motivos">
                        ${s.confianca_motivos.map(m => `<li>${m}</li>`).join('')}
                    </ul>` : ''}
                    <div class="bo-list">
                        ${s.lista_bos.map(bo => `
                            <div class="bo-item">
                                <span class="bo-num">${bo.bo}</span> [${bo.data}] <br>
                                <small style="color: #cbd5e1;">"${bo.historico.substring(0, 130)}..."</small>
                            </div>
                        `).join('')}
                    </div>
                </div>`;
            }).join('');
        }

        let categoriaAtivaGlossario = '';

        function renderCategoriaChips() {
            const container = document.getElementById('containerCategoriaChips');
            const categorias = [...new Set(descricoesData.map(d => d.categoria || 'OUTROS E ESPECÍFICOS'))];
            const chipTodas = `<span class="cat-chip ${categoriaAtivaGlossario === '' ? 'active' : ''}" onclick="selecionarCategoriaGlossario('')">Todas as categorias</span>`;
            const chips = categorias.map(c => `<span class="cat-chip ${categoriaAtivaGlossario === c ? 'active' : ''}" onclick="selecionarCategoriaGlossario('${c}')">${c}</span>`).join('');
            container.innerHTML = chipTodas + chips;
        }

        function selecionarCategoriaGlossario(cat) {
            categoriaAtivaGlossario = cat;
            filterGlossario();
        }

        function renderGlossario(data) {
            const container = document.getElementById('containerGlossario');
            renderCategoriaChips();
            if (!data.length) {
                container.innerHTML = '<p style="color: var(--warning);">Nenhuma modalidade encontrada para os filtros atuais.</p>';
                return;
            }

            const grupos = [];
            const indicePorCategoria = {};
            data.forEach(item => {
                const cat = item.categoria || 'OUTROS E ESPECÍFICOS';
                if (!(cat in indicePorCategoria)) {
                    indicePorCategoria[cat] = grupos.length;
                    grupos.push({ categoria: cat, itens: [] });
                }
                grupos[indicePorCategoria[cat]].itens.push(item);
            });

            container.innerHTML = grupos.map(g => `
                <div class="glossario-secao">
                    <div class="glossario-secao-titulo">${g.categoria} <span class="count">(${g.itens.length} modalidade${g.itens.length !== 1 ? 's' : ''})</span></div>
                    <div class="glossario-grid">
                        ${g.itens.map(item => `
                            <div class="glossario-card">
                                <div>
                                    <div class="glossario-title">📌 ${item.mo}</div>
                                    <div class="glossario-desc">${item.descricao}</div>
                                </div>
                                <button class="glossario-btn" onclick="filtrarPorConceito('${item.mo}')">🔍 Filtrar Ocorrências na Matriz</button>
                            </div>
                        `).join('')}
                    </div>
                </div>
            `).join('');
        }

        function filterGlossario() {
            const txt = document.getElementById('searchGlossario').value.toLowerCase();
            const filtered = descricoesData.filter(d => {
                const matchTxt = d.mo.toLowerCase().includes(txt) || d.descricao.toLowerCase().includes(txt) || (d.categoria || '').toLowerCase().includes(txt);
                const matchCat = !categoriaAtivaGlossario || d.categoria === categoriaAtivaGlossario;
                return matchTxt && matchCat;
            });
            renderGlossario(filtered);
        }

        function filtrarPorConceito(moNome) {
            document.getElementById('filterText').value = moNome;
            switchTab('tab-tabela');
            document.querySelectorAll('.tab-btn')[4].classList.add('active');
            filterTable();
        }

        function renderTable(data, resetLimit = true) {
            if (resetLimit) tableLimit = 150;
            const tbody = document.getElementById('tableBody');
            const sliceData = data.slice(0, tableLimit);
            
            tbody.innerHTML = sliceData.map(row => `
                <tr>
                    <td><b style="color: #60a5fa;">${row.bo}</b><br><small style="color: var(--text-muted);">${row.data}</small></td>
                    <td><b>${row.bairro}</b>${row.municipio && row.municipio !== 'N/A' ? `<br><small style="color: var(--text-muted);">${row.municipio}</small>` : ''}</td>
                    <td>
                        ${row.padrao !== 'Padrão Não Específico' && row.padrao !== '-' ? `<span class="tag tag-padrao" title="${row.padrao_desc}">📌 ${row.padrao}</span><br>` : ''}
                        <span class="tag tag-coacao">${row.coacao}</span><br>
                        <span class="tag tag-locomocao">${row.locomocao}</span><br>
                        <span class="tag tag-autoria">${row.autoria}</span>
                    </td>
                    <td><span class="tag tag-vetor">${row.vetor}</span></td>
                    <td style="font-size: 0.8rem;">
                        ${row.placas ? `<div style="color: #60a5fa;">🚗 Placa: <b>${row.placas}</b></div>` : ''}
                        ${row.vulgos ? `<div style="color: #f43f5e;">🗣️ Vulgo: <b>${row.vulgos}</b></div>` : ''}
                        ${row.peculiaridades !== 'Sem sinais marcantes descritos' ? `<div style="color: #fde047;">🔎 ${row.peculiaridades}</div>` : '<span style="color: var(--text-muted);">-</span>'}
                    </td>
                    <td style="max-width: 340px; font-size: 0.8rem; color: #cbd5e1;">
                        ${row.historico}
                        ${row.padrao_desc ? `<div style="margin-top:6px; font-size:0.75rem; color:#f472b6; border-top:1px dashed #22304a; padding-top:4px;">💡 <b>Doutrina:</b> ${row.padrao_desc}</div>` : ''}
                    </td>
                </tr>
            `).join('');

            const moreDiv = document.getElementById('tablePagination');
            if (moreDiv) {
                if (data.length > tableLimit) {
                    moreDiv.innerHTML = `<button onclick="loadMoreRows()" style="background: var(--accent); color: #fff; border: none; padding: 12px 26px; border-radius: 8px; font-weight: 700; cursor: pointer; margin: 24px auto; display: block; box-shadow: 0 4px 15px rgba(59,130,246,0.4); font-size: 0.95rem;">Exibindo ${tableLimit} de ${data.length} ocorrências encontradas. Clique para carregar mais +200...</button>`;
                } else {
                    moreDiv.innerHTML = `<div style="text-align: center; color: var(--text-muted); margin: 24px 0; font-size: 0.88rem;">Exibindo todas as ${data.length} ocorrências encontradas.</div>`;
                }
            }
        }

        function loadMoreRows() {
            tableLimit += 200;
            renderTable(currentFilteredData, false);
        }

        function filterTable() {
            const txt = document.getElementById('filterText').value.toLowerCase();
            const tag = document.getElementById('filterTag').value;
            const coacao = document.getElementById('filterCoacao').value;
            const locomocao = document.getElementById('filterLocomocao').value;

            currentFilteredData = casosData.filter(row => {
                const matchTxt = row.historico.toLowerCase().includes(txt) || 
                                 row.bo.toLowerCase().includes(txt) || 
                                 row.bairro.toLowerCase().includes(txt) ||
                                 (row.municipio || '').toLowerCase().includes(txt) ||
                                 row.placas.toLowerCase().includes(txt) ||
                                 row.vulgos.toLowerCase().includes(txt) ||
                                 row.padrao.toLowerCase().includes(txt) ||
                                 row.padrao_desc.toLowerCase().includes(txt);
                const matchTag = !tag || row.vetor.split(' | ').includes(tag);
                const matchCoacao = !coacao || row.coacao.includes(coacao);
                const matchLocomocao = !locomocao || row.locomocao.includes(locomocao);

                return matchTxt && matchTag && matchCoacao && matchLocomocao;
            });

            renderTable(currentFilteredData, true);
        }
    </script>
</body>
</html>"""

    series_alta_confianca = sum(1 for s in series if s.get("confianca_nivel") == "ALTA")
    gerado_em = pd.Timestamp.now().strftime("%d/%m/%Y às %H:%M")

    html_content = html_template.replace("__TOTAL_CASOS__", f"{total_casos:,}") \
                                .replace("__SERIES_COUNT__", str(len(series))) \
                                .replace("__SERIES_ALTA__", str(series_alta_confianca)) \
                                .replace("__GERADO_EM__", gerado_em) \
                                .replace("__DESCRICOES_COUNT__", str(len(descricoes_lista))) \
                                .replace("__GEO_COUNT__", str(len(geo_list))) \
                                .replace("__COACAO_ARMA__", f"{coacao_counts.get('arma_de_fogo', 0):,}") \
                                .replace("__COACAO_ARMA_PERC__", f"{((coacao_counts.get('arma_de_fogo', 0)/total_casos)*100 if total_casos else 0):.1f}") \
                                .replace("__LOCO_MOTO__", f"{locomocao_counts.get('motocicleta', 0):,}") \
                                .replace("__LOCO_MOTO_PERC__", f"{((locomocao_counts.get('motocicleta', 0)/total_casos)*100 if total_casos else 0):.1f}") \
                                .replace("/*__SERIES_JSON__*/[]", series_json) \
                                .replace("/*__CASOS_JSON__*/[]", casos_json) \
                                .replace("/*__DESCRICOES_JSON__*/[]", descricoes_json) \
                                .replace("/*__GEO_JSON__*/[]", geo_json) \
                                .replace("/*__LABELS_COACAO__*/[]", str(list(coacao_counts.keys()))) \
                                .replace("/*__DATA_COACAO__*/[]", str(list(coacao_counts.values()))) \
                                .replace("/*__LABELS_LOCO__*/[]", str(list(locomocao_counts.keys()))) \
                                .replace("/*__DATA_LOCO__*/[]", str(list(locomocao_counts.values()))) \
                                .replace("/*__LABELS_AUTORIA__*/[]", str(list(autoria_counts.keys()))) \
                                .replace("/*__DATA_AUTORIA__*/[]", str(list(autoria_counts.values()))) \
                                .replace("/*__LABELS_ALVOS__*/[]", str(list(alvo_counts.keys()))) \
                                .replace("/*__DATA_ALVOS__*/[]", str(list(alvo_counts.values()))) \
                                .replace("/*__LABELS_DISFARCE__*/[]", str(list(disfarce_counts.keys()))) \
                                .replace("/*__DATA_DISFARCE__*/[]", str(list(disfarce_counts.values()))) \
                                .replace("/*__LABELS_PADROES__*/[]", str(list(padrao_counts.keys()))) \
                                .replace("/*__DATA_PADROES__*/[]", str(list(padrao_counts.values()))) \
                                .replace("/*__LABELS_BAIRROS__*/[]", str(list(top_bairros.keys()))) \
                                .replace("/*__DATA_BAIRROS__*/[]", str(list(top_bairros.values()))) \
                                .replace("<!--__OPTIONS_PADRAO__-->", opcoes_padrao_html) \
                                .replace("<!--__OPTIONS_TAG__-->", "".join(f'<option value="{t}">{t}</option>' for t in todas_tags)) \
                                .replace("<!--__OPTIONS_SERIE__-->", "".join(f'<option value="{s["titulo"]}">{s["titulo"]} ({s["total_ocorrencias"]} BOs)</option>' for s in series[:40])) \
                                .replace("<!--__OPTIONS_COACAO__-->", "".join(f'<option value="{k}">{k}</option>' for k in coacao_counts.keys())) \
                                .replace("<!--__OPTIONS_LOCOMOCAO__-->", "".join(f'<option value="{k}">{k}</option>' for k in locomocao_counts.keys()))

    with open(caminho_saida, "w", encoding="utf-8") as f:
        f.write(html_content)
    print(f"\n🌐 Dashboard Interativo de Inteligência Taxonômica gerado com sucesso: {caminho_saida}")


def principal():
    print("=" * 75)
    print("   MOTOR DE INTELIGÊNCIA CRIMINAL CVP | TAXONOMIA PROFUNDA DE ROUBOS")
    print("=" * 75)

    pasta_atual = Path(__file__).parent
    
    # Inicializa Taxonomia
    caminho_dic = pasta_atual / "dicionario1.json"
    taxonomia = TaxonomiaCriminalCVP(caminho_dic)

    # Checa linha de comando primeiro ou seleciona base automaticamente
    if len(sys.argv) > 1:
        caminho_entrada = Path(sys.argv[1])
        print(f"📂 Lendo base informada por linha de comando: {caminho_entrada.name}")
        if ExtratorTabelaPowerBI and ("MAPA" in str(caminho_entrada).upper() or "TURNO" in str(caminho_entrada).upper() or "POWER" in str(caminho_entrada).upper()):
            extrator = ExtratorTabelaPowerBI(str(caminho_entrada))
            df = extrator.extrair_dataframe()
        else:
            df = pd.read_excel(caminho_entrada)
    else:
        # Pega de forma inteligente a base prioritária ou limpa mais recente
        arquivo_novo2 = pasta_atual / "MAPA DE OCORRÊNCIAS POR TURNO2.xlsx"
        arquivo_limpo = pasta_atual / "TABELA_LIMPA_MAPA DE OCORRÊNCIAS POR TURNO cvp.xlsx"
        arquivo_bruto = pasta_atual / "MAPA DE OCORRÊNCIAS POR TURNO cvp.xlsx"

        if arquivo_novo2.exists():
            caminho_entrada = arquivo_novo2
            print(f"📂 Lendo base de ocorrências identificada: {caminho_entrada.name}")
            if ExtratorTabelaPowerBI:
                extrator = ExtratorTabelaPowerBI(str(caminho_entrada))
                df = extrator.extrair_dataframe()
            else:
                df = pd.read_excel(caminho_entrada)
        elif arquivo_limpo.exists():
            caminho_entrada = arquivo_limpo
            print(f"📂 Lendo base limpa: {caminho_entrada.name}")
            df = pd.read_excel(caminho_entrada)
        elif arquivo_bruto.exists():
            caminho_entrada = arquivo_bruto
            print(f"📂 Lendo base bruta original: {caminho_entrada.name}")
            if ExtratorTabelaPowerBI:
                extrator = ExtratorTabelaPowerBI(str(caminho_entrada))
                df = extrator.extrair_dataframe()
            else:
                df = pd.read_excel(caminho_entrada)
        elif (pasta_atual / "dados_exemplo" / "ocorrencias_exemplo.xlsx").exists():
            caminho_entrada = pasta_atual / "dados_exemplo" / "ocorrencias_exemplo.xlsx"
            print(f"📂 Lendo base sintética de demonstração: {caminho_entrada.name}")
            df = pd.read_excel(caminho_entrada)
        else:
            print("❌ Nenhum arquivo de ocorrências CVP encontrado. Execute 'python gerar_base_exemplo.py' para criar a base de demonstração ou informe o caminho da sua planilha.")
            return

    print(f"✅ Base carregada com {len(df)} ocorrências. Mapeando vetor taxonômico multi-rótulo...")

    extrator_tax = ExtratorTaxonomicoCVP(taxonomia)
    reconhecedor = ReconhecedorConceitosMO(pasta_atual / "modus_operandi_descricoes.py")
    novas_colunas = []

    for idx, row in df.iterrows():
        dados_mo = extrator_tax.analisar_registro(row, reconhecedor)
        novas_colunas.append(dados_mo)

    df_tax = pd.DataFrame(novas_colunas)
    df_enriquecido = pd.concat([df.reset_index(drop=True), df_tax.reset_index(drop=True)], axis=1)

    print("\n🔍 Detectando Séries Criminais via Correlação Taxonômica Profunda...")
    series_criminais = DetectorSeriesTaxonomicas.detectar(df_enriquecido, min_bos=3)
    print(f"🚨 {len(series_criminais)} séries criminais suspeitas foram identificadas no território.")

    if series_criminais:
        print("\n" + "-" * 75)
        print("🔥 DESTAQUE: TOP 3 SÉRIES CRIMINAIS POR SIMILARIDADE DE M.O. TAXONÔMICO")
        print("-" * 75)
        for s in series_criminais[:3]:
            print(f"👉 {s['titulo']}")
            print(f"   🚗 Placas Conectadas: {s['placas_conectadas']}")
            print(f"   🗣️ Vulgos Citados: {s['vulgos_citados']}")
            print(f"   🔎 Peculiaridades Fisionômicas: {s['sinais_fisionomicos_notados']}")
            bo_amostra = ", ".join([b['bo'] for b in s['lista_bos'][:5]])
            print(f"   📑 BOs da Série: {bo_amostra}...\n")

    # Salva exatamente 1 Planilha Enriquecida universal
    arquivo_excel_saida = pasta_atual / "INTELIGENCIA_CVP_TAXONOMIA.xlsx"
    df_enriquecido.to_excel(arquivo_excel_saida, index=False)
    print(f"💾 Planilha Taxonômica Enriquecida salva em: {arquivo_excel_saida}")

    # Salva exatamente 1 Dashboard HTML Interativo universal
    arquivo_html_saida = pasta_atual / "painel_inteligencia_roubos_cvp.html"
    gerar_painel_html(df_enriquecido, series_criminais, taxonomia, arquivo_html_saida, reconhecedor)

    print("-" * 75)
    print("🏆 Processamento de Inteligência concluído! Abra o painel HTML ou a planilha para consulta.")


if __name__ == "__main__":
    principal()
