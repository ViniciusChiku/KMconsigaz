"""
Engine de Auditoria de KM / Deslocamento - Consigaz
Cruza a planilha de fechamento com o relatório Totvs,
agrupa todas as OSs e KMs por dia, calcula automaticamente a quilometragem
rodoviária real (via IBGE + OSRM) e gera links infalíveis do Google Maps.
"""

import io
import os
import re
import json
import math
import itertools
import unicodedata
import urllib.parse
import urllib.request
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, date
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

try:
    import msoffcrypto
except ImportError:
    msoffcrypto = None

# Tabela Oficial de Endereços por Base - Consigaz
ENDERECOS_BASES_DETALHADOS = {
    1: {"sigla": "BRU", "uf": "SP", "cidade_ibge": "BARUERI", "cidade": "Barueri/SP", "endereco": "RUA JOSE PEREIRA SOBRINHO, 485 - BARUERI/SP"},
    2: {"sigla": "PLN", "uf": "SP", "cidade_ibge": "PAULINIA", "cidade": "Paulínia/SP", "endereco": "RUA EITOR VALENTINO DE SOUZA, 337 - PAULINA/SP"},
    3: {"sigla": "SVC", "uf": "SP", "cidade_ibge": "SAO VICENTE", "cidade": "São Vicente/SP", "endereco": "AV. MANOEL DE ABREU, 790 QD 108 – SÃO VICENTE/SP"},
    4: {"sigla": "SJC", "uf": "SP", "cidade_ibge": "SAO JOSE DOS CAMPOS", "cidade": "São José dos Campos/SP", "endereco": "SÃO JOSÉ DOS CAMPOS/SP"},
    5: {"sigla": "CAR", "uf": "ES", "cidade_ibge": "CARIACICA", "cidade": "Cariacica/ES", "endereco": "ROD GOVERNADOR MARIO COVAS 1941, 7161 - CARIACICA/ES"},
    6: {"sigla": "CAN", "uf": "RS", "cidade_ibge": "CANOAS", "cidade": "Canoas/RS", "endereco": "RUA ANTONIO FREDERICO OZANAN, 1901 - CANOAS/RS"},
    7: {"sigla": "SNC", "uf": "GO", "cidade_ibge": "SENADOR CANEDO", "cidade": "Senador Canedo/GO", "endereco": "AV PROGRESSO, SN - SENADOR CANEDO/GO"},
    8: {"sigla": "MAU", "uf": "SP", "cidade_ibge": "MAUA", "cidade": "Mauá/SP", "endereco": "RUA VITORIA PERDAO PETIGROSSO, 115 - MAUA/SP"},
    9: {"sigla": "DQX", "uf": "RJ", "cidade_ibge": "DUQUE DE CAXIAS", "cidade": "Duque de Caxias/RJ", "endereco": "RUA FREI CANECA, 407 - DUQUE DE CAXIAS/RJ"},
    10: {"sigla": "ARA", "uf": "PR", "cidade_ibge": "ARAUCARIA", "cidade": "Araucária/PR", "endereco": "R DOUTOR JOSE CZAKI, 320 - ARAUCARA/PR"},
    11: {"sigla": "RIB", "uf": "SP", "cidade_ibge": "RIBEIRAO PRETO", "cidade": "Ribeirão Preto/SP", "endereco": "ROD ALEXANDRE BALBO, SN - RIBEIRÃO PRETO/SP"},
    13: {"sigla": "UBR", "uf": "MG", "cidade_ibge": "UBERLANDIA", "cidade": "Uberlândia/MG", "endereco": "R WANDELVART FARIA MARQUEZ, 500 - UBERLANDIA/MG"},
    14: {"sigla": "BRA", "uf": "DF", "cidade_ibge": "BRASILIA", "cidade": "Brasília/DF", "endereco": "ST SIN (SETOR DE INFLAMÁVEIS), SN - BRASILIA/DF"},
    15: {"sigla": "BTM", "uf": "MG", "cidade_ibge": "BETIM", "cidade": "Betim/MG", "endereco": "ROD BR-381 FERNAO DIAS, S/N, SALA A KM 485 - BETIM/MG"},
    17: {"sigla": "PTB", "uf": "SC", "cidade_ibge": "PORTO BELO", "cidade": "Porto Belo/SC", "endereco": "ROD BR 101, S/N, SERTÃO DE SANTA LUZIA - PORTO BELO/SC"},
    18: {"sigla": "JDS", "uf": "PR", "cidade_ibge": "JANDAIA DO SUL", "cidade": "Jandaia do Sul/PR", "endereco": "RUA JOAO ORTEGA SANCHES, 65 - JANDAIA DO SUL/PR"}
}

ENDERECOS_BASES = {}
OPCOES_BASES_FORMATADAS = {}

for num, dados in ENDERECOS_BASES_DETALHADOS.items():
    label = f"Base {num} - {dados['sigla']} ({dados['cidade']})"
    ENDERECOS_BASES[dados['sigla']] = dados['endereco']
    ENDERECOS_BASES[str(num)] = dados['endereco']
    OPCOES_BASES_FORMATADAS[label] = {
        "numero": num,
        "sigla": dados['sigla'],
        "uf": dados['uf'],
        "cidade_ibge": dados['cidade_ibge'],
        "endereco": dados['endereco']
    }

# Carrega base de coordenadas dos 5.571 municípios brasileiros (IBGE)
_MAPA_MUNICIPIOS = None


def carregar_mapa_municipios():
    global _MAPA_MUNICIPIOS
    if _MAPA_MUNICIPIOS is not None:
        return _MAPA_MUNICIPIOS
    caminho = os.path.join(os.path.dirname(os.path.abspath(__file__)), "municipios_br.json")
    if os.path.exists(caminho):
        try:
            with open(caminho, "r", encoding="utf-8") as f:
                _MAPA_MUNICIPIOS = json.load(f)
                return _MAPA_MUNICIPIOS
        except Exception:
            pass
    _MAPA_MUNICIPIOS = {}
    return _MAPA_MUNICIPIOS


def normalizar_texto_sem_acento(txt):
    if not txt:
        return ""
    s = str(txt).strip().upper()
    return "".join(c for c in unicodedata.normalize("NFD", s) if unicodedata.category(c) != "Mn")


def obter_info_base(codigo_base):
    cod = str(codigo_base).strip().upper()
    for num, d in ENDERECOS_BASES_DETALHADOS.items():
        if cod == d["sigla"] or cod == str(num):
            return d
    return ENDERECOS_BASES_DETALHADOS[6]


def obter_coordenada_cidade(cidade, uf_padrao="RS"):
    muns = carregar_mapa_municipios()
    cid_norm = normalizar_texto_sem_acento(cidade)
    if not cid_norm or cid_norm == "-":
        return None
    uf_norm = normalizar_texto_sem_acento(uf_padrao) or "RS"

    # 1. Busca exata Cidade|UF
    chave = f"{cid_norm}|{uf_norm}"
    if chave in muns:
        return muns[chave]

    # 2. Tenta correções comuns de grafia e abreviações (ex: SJC -> SAO JOSE DOS CAMPOS, SBC -> SAO BERNARDO DO CAMPO)
    apelidos = {
        "PAULINA": "PAULINIA",
        "ARAUCARA": "ARAUCARIA",
        "SANTANA DO LIVRAMENTO": "SANT'ANA DO LIVRAMENTO",
        "ELDORADO DO SUL": "ELDORADO DO SUL",
        "XANGRI-LA": "XANGRI-LA",
        "XANGRILA": "XANGRI-LA",
        "SJC": "SAO JOSE DOS CAMPOS",
        "S J DOS CAMPOS": "SAO JOSE DOS CAMPOS",
        "S.J. DOS CAMPOS": "SAO JOSE DOS CAMPOS",
        "S. J. DOS CAMPOS": "SAO JOSE DOS CAMPOS",
        "SJ DOS CAMPOS": "SAO JOSE DOS CAMPOS",
        "S.J.CAMPOS": "SAO JOSE DOS CAMPOS",
        "SJ CAMPOS": "SAO JOSE DOS CAMPOS",
        "SBC": "SAO BERNARDO DO CAMPO",
        "S B DO CAMPO": "SAO BERNARDO DO CAMPO",
        "S.B. DO CAMPO": "SAO BERNARDO DO CAMPO",
        "S. B. DO CAMPO": "SAO BERNARDO DO CAMPO",
        "SB DO CAMPO": "SAO BERNARDO DO CAMPO",
        "S.B.CAMPO": "SAO BERNARDO DO CAMPO",
        "SAO BERNARDO": "SAO BERNARDO DO CAMPO",
        "SCS": "SAO CAETANO DO SUL",
        "S C DO SUL": "SAO CAETANO DO SUL",
        "S.C. DO SUL": "SAO CAETANO DO SUL",
        "SAO CAETANO": "SAO CAETANO DO SUL",
        "STO ANDRE": "SANTO ANDRE",
        "STO. ANDRE": "SANTO ANDRE",
        "S. ANDRE": "SANTO ANDRE",
        "S ANDRE": "SANTO ANDRE",
        "SP": "SAO PAULO",
        "S. PAULO": "SAO PAULO",
        "S PAULO": "SAO PAULO",
        "S.PAULO": "SAO PAULO",
        "MOGI": "MOGI DAS CRUZES",
        "MOGI CRUZES": "MOGI DAS CRUZES",
        "POA": "PORTO ALEGRE",
        "P. ALEGRE": "PORTO ALEGRE",
        "P ALEGRE": "PORTO ALEGRE",
        "NH": "NOVO HAMBURGO",
        "N. HAMBURGO": "NOVO HAMBURGO",
        "N HAMBURGO": "NOVO HAMBURGO",
        "CAXIAS": "CAXIAS DO SUL",
        "BENTO": "BENTO GONCALVES",
        "BH": "BELO HORIZONTE",
        "RJ": "RIO DE JANEIRO",
        "BSB": "BRASILIA",
        "CTBA": "CURITIBA",
        "CWB": "CURITIBA",
        "RIBEIRAO": "RIBEIRAO PRETO",
        "SJRP": "SAO JOSE DO RIO PRETO",
        "S.J. RIO PRETO": "SAO JOSE DO RIO PRETO",
        "SAO JOSE RIO PRETO": "SAO JOSE DO RIO PRETO",
        "EMBU": "EMBU DAS ARTES",
        "FERRAZ": "FERRAZ DE VASCONCELOS",
        "ITAQUA": "ITAQUAQUECETUBA",
        "TABOAO": "TABOAO DA SERRA",
        "SANTANA PARNAIBA": "SANTANA DE PARNAIBA",
        "RIB. PIRES": "RIBEIRAO PIRES",
        "S. VICENTE": "SAO VICENTE",
        "S VICENTE": "SAO VICENTE",
        "PRAIA GDE": "PRAIA GRANDE",
        "S. ROQUE": "SAO ROQUE",
        "BRAGANCA": "BRAGANCA PAULISTA",
        "DUQUE CAXIAS": "DUQUE DE CAXIAS",
        "CAMPO LIMPO": "CAMPO LIMPO PAULISTA",
        "V. PAULISTA": "VARZEA PAULISTA"
    }
    if cid_norm in apelidos and f"{apelidos[cid_norm]}|{uf_norm}" in muns:
        return muns[f"{apelidos[cid_norm]}|{uf_norm}"]

    # 3. Busca parcial na mesma UF
    for k, coord in muns.items():
        nome_m, uf_m = k.split("|")
        if uf_m == uf_norm and (cid_norm in nome_m or nome_m in cid_norm):
            return coord

    # 4. Busca em qualquer UF se o nome for único
    for k, coord in muns.items():
        nome_m, _ = k.split("|")
        if nome_m == cid_norm:
            return coord

    return None


def haversine_dist(c1, c2):
    r = 6371.0
    p1, p2 = math.radians(c1[0]), math.radians(c2[0])
    dp = math.radians(c2[0] - c1[0])
    dl = math.radians(c2[1] - c1[1])
    a = math.sin(dp/2)**2 + math.cos(p1)*math.cos(p2)*math.sin(dl/2)**2
    return 2 * r * math.asin(math.sqrt(a))


def obter_matriz_distancias_haversine(coords):
    n = len(coords)
    matrix = [[0.0]*n for _ in range(n)]
    for i in range(n):
        for j in range(i+1, n):
            d = haversine_dist(coords[i], coords[j]) * 1.28
            matrix[i][j] = d
            matrix[j][i] = d
    return matrix


def obter_matriz_distancias_osrm(coords):
    """
    Gera a matriz completa de distâncias rodoviárias entre todos os pontos via OSRM Table API.
    Se a API falhar ou estiver offline, usa a distância geodésica com fator rodoviário (1.28).
    """
    n = len(coords)
    if n <= 1:
        return [[0.0]]
    coords_str = ";".join(f"{c[1]:.5f},{c[0]:.5f}" for c in coords)
    url = f"http://router.project-osrm.org/table/v1/driving/{coords_str}?annotations=distance"
    try:
        req = urllib.request.Request(url, headers={"User-Agent": "ConsigazAuditoriaKM/3.0"})
        with urllib.request.urlopen(req, timeout=4) as r:
            data = json.loads(r.read().decode())
            if "distances" in data and len(data["distances"]) == n:
                mat = []
                for row in data["distances"]:
                    r_km = []
                    for val in row:
                        r_km.append(round(val / 1000.0, 1) if val is not None else 0.0)
                    mat.append(r_km)
                return mat
    except Exception:
        pass
    return obter_matriz_distancias_haversine(coords)


def encontrar_maior_circuito(matrix):
    """
    Dado que o índice 0 é a Base Consigaz (Início e Fim):
    Encontra a permutação dos pontos intermediários (1..n-1) que MAXIMIZA
    a distância total do circuito rodoviário (Max-TSP).
    Retorna (melhor_ordem_intermediarios, maior_distancia).
    """
    n = len(matrix)
    if n <= 2:
        return list(range(1, n)), (matrix[0][1] + matrix[1][0]) if n == 2 else 0.0

    intermed = list(range(1, n))
    melhor_ordem = None
    maior_dist = -1.0

    if len(intermed) <= 7:
        for perm in itertools.permutations(intermed):
            seq = [0] + list(perm) + [0]
            d = sum(matrix[seq[i]][seq[i+1]] for i in range(len(seq)-1))
            if d > maior_dist:
                maior_dist = d
                melhor_ordem = list(perm)
    else:
        # Heurística rápida de maior distância para rotas com muitas cidades
        restantes = set(intermed)
        atual = [0]
        while restantes:
            melhor_p = None
            melhor_pos = None
            maior_ganho = -1.0
            for p in restantes:
                for pos in range(1, len(atual) + 1):
                    cand = atual[:pos] + [p] + atual[pos:] + [0]
                    d_cand = sum(matrix[cand[i]][cand[i+1]] for i in range(len(cand)-1))
                    if d_cand > maior_ganho:
                        maior_ganho = d_cand
                        melhor_p = p
                        melhor_pos = pos
            atual.insert(melhor_pos, melhor_p)
            restantes.remove(melhor_p)
        melhor_ordem = atual[1:]
        seq = [0] + melhor_ordem + [0]
        maior_dist = sum(matrix[seq[i]][seq[i+1]] for i in range(len(seq)-1))

    return melhor_ordem, round(maior_dist, 1)


def encontrar_maior_caminho(matrix, start_idx=0, end_idx=None):
    """
    Encontra a sequência de pontos intermediários que MAXIMIZA a distância
    entre start_idx e end_idx.
    """
    n = len(matrix)
    if end_idx is None:
        end_idx = n - 1
    if start_idx == end_idx:
        return encontrar_maior_circuito(matrix)

    intermed = [i for i in range(n) if i != start_idx and i != end_idx]
    if not intermed:
        return [], matrix[start_idx][end_idx]

    if len(intermed) <= 7:
        maior_dist = -1.0
        melhor_ordem = None
        for perm in itertools.permutations(intermed):
            seq = [start_idx] + list(perm) + [end_idx]
            d = sum(matrix[seq[i]][seq[i+1]] for i in range(len(seq)-1))
            if d > maior_dist:
                maior_dist = d
                melhor_ordem = list(perm)
        return melhor_ordem, round(maior_dist, 1)
    else:
        restantes = set(intermed)
        atual = [start_idx]
        while restantes:
            melhor_p = None
            melhor_pos = None
            maior_ganho = -1.0
            for p in restantes:
                for pos in range(1, len(atual) + 1):
                    cand = atual[:pos] + [p] + atual[pos:] + [end_idx]
                    d_cand = sum(matrix[cand[i]][cand[i+1]] for i in range(len(cand)-1))
                    if d_cand > maior_ganho:
                        maior_ganho = d_cand
                        melhor_p = p
                        melhor_pos = pos
            atual.insert(melhor_pos, melhor_p)
            restantes.remove(melhor_p)
        melhor_ordem = atual[1:]
        seq = [start_idx] + melhor_ordem + [end_idx]
        maior_dist = sum(matrix[seq[i]][seq[i+1]] for i in range(len(seq)-1))
        return melhor_ordem, round(maior_dist, 1)


def calcular_rota_osrm_por_cidades(cidade_base, uf_base, lista_cidades_dia, qtd_enderecos_distintos=1):
    """
    Calcula a quilometragem rodoviária real buscando a MAIOR rota possível (Max-TSP)
    partindo da cidade da Base Consigaz, passando por todas as cidades visitadas no dia
    e retornando à Base, mantendo a Base sempre no início e no fim.
    """
    coord_base = obter_coordenada_cidade(cidade_base, uf_base)
    if not coord_base:
        return {
            "km_estrada": 0.0,
            "km_urbano": 0.0,
            "km_total_estimado": 0.0,
            "cidades_ordenadas": lista_cidades_dia,
            "sequencia_formatada": " ➔ ".join([cidade_base] + lista_cidades_dia + [cidade_base])
        }

    coords = [coord_base]
    nomes = [f"{cidade_base.title()} - {uf_base}"]

    for cid in lista_cidades_dia:
        c_limpa = str(cid or "").strip()
        if not c_limpa or c_limpa == "-":
            continue
        coord_c = obter_coordenada_cidade(c_limpa, uf_base)
        if coord_c:
            # Se for na própria cidade da base, não precisa adicionar ponto interurbano duplicado
            if abs(coord_c[0] - coord_base[0]) < 0.001 and abs(coord_c[1] - coord_base[1]) < 0.001:
                continue
            if coord_c not in coords:
                coords.append(coord_c)
                nomes.append(f"{c_limpa.title()} - {uf_base}")

    # Se todas as visitas foram dentro da própria cidade da Base
    if len(coords) == 1:
        km_urb = round(max(12.0, qtd_enderecos_distintos * 4.5), 1)
        return {
            "km_estrada": 0.0,
            "km_urbano": km_urb,
            "km_total_estimado": km_urb,
            "cidades_ordenadas": [f"{cidade_base.title()} - {uf_base}"],
            "sequencia_formatada": f"{cidade_base.title()} (Deslocamento Urbano Local)"
        }

    km_estrada = 0.0
    cidades_ord = nomes[1:]
    seq_completa = nomes + [nomes[0]]

    if len(coords) == 2:
        # Apenas 1 cidade fora da base: Base -> Cidade 1 -> Base
        cidades_ord = [nomes[1]]
        seq_completa = [nomes[0], nomes[1], nomes[0]]
        coords_max = [coords[0], coords[1], coords[0]]
        s_coords = ";".join(f"{c[1]:.5f},{c[0]:.5f}" for c in coords_max)
        url_route = f"http://router.project-osrm.org/route/v1/driving/{s_coords}?overview=false"
        try:
            req = urllib.request.Request(url_route, headers={"User-Agent": "ConsigazAuditoriaKM/3.0"})
            with urllib.request.urlopen(req, timeout=4) as resp:
                data = json.loads(resp.read().decode())
                if data.get("routes"):
                    km_estrada = round(data["routes"][0]["distance"] / 1000.0, 1)
        except Exception:
            pass
        if km_estrada <= 0.0:
            d = haversine_dist(coords[0], coords[1]) * 1.28 * 2.0
            km_estrada = round(d, 1)

    elif len(coords) >= 3:
        # 2 ou mais cidades fora da base: calcula a MAIOR rota possível (Max-TSP)
        mat = obter_matriz_distancias_osrm(coords)
        melhor_ordem, dist_est = encontrar_maior_circuito(mat)
        
        cidades_ord = [nomes[i] for i in melhor_ordem]
        seq_completa = [nomes[0]] + cidades_ord + [nomes[0]]
        
        # Consulta OSRM Route na sequência exata da MAIOR rota
        ordem_completa = [0] + melhor_ordem + [0]
        coords_max = [coords[i] for i in ordem_completa]
        s_coords = ";".join(f"{c[1]:.5f},{c[0]:.5f}" for c in coords_max)
        url_route = f"http://router.project-osrm.org/route/v1/driving/{s_coords}?overview=false"
        try:
            req = urllib.request.Request(url_route, headers={"User-Agent": "ConsigazAuditoriaKM/3.0"})
            with urllib.request.urlopen(req, timeout=5) as resp:
                data = json.loads(resp.read().decode())
                if data.get("routes"):
                    km_estrada = round(data["routes"][0]["distance"] / 1000.0, 1)
        except Exception:
            pass
            
        if km_estrada <= 0.0:
            km_estrada = round(dist_est, 1)

    # Deslocamento urbano interno entre as ruas visitadas dentro das cidades (~2.5 km por endereço distinto visitado)
    km_urbano = round(max(4.0, qtd_enderecos_distintos * 2.5), 1)
    km_total = round(km_estrada + km_urbano, 1)

    return {
        "km_estrada": km_estrada,
        "km_urbano": km_urbano,
        "km_total_estimado": km_total,
        "cidades_ordenadas": cidades_ord,
        "sequencia_formatada": " ➔ ".join(n.split(" - ")[0] for n in seq_completa)
    }


_GEOCODE_CACHE = {}


def extrair_cidade_do_endereco(end_str, uf_padrao="RS"):
    """Extrai o nome do município a partir de strings como 'Rua XYZ, 123, Caxias Do Sul - RS'."""
    if not end_str or str(end_str).strip() in ["", "-", "None"]:
        return ""
    s = str(end_str).strip()
    partes = s.split(",")
    candidata = partes[-1] if len(partes) > 1 else s
    candidata = re.sub(r'-\s*[A-Z]{2}\b', '', candidata, flags=re.IGNORECASE)
    candidata = re.sub(r'/[A-Z]{2}\b', '', candidata, flags=re.IGNORECASE)
    # Se sobrou "115 - MAUA" ou "SN - RIBEIRAO PRETO", extrai apenas o trecho após o hífen
    m_num_cid = re.match(r'^\s*(?:\d+|S/?N|KM\s*\d+)\s*[-–]\s*(.+)$', candidata, flags=re.IGNORECASE)
    if m_num_cid:
        candidata = m_num_cid.group(1)
    candidata = re.sub(r'\b' + re.escape(uf_padrao) + r'\b', '', candidata, flags=re.IGNORECASE).strip(" -/.,")
    return candidata.strip()


def _geocodificar_arcgis_rua(endereco_str, uf_padrao="RS"):
    """
    Geocodifica o endereço exato da rua via ArcGIS World Geocoder (gratuito, sem chave, alta precisão no Brasil).
    Retorna (lat, lon, score) ou None em caso de falha.
    """
    try:
        q_str = str(endereco_str).strip()
        if "BRASIL" not in q_str.upper() and "BRAZIL" not in q_str.upper():
            q_str = f"{q_str}, Brasil"
        q = urllib.parse.quote(q_str)
        url = (
            "https://geocode.arcgis.com/arcgis/rest/services/World/GeocodeServer/"
            f"findAddressCandidates?SingleLine={q}&countryCode=BRA&f=json&maxLocations=1"
        )
        req = urllib.request.Request(url, headers={"User-Agent": "ConsigazAuditoriaKM/3.1"})
        with urllib.request.urlopen(req, timeout=4) as resp:
            data = json.loads(resp.read().decode())
            cands = data.get("candidates", [])
            if cands:
                score = float(cands[0].get("score", 0))
                loc = cands[0].get("location", {})
                lat = float(loc.get("y", 0))
                lon = float(loc.get("x", 0))
                # Valida se a coordenada cai dentro do território brasileiro
                if score >= 70.0 and (-34.5 <= lat <= 6.0) and (-74.5 <= lon <= -34.0):
                    return (lat, lon, score)
    except Exception:
        pass
    return None


def geocodificar_endereco_rua(endereco_str, uf_padrao="RS"):
    """
    Resolve coordenadas exatas da RUA usando ArcGIS World Geocoder com validação geográfica
    e fallback automático para a base oficial do IBGE (centro do município).
    Usa cache em memória para não repetir consultas.
    """
    if not endereco_str or str(endereco_str).strip() in ["", "-", "None"]:
        return None
    s = str(endereco_str).strip()
    chave = f"{s}|{uf_padrao}".upper()
    if chave in _GEOCODE_CACHE:
        return _GEOCODE_CACHE[chave]

    cidade_nome = extrair_cidade_do_endereco(s, uf_padrao)
    coord_ibge = obter_coordenada_cidade(cidade_nome, uf_padrao) if cidade_nome else None

    # Só consulta geocodificação de rua se o endereço tiver mais do que apenas o nome da cidade
    tem_rua = ("," in s) or (len(s) > len(cidade_nome or "") + 6)
    coord_final = None

    if tem_rua:
        res_arc = _geocodificar_arcgis_rua(s, uf_padrao)
        if res_arc:
            lat, lon, score = res_arc
            if coord_ibge:
                dist_centro = haversine_dist((lat, lon), coord_ibge)
                # Aceita a rua se estiver dentro da região da cidade (<= 65 km) ou se o match for quase perfeito (>= 92)
                if dist_centro <= 65.0 or score >= 92.0:
                    coord_final = (lat, lon)
            else:
                coord_final = (lat, lon)

    if coord_final is None and coord_ibge is not None:
        coord_final = (coord_ibge[0], coord_ibge[1])

    _GEOCODE_CACHE[chave] = coord_final
    return coord_final


def pre_geocodificar_enderecos(lista_enderecos, uf_padrao="RS", max_workers=8):
    """
    Geocodifica uma lista de endereços em paralelo (8 threads simultâneas)
    para manter o processamento rápido (~1-2s por dia) com precisão de rua.
    """
    pendentes = []
    vistos = set()
    for end in lista_enderecos:
        if not end or str(end).strip() in ["", "-", "None"]:
            continue
        s = str(end).strip()
        chave = f"{s}|{uf_padrao}".upper()
        if chave not in _GEOCODE_CACHE and chave not in vistos:
            vistos.add(chave)
            pendentes.append(s)

    if not pendentes:
        return

    with ThreadPoolExecutor(max_workers=min(max_workers, len(pendentes))) as ex:
        list(ex.map(lambda e: geocodificar_endereco_rua(e, uf_padrao), pendentes))


def calcular_km_trechos_por_ruas(trechos_obj, base_endereco, uf_base="RS"):
    """
    Calcula a quilometragem rodoviária passando pelas RUAS exatas de cada trecho
    (geocodificadas em paralelo via ArcGIS + fallback IBGE), garantindo a MAIOR rota
    possível (Max-TSP) com a Base mantida no início e no fim.
    """
    todos_trechos = trechos_obj.get("todos_trechos", [])
    if not todos_trechos:
        return 0.0, []

    # Pré-geocodifica todos os endereços de todos os trechos em paralelo
    todos_pontos_raw = [base_endereco]
    for t in todos_trechos:
        todos_pontos_raw.append(t.get("origem", base_endereco))
        todos_pontos_raw.extend(t.get("paradas", []))
        todos_pontos_raw.append(t.get("destino", base_endereco))
    pre_geocodificar_enderecos(todos_pontos_raw, uf_padrao=uf_base)

    soma_total_ruas = 0.0
    detalhes_trechos = []

    for idx, t in enumerate(todos_trechos, 1):
        paradas_t = [p for p in t.get("paradas", [])]
        origem_str = t.get("origem", base_endereco)
        destino_str = t.get("destino", base_endereco)
        pontos_str = [origem_str] + paradas_t + [destino_str]

        coords_trecho = []
        qtd_mesmo_ponto_fallback = 0
        end_anterior = None

        for p_str in pontos_str:
            coord = geocodificar_endereco_rua(p_str, uf_base)
            if not coord:
                continue
            if coords_trecho and haversine_dist(coords_trecho[-1], coord) < 0.05:
                # Se eram endereços diferentes que caíram no mesmo centroide IBGE, soma pequeno deslocamento urbano
                if end_anterior and str(p_str).strip().upper() != str(end_anterior).strip().upper():
                    qtd_mesmo_ponto_fallback += 1
            else:
                coords_trecho.append(coord)
            end_anterior = p_str

        # Garante que o destino esteja representado no final
        dest_coord = geocodificar_endereco_rua(destino_str, uf_base)
        if dest_coord and (not coords_trecho or haversine_dist(coords_trecho[-1], dest_coord) >= 0.05):
            coords_trecho.append(dest_coord)

        km_este_trecho = 0.0

        if len(coords_trecho) == 2:
            s_coords = ";".join(f"{c[1]:.5f},{c[0]:.5f}" for c in coords_trecho)
            url_route = f"http://router.project-osrm.org/route/v1/driving/{s_coords}?overview=false"
            try:
                req = urllib.request.Request(url_route, headers={"User-Agent": "ConsigazAuditoriaKM/3.1"})
                with urllib.request.urlopen(req, timeout=4) as resp:
                    data = json.loads(resp.read().decode())
                    if data.get("routes"):
                        km_este_trecho = data["routes"][0]["distance"] / 1000.0
            except Exception:
                pass
        elif len(coords_trecho) > 2:
            is_circuito = haversine_dist(coords_trecho[0], coords_trecho[-1]) < 0.1
            if is_circuito:
                # Remove a duplicata da Base no final antes de montar a matriz Max-TSP
                coords_base_unica = coords_trecho[:-1]
                if len(coords_base_unica) == 2:
                    ordem_indices = [0, 1, 0]
                    d_est = haversine_dist(coords_base_unica[0], coords_base_unica[1]) * 2.0 * 1.28
                    coords_ref = coords_base_unica
                else:
                    mat_trecho = obter_matriz_distancias_osrm(coords_base_unica)
                    ordem_max, d_est = encontrar_maior_circuito(mat_trecho)
                    ordem_indices = [0] + ordem_max + [0]
                    coords_ref = coords_base_unica
            else:
                mat_trecho = obter_matriz_distancias_osrm(coords_trecho)
                ordem_max, d_est = encontrar_maior_caminho(mat_trecho, start_idx=0, end_idx=len(coords_trecho) - 1)
                ordem_indices = [0] + ordem_max + [len(coords_trecho) - 1]
                coords_ref = coords_trecho

            coords_max = [coords_ref[i] for i in ordem_indices]
            s_coords = ";".join(f"{c[1]:.5f},{c[0]:.5f}" for c in coords_max)
            url_route = f"http://router.project-osrm.org/route/v1/driving/{s_coords}?overview=false"
            try:
                req = urllib.request.Request(url_route, headers={"User-Agent": "ConsigazAuditoriaKM/3.1"})
                with urllib.request.urlopen(req, timeout=5) as resp:
                    data = json.loads(resp.read().decode())
                    if data.get("routes"):
                        km_este_trecho = data["routes"][0]["distance"] / 1000.0
            except Exception:
                pass
            if km_este_trecho <= 0.0:
                km_este_trecho = d_est

        # Fallback geodésico se OSRM estiver indisponível
        if km_este_trecho <= 0.0 and len(coords_trecho) >= 2:
            dist_reta = sum(haversine_dist(coords_trecho[i], coords_trecho[i+1]) for i in range(len(coords_trecho)-1))
            km_este_trecho = dist_reta * 1.28

        # Só adiciona estimativa urbana para pontos distintos que caíram no mesmo centroide IBGE
        km_urbano = qtd_mesmo_ponto_fallback * 3.5
        km_final_trecho = round(km_este_trecho + km_urbano, 1)

        t["km_calculado_ruas"] = km_final_trecho
        soma_total_ruas += km_final_trecho
        detalhes_trechos.append(km_final_trecho)

    return round(soma_total_ruas, 1), detalhes_trechos


def detectar_base_por_texto(texto):
    txt_norm = normalizar_texto_sem_acento(texto)
    if not txt_norm:
        return "CAN"

    siglas = {
        "BRU": "BRU", "PLN": "PLN", "SVC": "SVC", "SJC": "SJC",
        "CAR": "CAR", "CAN": "CAN", "SNC": "SNC", "MAU": "MAU",
        "DQX": "DQX", "ARA": "ARA", "RIB": "RIB", "RBP": "RIB",
        "UBR": "UBR", "BRA": "BRA", "BSB": "BRA", "BTM": "BTM",
        "PTB": "PTB", "JDS": "JDS"
    }
    palavras = re.findall(r'[A-Z]+', txt_norm)
    for p in palavras:
        if p in siglas:
            return siglas[p]

    cidades = [
        ("SAO JOSE DOS CAMPOS", "SJC"), ("S J DOS CAMPOS", "SJC"), ("SJCAMPOS", "SJC"),
        ("DUQUE DE CAXIAS", "DQX"), ("SENADOR CANEDO", "SNC"), ("RIBEIRAO PRETO", "RIB"),
        ("JANDAIA DO SUL", "JDS"), ("SAO VICENTE", "SVC"), ("PORTO BELO", "PTB"),
        ("UBERLANDIA", "UBR"), ("ARAUCARIA", "ARA"), ("ARAUCARA", "ARA"),
        ("CARIACICA", "CAR"), ("PAULINIA", "PLN"), ("PAULINA", "PLN"),
        ("BRASILIA", "BRA"), ("BARUERI", "BRU"), ("JANDAIA", "JDS"),
        ("CANEDO", "SNC"), ("CAXIAS", "DQX"), ("CANOAS", "CAN"),
        ("BETIM", "BTM"), ("MAUA", "MAU")
    ]
    frase = " " + " ".join(palavras) + " "
    for nome_cid, s_base in cidades:
        if f" {nome_cid} " in frase:
            return s_base

    return "CAN"


def obter_endereco_base(codigo_base):
    cod = str(codigo_base).strip().upper()
    if cod in ENDERECOS_BASES:
        return ENDERECOS_BASES[cod]
    for num, d in ENDERECOS_BASES_DETALHADOS.items():
        if cod == d["sigla"] or cod == str(num):
            return d["endereco"]
    return ENDERECOS_BASES.get("CAN", "RUA ANTONIO FREDERICO OZANAN, 1901 - CANOAS/RS")


def carregar_planilha_segura(file_source, senha="fechamento"):
    """
    Carrega arquivo Excel de arquivo físico ou stream em memória (UploadedFile).
    Tenta abrir direto e, se protegido, tenta as variações da senha oficial
    ('fechamento', 'FECHAMENTO', 'Fechamento', ou a senha informada).
    """
    if isinstance(file_source, str):
        with open(file_source, "rb") as f:
            conteudo = f.read()
    elif hasattr(file_source, "read"):
        conteudo = file_source.read()
        if hasattr(file_source, "seek"):
            file_source.seek(0)
    else:
        conteudo = file_source

    stream = io.BytesIO(conteudo)

    try:
        wb = openpyxl.load_workbook(stream, data_only=True)
        return wb
    except Exception:
        pass

    if msoffcrypto:
        senhas_teste = []
        if senha:
            for s in [senha, senha.upper(), senha.lower(), senha.capitalize(), "FECHAMENTO", "fechamento", "Fechamento"]:
                if s not in senhas_teste:
                    senhas_teste.append(s)
        else:
            senhas_teste = ["FECHAMENTO", "fechamento", "Fechamento"]

        for s_tentativa in senhas_teste:
            stream.seek(0)
            try:
                office_file = msoffcrypto.OfficeFile(stream)
                if office_file.is_encrypted():
                    decrypted = io.BytesIO()
                    office_file.load_key(password=s_tentativa)
                    office_file.decrypt(decrypted)
                    decrypted.seek(0)
                    return openpyxl.load_workbook(decrypted, data_only=True)
            except Exception:
                continue

    stream.seek(0)
    return openpyxl.load_workbook(stream, data_only=True)


def normalizar_data(valor):
    """Converte qualquer formato de data do Excel para string YYYY-MM-DD e datetime.date."""
    if valor is None or str(valor).strip() in ["", "-", "None", "00/01/1900"]:
        return None, None
    if isinstance(valor, datetime):
        d = valor.date()
        if d.year < 1910: return None, None
        return d.strftime("%Y-%m-%d"), d
    if isinstance(valor, date):
        if valor.year < 1910: return None, None
        return valor.strftime("%Y-%m-%d"), valor
    if isinstance(valor, (int, float)):
        try:
            dt = datetime.fromordinal(datetime(1899, 12, 30).toordinal() + int(valor))
            if dt.year < 1910: return None, None
            return dt.strftime("%Y-%m-%d"), dt.date()
        except Exception:
            pass
    s = str(valor).strip()
    if " " in s:
        s = s.split(" ")[0].strip()
    for fmt in ["%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%y"]:
        try:
            dt = datetime.strptime(s, fmt).date()
            if dt.year < 1910: return None, None
            return dt.strftime("%Y-%m-%d"), dt
        except Exception:
            pass
    return None, None


def limpar_endereco(endereco_bruto, bairro=None, cidade=None, uf=None, cep=None, uf_padrao="RS"):
    """
    Simplifica o endereço para evitar falhas no Google Maps:
    - Usa SEMPRE a UF correta da Base quando o Totvs não informar UF.
    - Remove Bairro e complementos prediais (AP, BL, Condomínio, Sala) que confundem o Google Maps.
    - Se o nome da rua estiver inválido/vazio, usa 'Cidade - UF'.
    """
    uf_str = str(uf).strip().upper() if uf and str(uf).strip() and str(uf).strip().upper() not in ["NONE", "0", "-"] else uf_padrao
    cidade_str = str(cidade).strip().title() if cidade and str(cidade).strip() and str(cidade).strip().upper() not in ["NONE", "0", "-"] else ""

    if not endereco_bruto or str(endereco_bruto).strip() in ["", "0", "None", "-"]:
        if cidade_str:
            return f"{cidade_str} - {uf_str}"
        return ""

    s = normalizar_texto_sem_acento(endereco_bruto)
    s = re.sub(r'\s+', ' ', s)

    # Remove duplicação no início como "R RUA " ou "AV AVENIDA "
    s = re.sub(r'^(?:R\.?\s+RUA\s+|AV\.?\s+AVENIDA\s+)', 'RUA ', s)

    # Corta complementos prediais
    padrao = r'[\s,]*(?:BLOCO|BL\s*\d*|APTO|APT|AP\s*\d*|TORRE|TR\s*\d*|CASA|CS\s*\d*|LT\s*\d*|LOTE|CONDOMINIO|COND\s|FASE\s*\d*|ANDAR|TERREO|SALA\s*\d*|LOJA\s*\d*).*$'
    s = re.sub(padrao, '', s, flags=re.IGNORECASE).strip().rstrip(' ,;.-')

    partes = s.split(',')
    rua = partes[0].strip()
    numero = ""
    if len(partes) > 1:
        resto = partes[1].strip()
        m_rep = re.match(r'^(\d+)\s+\1\b', resto)
        if m_rep:
            resto = resto[len(m_rep.group(1)):].strip()
        if not any(sn in resto.upper() for sn in ['S/N', 'SN', 'S/Nº', 'SEM NUMERO']):
            num = re.search(r'^\d+', resto)
            numero = num.group(0) if num else ""

    # Se a rua ficou genérica ("RUA", "AVENIDA", "CENTRO", etc.), usa direto a Cidade - UF para nunca dar erro no Google Maps
    if len(rua) <= 4 or rua in ["RUA", "AVENIDA", "AV", "ESTRADA", "RODOVIA", "CENTRO", "INTERIOR"]:
        if cidade_str:
            return f"{cidade_str} - {uf_str}"
        return ""

    if numero and numero not in ["0", "00", "SN", "S/N"]:
        end_rua = f"{rua.title()}, {numero}"
    else:
        end_rua = rua.title()

    # Sem o Bairro para evitar divergência de cadastro no Google Maps! Apenas Rua + Cidade - UF
    if cidade_str:
        return f"{end_rua}, {cidade_str} - {uf_str}"
    return f"{end_rua} - {uf_str}"


def extrair_todas_oss_fechamento(wb_fechamento):
    """
    Varre todas as abas da planilha de fechamento (MOTO, CARRO, ENGENHARIA, INSTALAÇÃO, etc.).
    """
    itens_km = []
    todas_oss_fechamento = []
    oss_por_data = {}
    abas_encontradas = set()

    for sname in wb_fechamento.sheetnames:
        ws = wb_fechamento[sname]
        if ws.max_row is None or ws.max_row < 2:
            continue

        header_row = None
        col_os = None
        col_cliente = None
        col_km = None
        col_pedagio = None
        col_dt = None
        col_local = None
        col_servico = None
        col_viagens = None
        col_total = None

        for r in range(1, min(16, ws.max_row + 1)):
            for c in range(1, min(ws.max_column + 1, 35)):
                val = str(ws.cell(r, c).value or "").strip().upper()
                if not val:
                    continue
                if "ORDEM DE SERVI" in val or val == "OS" or val == "ORDEM":
                    col_os = c
                    header_row = r
                elif "CLIENTE" in val and ("COD" in val or "CÓD" in val or "CODIGO" in val or "CÓDIGO" in val):
                    col_cliente = c
                elif "DESLOCAMENTO" in val:
                    col_km = c
                elif val == "KM" and col_km is None:
                    col_km = c
                elif "PEDAGIO" in val or "PEDÁGIO" in val:
                    col_pedagio = c
                elif ("DATA" in val and ("ENCERRAMENTO" in val or "CONCLUSAO" in val or "FINALIZA" in val or "EXECU" in val or "ATENDIMENTO" in val)) or val == "DATA":
                    col_dt = c
                elif "LOCAL" in val or "CIDADE" in val or "MUNICIPIO" in val:
                    col_local = c
                elif val in ["SERVIÇO", "SERVICO", "SERVIÇO PRESTADO", "TIPO DE SERVIÇO", "DESCRIÇÃO DO SERVIÇO"]:
                    if r >= 7:
                        col_servico = c
                elif "VIAGENS" in val or "QT. VIAGENS" in val or "VIAGEM" in val:
                    col_viagens = c
                elif val == "TOTAL" or "VALOR TOTAL" in val or "VALOR TRANSPORTE" in val:
                    if r >= 7:
                        col_total = c

        if col_os and col_km and header_row:
            abas_encontradas.add(sname)
            for r in range(header_row + 1, ws.max_row + 1):
                val_os = ws.cell(r, col_os).value
                if val_os is None or str(val_os).strip() in ["", "-", "TOTAL", "SUBTOTAL"]:
                    continue

                try:
                    os_clean = int(float(str(val_os).replace(",", ".")))
                except Exception:
                    os_clean = str(val_os).strip()
                    if not any(ch.isdigit() for ch in os_clean):
                        continue

                val_dt = ws.cell(r, col_dt).value if col_dt else None
                dt_str, dt_obj = normalizar_data(val_dt)

                val_km = ws.cell(r, col_km).value
                try:
                    km_num = float(str(val_km).replace(",", "."))
                except (ValueError, TypeError):
                    km_num = 0.0

                val_ped = ws.cell(r, col_pedagio).value if col_pedagio else 0.0
                try:
                    ped_num = float(str(val_ped).replace(",", "."))
                except (ValueError, TypeError):
                    ped_num = 0.0

                viagens = ws.cell(r, col_viagens).value if col_viagens else 1
                try:
                    viagens_num = int(float(viagens))
                except Exception:
                    viagens_num = 1

                local_val = ws.cell(r, col_local).value if col_local else ""
                cod_cli_val = ws.cell(r, col_cliente).value if col_cliente else ""
                if cod_cli_val is not None and str(cod_cli_val).strip() != "":
                    try:
                        cod_cli_str = str(int(float(str(cod_cli_val).replace(",", "."))))
                    except Exception:
                        cod_cli_str = str(cod_cli_val).strip()
                else:
                    cod_cli_str = ""

                serv_val = ws.cell(r, col_servico).value if col_servico else ""
                total_val = ws.cell(r, col_total).value if col_total else 0.0

                registro_os = {
                    "aba": sname,
                    "linha": r,
                    "os": os_clean,
                    "cod_cliente": cod_cli_str,
                    "km_cobrado": km_num,
                    "pedagio": ped_num,
                    "data_str": dt_str,
                    "data_obj": dt_obj,
                    "viagens": viagens_num,
                    "local": str(local_val or "").strip(),
                    "servico_fechamento": str(serv_val or "").strip(),
                    "total_pago": total_val
                }
                todas_oss_fechamento.append(registro_os)

                if dt_str:
                    if dt_str not in oss_por_data:
                        oss_por_data[dt_str] = []
                    if os_clean not in oss_por_data[dt_str]:
                        oss_por_data[dt_str].append(os_clean)

                if km_num > 0:
                    itens_km.append(registro_os)

    return itens_km, oss_por_data, list(abas_encontradas), todas_oss_fechamento


def carregar_dados_totvs(wb_totvs, uf_padrao="RS", oss_filtro=None):
    """
    Processa a aba Totvs (ESOS0301... ou Relatório) e indexa todas as OSs.
    Usa iter_rows para leitura ultrarrápida (0.5s) e filtra apenas as OSs de interesse se informado.
    """
    ws_rel = None
    for sname in wb_totvs.sheetnames:
        if sname.upper().startswith("ESOS") or "RELAT" in sname.upper():
            ws_rel = wb_totvs[sname]
            break
    if ws_rel is None:
        ws_rel = wb_totvs.active

    header_row = 2
    for r in range(1, 10):
        val1 = str(ws_rel.cell(r, 1).value or "").strip().upper()
        val2 = str(ws_rel.cell(r, 2).value or "").strip().upper()
        if "NR ORDEM" in val1 or (("ORDEM" in val1 or "OS" in val1) and val2 != ""):
            header_row = r
            break

    col_map = {}
    for c in range(1, ws_rel.max_column + 1):
        v = str(ws_rel.cell(header_row, c).value or "").strip().upper()
        idx = c - 1
        if "NR ORDEM" in v or v == "ORDEM" or v == "OS": col_map["os"] = idx
        elif "ENDERE" in v: col_map["endereco"] = idx
        elif "BAIRRO" in v: col_map["bairro"] = idx
        elif "CIDADE" in v: col_map["cidade"] = idx
        elif "ESTADO" in v or v == "UF": col_map["uf"] = idx
        elif "CEP" in v: col_map["cep"] = idx
        elif any(t in v for t in ["TÉCNICO", "TECNICO", "TCNICO"]) and "USU" not in v:
            col_map["tecnico"] = idx
        elif "DT CONCLUSAO" in v or "CONCLUSAO" in v: col_map["dt_concl"] = idx
        elif "DATA FINALIZA" in v or "FINALIZA" in v: col_map["dt_final"] = idx
        elif "DT ABERTURA" in v or "ABERTURA" in v: col_map["dt_abert"] = idx
        elif "SITUA" in v and "USU" not in v and "MORADOR" not in v: col_map["situacao"] = idx
        elif "COD CLIENTE" in v or "CÓD CLIENTE" in v or "CD CLIENTE" in v: col_map["cod_cliente"] = idx
        elif "NOME CLIENTE" in v or ("CLIENTE" in v and "CLASSIF" not in v and "NOME" in v): col_map["cliente"] = idx
        elif "MOTIVO" in v and "DESC" not in v: col_map["motivo"] = idx
        elif "DESC" in v and "MOTIVO" in v: col_map["desc_motivo"] = idx

    filtro_set = None
    if oss_filtro:
        filtro_set = {int(x) if str(x).isdigit() else str(x).strip() for x in oss_filtro}

    os_dict = {}
    por_data_dict = {}

    idx_os = col_map.get("os", 0)
    def _val(row, k, padrao=""):
        if k in col_map and col_map[k] < len(row):
            v = row[col_map[k]]
            return v if v is not None else padrao
        return padrao

    for row in ws_rel.iter_rows(min_row=header_row + 1, values_only=True):
        if not row or len(row) <= idx_os:
            continue
        val_os = row[idx_os]
        if val_os is None or str(val_os).strip() == "":
            continue

        try:
            os_num = int(float(str(val_os).replace(",", ".")))
        except Exception:
            os_num = str(val_os).strip()

        if filtro_set is not None and os_num not in filtro_set:
            continue

        end_bruto = _val(row, "endereco")
        bairro = _val(row, "bairro")
        cidade = _val(row, "cidade")
        uf = _val(row, "uf")
        cep = _val(row, "cep")
        tecnico = _val(row, "tecnico")
        dt_final = _val(row, "dt_final", None)
        dt_concl = _val(row, "dt_concl", None)
        dt_abert = _val(row, "dt_abert", None)
        situacao = _val(row, "situacao")
        cliente = _val(row, "cliente")
        cod_cli = _val(row, "cod_cliente")
        desc_motivo = _val(row, "desc_motivo")
        motivo_num = _val(row, "motivo")

        dt_str, dt_obj = normalizar_data(dt_final or dt_concl or dt_abert)
        hora_str = ""
        if isinstance(dt_final, datetime):
            hora_str = dt_final.strftime("%H:%M:%S")
        elif dt_final and " " in str(dt_final):
            hora_str = str(dt_final).split(" ")[1][:8]

        servico_nome = str(desc_motivo or motivo_num or "VISITA OPERACIONAL").strip()
        end_limpo = limpar_endereco(end_bruto, bairro, cidade, uf, cep, uf_padrao=uf_padrao)

        rec = {
            "os": os_num,
            "endereco_bruto": str(end_bruto or "").strip(),
            "endereco_limpo": end_limpo,
            "bairro": str(bairro or "").strip(),
            "cidade": str(cidade or "").strip(),
            "uf": str(uf or uf_padrao).strip(),
            "cep": str(cep or "").strip(),
            "tecnico": str(tecnico or "").strip(),
            "data_str": dt_str,
            "data_obj": dt_obj,
            "hora_str": hora_str,
            "situacao": str(situacao or "").strip(),
            "cliente": str(cliente or "").strip(),
            "cod_cliente": str(cod_cli or "").strip(),
            "servico": servico_nome
        }

        os_dict[os_num] = rec

        if dt_str:
            if dt_str not in por_data_dict:
                por_data_dict[dt_str] = []
            por_data_dict[dt_str].append(rec)

    return os_dict, por_data_dict


def remover_duplicados_preservando_ordem(lista_enderecos):
    vistos = set()
    resultado = []
    for end in lista_enderecos:
        e_str = str(end or "").strip()
        if not e_str:
            continue
        chave = e_str.upper()
        if chave not in vistos:
            vistos.add(chave)
            resultado.append(e_str)
    return resultado


def dividir_trechos_maps(base_endereco, paradas):
    paradas_validas = remover_duplicados_preservando_ordem(paradas)
    if not paradas_validas:
        return {
            "trecho1": {
                "nome": "Rota Única",
                "url": gerar_url_google_maps(base_endereco, [], base_endereco),
                "origem": base_endereco,
                "destino": base_endereco,
                "qtd_paradas": 0
            },
            "trecho2": None,
            "todos_trechos": []
        }

    if len(paradas_validas) <= 8:
        t_unico = {
            "nome": f"Rota Completa ({len(paradas_validas)} paradas)",
            "url": gerar_url_google_maps(base_endereco, paradas_validas, base_endereco),
            "origem": base_endereco,
            "destino": base_endereco,
            "paradas": paradas_validas,
            "qtd_paradas": len(paradas_validas)
        }
        return {
            "trecho1": t_unico,
            "trecho2": None,
            "todos_trechos": [t_unico]
        }

    todos_trechos = []
    idx_inicio = 0
    num_trecho = 1
    ponto_atual = base_endereco

    while idx_inicio < len(paradas_validas):
        restantes = len(paradas_validas) - idx_inicio
        if restantes <= 8:
            intermed = paradas_validas[idx_inicio:]
            destino_final = base_endereco
            url_t = gerar_url_google_maps(ponto_atual, intermed, destino_final)
            todos_trechos.append({
                "nome": f"Trecho {num_trecho} (Paradas {idx_inicio + 1} a {len(paradas_validas)} + Retorno à Base)",
                "url": url_t,
                "origem": ponto_atual,
                "destino": destino_final,
                "paradas": intermed,
                "qtd_paradas": len(intermed)
            })
            break
        else:
            bloco = paradas_validas[idx_inicio:idx_inicio + 8]
            intermed = bloco[:-1]
            ponto_transicao = bloco[-1]
            url_t = gerar_url_google_maps(ponto_atual, intermed, ponto_transicao)
            resumo_dest = ponto_transicao.split(",")[0] if "," in ponto_transicao else ponto_transicao
            todos_trechos.append({
                "nome": f"Trecho {num_trecho} (Paradas {idx_inicio + 1} a {idx_inicio + len(bloco)} — até {resumo_dest})",
                "url": url_t,
                "origem": ponto_atual,
                "destino": ponto_transicao,
                "paradas": intermed,
                "qtd_paradas": len(bloco)
            })
            ponto_atual = ponto_transicao
            idx_inicio += 8
            num_trecho += 1

    return {
        "trecho1": todos_trechos[0],
        "trecho2": todos_trechos[1] if len(todos_trechos) > 1 else None,
        "todos_trechos": todos_trechos
    }


def gerar_url_google_maps(origem, paradas, destino=None):
    if not destino:
        destino = origem
    paradas_validas = remover_duplicados_preservando_ordem(paradas)
    if len(paradas_validas) > 8:
        paradas_formatadas = paradas_validas[:8]
    else:
        paradas_formatadas = paradas_validas

    partes = [origem] + paradas_formatadas + [destino]
    enc_partes = [urllib.parse.quote_plus(str(p).strip()) for p in partes]
    return "https://www.google.com/maps/dir/" + "/".join(enc_partes)


def processar_auditoria_completa(wb_fechamento, wb_totvs, base_codigo="CAN", base_endereco_custom=None, raio_franquia=0.0, tolerancia_km=40.0):
    """
    Executa o cruzamento completo, agrupa por dia, soma os KMs registrados no dia
    e calcula automaticamente a quilometragem real da rota (via OSRM + IBGE).
    Aplica a margem de tolerância aceitável informada pelo usuário (padrão 40 km).
    """
    info_base = obter_info_base(base_codigo)
    uf_base = info_base["uf"]
    cidade_base = info_base["cidade_ibge"]
    base_endereco = base_endereco_custom or info_base["endereco"]
    base_cidade_uf = f"{cidade_base.title()} - {uf_base}"

    # 1. Extrai todas as OSs do fechamento (com e sem KM)
    itens_km, _, abas_auditadas, todas_oss_fechamento = extrair_todas_oss_fechamento(wb_fechamento)
    set_todas_oss = {reg["os"] for reg in todas_oss_fechamento}

    # 2. Carrega índice Totvs passando a UF correta da Base e filtrando para velocidade instantânea
    os_dict, _ = carregar_dados_totvs(wb_totvs, uf_padrao=uf_base, oss_filtro=set_todas_oss)

    # 3. Enriquece todas as OSs do fechamento com os dados do Totvs
    oss_enriquecidas = []
    mapa_oss_por_dia = {}

    for reg in todas_oss_fechamento:
        os_id = reg["os"]
        encontrada_totvs = os_id in os_dict
        totvs_os = os_dict.get(os_id, {})

        dt_str = reg["data_str"] or totvs_os.get("data_str")
        if dt_str:
            try:
                data_fmt = datetime.strptime(dt_str, "%Y-%m-%d").strftime("%d/%m/%Y")
            except Exception:
                data_fmt = dt_str
            chave_dia = dt_str
        else:
            data_fmt = f"Sem Data (OS {os_id})"
            chave_dia = f"SEM_DATA_{os_id}"

        cidade_os = reg["local"] or totvs_os.get("cidade") or ""
        end_limpo = totvs_os.get("endereco_limpo")
        if not end_limpo:
            if cidade_os:
                end_limpo = f"{cidade_os.title()} - {uf_base}"
            else:
                end_limpo = base_cidade_uf

        servico_final = reg["servico_fechamento"] or totvs_os.get("servico") or "Visita Operacional"
        cod_cliente_final = reg["cod_cliente"] or totvs_os.get("cod_cliente") or totvs_os.get("cliente") or "-"
        nome_cliente_final = totvs_os.get("cliente") or reg["cod_cliente"] or "-"

        item_completo = {
            "aba": reg["aba"],
            "linha": reg["linha"],
            "os": os_id,
            "encontrada_totvs": encontrada_totvs,
            "cod_cliente": cod_cliente_final,
            "cliente": nome_cliente_final,
            "cidade": cidade_os.upper() if cidade_os else "-",
            "bairro": totvs_os.get("bairro") or "-",
            "endereco_bruto": totvs_os.get("endereco_bruto") or cidade_os or "-",
            "endereco_limpo": end_limpo,
            "km_cobrado": reg["km_cobrado"],
            "cobrando_km": reg["km_cobrado"] > 0,
            "pedagio": reg["pedagio"],
            "servico": servico_final,
            "data_str": dt_str or "",
            "data_formatada": data_fmt,
            "chave_dia": chave_dia,
            "hora_str": totvs_os.get("hora_str") or "",
            "tecnico": totvs_os.get("tecnico") or "Não identificado",
            "situacao": totvs_os.get("situacao") or ("Atendida" if encontrada_totvs else "Não localizada no Totvs"),
            "total_pago": reg["total_pago"]
        }
        oss_enriquecidas.append(item_completo)

        if chave_dia not in mapa_oss_por_dia:
            mapa_oss_por_dia[chave_dia] = []
        mapa_oss_por_dia[chave_dia].append(item_completo)

    # 4. Constrói a visão consolidada POR DIA e calcula o KM real de cada dia no Mapa (OSRM)
    resumo_por_dia = []
    dossies_por_dia = {}

    chaves_ordenadas = sorted(mapa_oss_por_dia.keys())
    for chave_dia in chaves_ordenadas:
        lista_oss_dia = mapa_oss_por_dia[chave_dia]
        oss_com_km = [o for o in lista_oss_dia if o["km_cobrado"] > 0]
        if not oss_com_km:
            continue

        data_fmt = lista_oss_dia[0]["data_formatada"]
        soma_km_dia = sum(o["km_cobrado"] for o in oss_com_km)
        soma_pedagio_dia = sum(o["pedagio"] for o in lista_oss_dia)
        soma_km_faturavel_dia = sum(max(0.0, o["km_cobrado"] - raio_franquia) for o in oss_com_km)

        cidades_dia = []
        for o in lista_oss_dia:
            c = o["cidade"]
            if c and c != "-" and c not in cidades_dia:
                cidades_dia.append(c)

        # Agrupa as paradas por endereço único
        paradas_agrupadas = []
        mapa_end_idx = {}
        for o in lista_oss_dia:
            end_key = (o["endereco_limpo"] or base_cidade_uf).strip().upper()
            if end_key not in mapa_end_idx:
                mapa_end_idx[end_key] = len(paradas_agrupadas)
                paradas_agrupadas.append({
                    "ordem": len(paradas_agrupadas) + 1,
                    "endereco": o["endereco_limpo"] or base_cidade_uf,
                    "cidade": o["cidade"],
                    "bairro": o["bairro"],
                    "oss": [],
                    "km_neste_endereco": 0.0,
                    "tem_cobranca": False
                })
            idx_p = mapa_end_idx[end_key]
            paradas_agrupadas[idx_p]["oss"].append(o)
            if o["km_cobrado"] > 0:
                paradas_agrupadas[idx_p]["km_neste_endereco"] += o["km_cobrado"]
                paradas_agrupadas[idx_p]["tem_cobranca"] = True

        # CÁLCULO AUTOMÁTICO DE KM DA ROTA NO MAPA (OSRM + IBGE)
        info_rota_osrm = calcular_rota_osrm_por_cidades(
            cidade_base=cidade_base,
            uf_base=uf_base,
            lista_cidades_dia=cidades_dia,
            qtd_enderecos_distintos=len(paradas_agrupadas)
        )
        km_calculado_mapa = info_rota_osrm["km_total_estimado"]
        km_estrada_mapa = info_rota_osrm["km_estrada"]
        km_urbano_mapa = info_rota_osrm["km_urbano"]
        cidades_ordenadas_maps = info_rota_osrm["cidades_ordenadas"]
        sequencia_rota_txt = info_rota_osrm["sequencia_formatada"]

        # Reordena as paradas agrupadas seguindo a sequência otimizada das cidades da rota
        ordem_cidades_norm = [normalizar_texto_sem_acento(c.split(" - ")[0]) for c in cidades_ordenadas_maps]
        def chave_ordem_parada(p):
            c_norm = normalizar_texto_sem_acento(p["cidade"])
            if c_norm in ordem_cidades_norm:
                return (ordem_cidades_norm.index(c_norm), p["ordem"])
            return (999, p["ordem"])

        paradas_agrupadas = sorted(paradas_agrupadas, key=chave_ordem_parada)
        for idx_novo, p in enumerate(paradas_agrupadas, start=1):
            p["ordem"] = idx_novo

        # Link INFALÍVEL do Google Maps por Cidades Ordenadas (100% livre de erros de rua)
        link_maps_cidades = gerar_url_google_maps(base_endereco, cidades_ordenadas_maps, base_endereco)

        # Links com Ruas Simplificadas (sem Bairro e com UF correta)
        enderecos_rota_dia = [p["endereco"] for p in paradas_agrupadas]
        trechos_dia = dividir_trechos_maps(base_endereco, enderecos_rota_dia)

        # Associa cada parada ao respectivo trecho do Google Maps
        for p in paradas_agrupadas:
            end_p = p["endereco"]
            p["trecho_numero"] = 1
            if len(trechos_dia["todos_trechos"]) > 1:
                # Se houver múltiplos trechos, paradas 1..8 ficam no Trecho 1, 9..16 no Trecho 2, etc.
                bloco_idx = (p["ordem"] - 1) // 8 + 1
                p["trecho_numero"] = min(bloco_idx, len(trechos_dia["todos_trechos"]))
            p["trecho_nome"] = f"Trecho {p['trecho_numero']}"

        # CÁLCULO PELAS RUAS DOS TRECHOS (SOMATÓRIA REAL DO GOOGLE MAPS)
        km_ruas_total, kms_trechos_lista = calcular_km_trechos_por_ruas(
            trechos_obj=trechos_dia,
            base_endereco=base_endereco,
            uf_base=uf_base
        )

        # Se o cálculo pelas ruas for bem sucedido, adota ele como KM Oficial do Mapa!
        if km_ruas_total > 0.0:
            km_final_mapa = km_ruas_total
            origem_calculo = "Ruas"
        else:
            km_final_mapa = km_calculado_mapa
            origem_calculo = "Cidades"

        abas_dia = []
        for o in oss_com_km:
            if o["aba"] not in abas_dia:
                abas_dia.append(o["aba"])

        detalhe_oss_cobrando = [
            f"OS {o['os']} ({o['km_cobrado']:,.1f} km - {o['cidade']})"
            for o in oss_com_km
        ]
        todas_oss_numeros_str = ", ".join(str(o["os"]) for o in lista_oss_dia)

        diferenca_km = round(soma_km_dia - km_final_mapa, 1)
        # Considera aprovado se o KM cobrado estiver dentro da margem de erro/tolerância permitida
        precisa_glosar = diferenca_km > float(tolerancia_km)

        # Texto detalhado dos trechos (ex: T1: 415 km + T2: 194 km)
        txt_trechos_km = " + ".join(f"T{i}: {k:,.0f} km" for i, k in enumerate(kms_trechos_lista, 1))

        registro_dia = {
            "chave_dia": chave_dia,
            "Data": data_fmt,
            "Abas": ", ".join(abas_dia),
            "Qtd OSs Cobrando": len(oss_com_km),
            "Qtd Total OSs no Dia": len(lista_oss_dia),
            "Qtd Endereços Distintos": len(paradas_agrupadas),
            "OSs Cobrando KM": " + ".join(detalhe_oss_cobrando),
            "Lista OSs Cobrando": oss_com_km,
            "Todas as OSs do Dia": lista_oss_dia,
            "Todas OSs Numeros": todas_oss_numeros_str,
            "Soma KM Cobrado no Dia": soma_km_dia,
            "KM Calculado no Mapa": km_final_mapa,
            "KM Ruas Total": km_ruas_total,
            "KMs Trechos Lista": kms_trechos_lista,
            "Texto Trechos KM": txt_trechos_km,
            "Origem Calculo": origem_calculo,
            "KM Estrada Mapa": km_estrada_mapa,
            "KM Urbano Mapa": km_urbano_mapa,
            "Diferença (Cobrado - Mapa)": diferenca_km,
            "Precisa Glosar": precisa_glosar,
            "Sequência da Rota": sequencia_rota_txt,
            "Soma Pedágio no Dia": soma_pedagio_dia,
            "KM Faturável do Dia": max(0.0, soma_km_dia - raio_franquia),
            "Soma KM Faturável por OS": soma_km_faturavel_dia,
            "Cidades do Dia": ", ".join(cidades_dia),
            "Paradas Google Maps": paradas_agrupadas,
            "Trechos Maps": trechos_dia,
            "Link Maps (Por Cidades - Sem Erro)": link_maps_cidades,
            "Link Maps (Todas do Dia)": trechos_dia["trecho1"]["url"],
            "Link Maps (Só OSs com KM)": link_maps_cidades
        }
        resumo_por_dia.append(registro_dia)

        label_seletor = f"{data_fmt} — Cobrado: {soma_km_dia:,.1f} km vs Mapa: {km_calculado_mapa:,.1f} km ({len(oss_com_km)} OS cobrando / {len(lista_oss_dia)} OSs no dia)"
        dossies_por_dia[label_seletor] = registro_dia

    # 5. Lista individual por OS que cobrou KM
    mapa_info_dia = {d["chave_dia"]: d for d in resumo_por_dia}
    resumo_linhas = []
    detalhes_visitas = []

    for o in oss_enriquecidas:
        if o["km_cobrado"] <= 0:
            continue
        info_dia = mapa_info_dia.get(o["chave_dia"], {})
        km_faturavel_os = max(0.0, o["km_cobrado"] - raio_franquia)

        resumo_linhas.append({
            "Aba": o["aba"],
            "OS Cobrada": o["os"],
            "Cód. Cliente": o["cod_cliente"],
            "Data": o["data_formatada"],
            "Técnico da OS": o["tecnico"],
            "KM Cobrado": o["km_cobrado"],
            "Soma KM do Dia": info_dia.get("Soma KM Cobrado no Dia", o["km_cobrado"]),
            "KM Calculado no Mapa": info_dia.get("KM Calculado no Mapa", 0.0),
            "OSs Cobrando no Dia": info_dia.get("OSs Cobrando KM", f"OS {o['os']}"),
            "Franquia Raio (km)": raio_franquia,
            "KM Faturável Cobrado": km_faturavel_os,
            "Qtd OS Total Dia": info_dia.get("Qtd Total OSs no Dia", 1),
            "Link Maps (Cidades)": info_dia.get("Link Maps (Por Cidades - Sem Erro)", ""),
            "Link Maps (Geral do Dia)": info_dia.get("Link Maps (Todas do Dia)", ""),
            "Status Totvs": o["situacao"],
            "Cidade": o["cidade"],
            "Serviço": o["servico"],
            "Endereço OS": o["endereco_limpo"]
        })

    for d in resumo_por_dia:
        seq = 1
        for o in d["Todas as OSs do Dia"]:
            detalhes_visitas.append({
                "Data": d["Data"],
                "Soma KM do Dia": d["Soma KM Cobrado no Dia"],
                "KM Calculado Mapa": d["KM Calculado no Mapa"],
                "Ordem": seq,
                "Aba": o["aba"],
                "OS Atendida": o["os"],
                "Cobrando KM?": f"SIM ({o['km_cobrado']:,.1f} km)" if o["km_cobrado"] > 0 else "Não (0 km)",
                "KM Registrado": o["km_cobrado"],
                "Pedágio": o["pedagio"],
                "Cód. Cliente": o["cod_cliente"],
                "Cliente": o["cliente"],
                "Cidade": o["cidade"],
                "Endereço Simplificado": o["endereco_limpo"],
                "Serviço Prestado": o["servico"]
            })
            seq += 1

    return {
        "base_codigo": base_codigo,
        "base_endereco": base_endereco,
        "raio_franquia": raio_franquia,
        "abas_auditadas": abas_auditadas,
        "por_dia": resumo_por_dia,
        "resumo": resumo_linhas,
        "detalhes": detalhes_visitas,
        "dossies": dossies_por_dia,
        "total_dias_km": len(resumo_por_dia),
        "total_oss_km": len(resumo_linhas),
        "total_km_cobrado": sum(r["KM Cobrado"] for r in resumo_linhas),
        "total_km_faturavel": sum(r["KM Faturável Cobrado"] for r in resumo_linhas)
    }


def exportar_relatorio_excel(dados_auditoria, output_stream):
    wb = openpyxl.Workbook()

    cor_azul = "1F4E79"
    cor_branco = "FFFFFF"
    cor_amarelo = "FFF2CC"

    fonte_cabecalho = Font(name="Calibri", size=11, bold=True, color=cor_branco)
    fill_cabecalho = PatternFill(start_color=cor_azul, end_color=cor_azul, fill_type="solid")
    fill_destaque = PatternFill(start_color=cor_amarelo, end_color=cor_amarelo, fill_type="solid")
    borda_fina = Border(
        left=Side(style='thin', color='D9D9D9'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'),
        bottom=Side(style='thin', color='D9D9D9')
    )

    ws_dia = wb.active
    ws_dia.title = "Soma de KM por Dia"
    ws_dia.views.sheetView[0].showGridLines = True

    headers_dia = [
        "Data", "OSs Cobrando KM no Dia", "SOMA KM COBRADO NO DIA",
        "MAIOR KM CALCULADO NO MAPA (ROTA DO DIA)", "DIFERENÇA (COBRADO - MAPA)",
        "Total OSs no Dia", "Sequência da Rota por Cidades",
        "Link Google Maps (Rota por Cidades - Sem Erro)", "Link Google Maps (Com Ruas)"
    ]
    ws_dia.append(headers_dia)
    for col_idx in range(1, len(headers_dia) + 1):
        cell = ws_dia.cell(1, col_idx)
        cell.font = fonte_cabecalho
        cell.fill = fill_cabecalho
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    row_num = 2
    for d in dados_auditoria.get("por_dia", []):
        ws_dia.cell(row_num, 1, d["Data"])
        ws_dia.cell(row_num, 2, d["OSs Cobrando KM"])
        ws_dia.cell(row_num, 3, d["Soma KM Cobrado no Dia"])
        ws_dia.cell(row_num, 4, d["KM Calculado no Mapa"])
        ws_dia.cell(row_num, 5, d["Diferença (Cobrado - Mapa)"])
        ws_dia.cell(row_num, 6, d["Qtd Total OSs no Dia"])
        ws_dia.cell(row_num, 7, d["Sequência da Rota"])

        c_link_cid = ws_dia.cell(row_num, 8)
        if d["Link Maps (Por Cidades - Sem Erro)"]:
            c_link_cid.value = f'=HYPERLINK("{d["Link Maps (Por Cidades - Sem Erro)"]}", "🗺️ Abrir Rota Cidades")'
            c_link_cid.font = Font(color="0000FF", underline="single")

        c_link_ruas = ws_dia.cell(row_num, 9)
        if d["Link Maps (Todas do Dia)"]:
            c_link_ruas.value = f'=HYPERLINK("{d["Link Maps (Todas do Dia)"]}", "🏠 Abrir Rota c/ Ruas")'
            c_link_ruas.font = Font(color="0000FF", underline="single")

        for col_idx in range(1, len(headers_dia) + 1):
            ws_dia.cell(row_num, col_idx).border = borda_fina
            if d["Precisa Glosar"]:
                ws_dia.cell(row_num, col_idx).fill = fill_destaque
            if col_idx in [1, 3, 4, 5, 6, 8, 9]:
                ws_dia.cell(row_num, col_idx).alignment = Alignment(horizontal="center", vertical="center")

        row_num += 1

    ws_det = wb.create_sheet(title="Relatorio Deslocamento Dia")
    ws_det.views.sheetView[0].showGridLines = True

    headers_det = [
        "Data", "Aba Planilha", "Ordem de Serviço", "Cobrando KM?",
        "KM Registrado na OS", "Soma KM Cobrado Dia", "KM Calculado Mapa Dia",
        "Código Cliente", "Cidade", "Endereço Simplificado", "Serviço Prestado"
    ]
    ws_det.append(headers_det)
    for col_idx in range(1, len(headers_det) + 1):
        cell = ws_det.cell(1, col_idx)
        cell.font = fonte_cabecalho
        cell.fill = fill_cabecalho
        cell.alignment = Alignment(horizontal="center", vertical="center")

    row_num_det = 2
    for d in dados_auditoria["detalhes"]:
        ws_det.cell(row_num_det, 1, d["Data"])
        ws_det.cell(row_num_det, 2, d["Aba"])
        ws_det.cell(row_num_det, 3, d["OS Atendida"])
        ws_det.cell(row_num_det, 4, d["Cobrando KM?"])
        ws_det.cell(row_num_det, 5, d["KM Registrado"])
        ws_det.cell(row_num_det, 6, d["Soma KM do Dia"])
        ws_det.cell(row_num_det, 7, d["KM Calculado Mapa"])
        ws_det.cell(row_num_det, 8, d["Cód. Cliente"])
        ws_det.cell(row_num_det, 9, d["Cidade"])
        ws_det.cell(row_num_det, 10, d["Endereço Simplificado"])
        ws_det.cell(row_num_det, 11, d["Serviço Prestado"])

        for col_idx in range(1, len(headers_det) + 1):
            ws_det.cell(row_num_det, col_idx).border = borda_fina
            if d["KM Registrado"] > 0:
                ws_det.cell(row_num_det, col_idx).fill = fill_destaque
                ws_det.cell(row_num_det, col_idx).font = Font(bold=True)

        row_num_det += 1

    for ws in [ws_dia, ws_det]:
        for col in ws.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                val_str = str(cell.value or "")
                if val_str.startswith("="):
                    val_str = "Abrir Rota Cidades"
                max_len = max(max_len, len(val_str))
            ws.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 48)

    wb.save(output_stream)
