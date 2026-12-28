# -*- coding: utf-8 -*-
"""
EF Soluções Logísticas - Sincronização do dashboard de horas extras.

Fica rodando neste PC. Sempre que a planilha "Controle de jornada" for salva,
lê a aba Hs. Lotação e a aba Horas Mdias, monta os dados (sem CPF) e envia
para o dashboard na nuvem.

Uso:
  python sincronizar.py            -> fica vigiando a planilha (modo normal)
  python sincronizar.py --agora    -> envia uma vez e sai (para testar)
"""
import collections, configparser, re, unicodedata, datetime, gzip, json, os, shutil, sys, tempfile, time, urllib.request, warnings

warnings.filterwarnings('ignore')
PASTA = os.path.dirname(os.path.abspath(__file__))
LOG = os.path.join(PASTA, 'sincronizar.log')
ESTADO = os.path.join(PASTA, '.ultimo_envio')

try:
    import openpyxl
except ImportError:
    print('Falta o openpyxl. Rode o arquivo 1-instalar.bat primeiro.')
    sys.exit(1)


def log(msg):
    linha = datetime.datetime.now().strftime('%d/%m/%Y %H:%M:%S') + '  ' + msg
    print(linha, flush=True)
    try:
        with open(LOG, 'a', encoding='utf-8') as f:
            f.write(linha + '\n')
        if os.path.getsize(LOG) > 2_000_000:  # mantém o log pequeno
            os.replace(LOG, LOG + '.antigo')
    except Exception:
        pass


def ler_config():
    c = configparser.ConfigParser()
    c.read(os.path.join(PASTA, 'config.ini'), encoding='utf-8')
    s = c['sincronizacao']
    return {
        'planilha': s.get('planilha').strip().strip('"'),
        'url': s.get('url_envio').strip(),
        'token': s.get('token').strip(),
        'intervalo': max(15, s.getint('verificar_a_cada_segundos', fallback=60)),
    }


# ---------------------------------------------------------------- leitura
MESES = ['JANEIRO', 'FEVEREIRO', 'MARÇO', 'ABRIL', 'MAIO', 'JUNHO', 'JULHO',
         'AGOSTO', 'SETEMBRO', 'OUTUBRO', 'NOVEMBRO', 'DEZEMBRO']


def mins(v):
    if v is None:
        return 0
    if isinstance(v, datetime.timedelta):
        return round(v.total_seconds() / 60)
    if isinstance(v, datetime.datetime):
        return 0  # horas negativas viram data no Excel; ignoradas
    if isinstance(v, datetime.time):
        return v.hour * 60 + v.minute + round(v.second / 60)
    try:
        p = str(v).strip().split(':')
        return int(p[0]) * 60 + int(p[1])
    except Exception:
        return 0


def limpar(v, vazio):
    s = ' '.join(str(v).split()).upper() if v is not None else ''
    return s or vazio


def folha_de(d):
    m = d.month + (1 if d.day >= 26 else 0)
    y = d.year + (1 if m == 13 else 0)
    m = (m - 1) % 12 + 1
    return y, m


PARTICULAS = {'DE', 'DA', 'DO', 'DAS', 'DOS', 'E'}


def chave_nome(v):
    s = ''.join(c for c in unicodedata.normalize('NFD', ' '.join(str(v).split()).upper()) if unicodedata.category(c) != 'Mn')
    return s


def perfis_veiculo(wb):
    """Lê a aba Programação de Entregas: perfil do veículo por (dia, motorista) e o perfil mais usado de cada motorista."""
    nome_aba = next((n for n in wb.sheetnames if chave_nome(n).startswith('PROGRAMACAO DE ENTREGAS')), None)
    if not nome_aba:
        return {}, {}, {}
    it = wb[nome_aba].iter_rows(values_only=True)
    h = [chave_nome(x) if x else '' for x in next(it)]
    try:
        iD, iP, iM = h.index('DATA'), h.index('PERFIL VEICULO'), h.index('MOTORISTA')
    except ValueError:
        return {}, {}, {}
    col = lambda nome: h.index(nome) if nome in h else None
    iS, iR, iC, iDs, iE = col('DATA SAIDA DO VEICULO'), col('REMESSA'), col('CLIENTE'), col('CIDADE DESTINO'), col('EMBARCADOR')
    txt = lambda r, i: ' '.join(str(r[i]).split()).upper() if i is not None and i < len(r) and r[i] not in (None, '') else ''
    viagens = collections.defaultdict(list)
    dia, freq = {}, collections.defaultdict(collections.Counter)
    for r in it:
        if len(r) > iM and r[iM]:
            v = (txt(r, iR), txt(r, iC), txt(r, iDs), txt(r, iE))
            if any(v):
                mm = chave_nome(r[iM])
                for dd in {r[i] for i in (iS, iD) if i is not None and i < len(r) and isinstance(r[i], datetime.datetime)}:
                    if v not in viagens[(dd.strftime('%Y-%m-%d'), mm)]:
                        viagens[(dd.strftime('%Y-%m-%d'), mm)].append(v)
        if len(r) <= max(iD, iP, iM) or not r[iM] or not r[iP]:
            continue
        p = ' '.join(str(r[iP]).split()).upper()
        if p in ('AG DEF', '-', '0'):
            continue
        m = chave_nome(r[iM])
        freq[m][p] += 1
        if isinstance(r[iD], datetime.datetime):
            dia[(r[iD].strftime('%Y-%m-%d'), m)] = p
    return dia, {m: c.most_common(1)[0][0] for m, c in freq.items()}, viagens


def achar_motorista(m, conhecidos, cache):
    """Casa nomes escritos de jeitos diferentes (ex.: 'PAULO JOSE DE SANTANA' x 'PAULO JOSE SANTANA')."""
    if m in cache:
        return cache[m]
    r = m if m in conhecidos else None
    if r is None:
        t = set(m.split()) - PARTICULAS
        for k in conhecidos:
            tk = set(k.split()) - PARTICULAS
            if min(len(t), len(tk)) >= 3 and (t <= tk or tk <= t):
                r = k
                break
    cache[m] = r
    return r


# ---------------------------------------------------------------- acompanhamento (casos do dia)
def _cab(v):
    s = ''.join(c for c in unicodedata.normalize('NFD', str(v or '')) if unicodedata.category(c) != 'Mn')
    return ' '.join(s.upper().replace('.', ' ').split())


COLS_ACOMP = {  # campo: nomes aceitos no cabeçalho (sem acento, maiúsculo)
    'data': ['DIA', 'DATA'], 'mot': ['MOTORISTA', 'NOME'], 'grupo': ['OPERACAO', 'GRUPO'],
    'rem': ['REMESSA', 'REMESSAS', 'NOTAS / REMESSA'], 'carr': ['EMBARCADOR / CARREGAMENTO', 'CARREGAMENTO', 'EMBARCADOR'],
    'cli': ['CLIENTE'], 'dst': ['DESTINO'], 'agenda': ['AGENDA', 'AGENDAMENTO'],
    'cheg': ['CHEGADA NO CLIENTE', 'NO CLIENTE', 'CHEGADA'], 'said': ['SAIDA DO CLIENTE', 'SAIDA'],
    'hcli': ['HORAS NO CLIENTE', 'T CLIENTE', 'TEMPO NO CLIENTE'], 'dias': ['DIAS NO CLIENTE'],
    'rota': ['EM ROTA ATE O CLIENTE', 'T PERCURSO', 'TEMPO EM ROTA'], 'hped': ['HORAS PEDIDO DE DESCARGA', 'T SOLICITACAO'],
    'qped': ['QTD PEDIDOS DE DESCARGA'],
    'r300': ['ESPERA DESCARGA (R300 ATE AGF/AGM)', 'ESPERA DESCARGA', 'ESPERA POR DESCARGA'], 'qr300': ['QTD R300 ATE AGF/AGM', 'QTD R300'],
    'qoc': ['QTD OCORRENCIAS'], 'hoc': ['HORAS EM OCORRENCIA', 'TEMP DE OCORRENCIA'],
    'ini': ['INICIO DO DIA', 'INICIO DE JORNADA', 'INICIO DA JORNADA'], 'inif': ['INICIO (DE ONDE VEIO)'],
    'fim': ['FIM DO DIA', 'FIM DE JORNADA', 'FIM DA JORNADA'], 'fimf': ['FIM (DE ONDE VEIO)'], 'dur': ['DURACAO DO DIA', 'DURACAO DA JORNADA'],
    'rnova': ['REMESSA NOVA COM JORNADA ABERTA'], 'p924': ['PASSA DE 9H24'],
    'oc': ['OCORRENCIAS', 'OCORRENCIA'], 'aberto': ['AINDA EM ABERTO', 'EM ABERTO'], 'obs': ['OBSERVACAO', 'OBSERVACOES', 'OBS'],
}
CAMPOS_ACOMP = ['data', 'mot', 'grupo', 'rem', 'carr', 'cli', 'dst', 'agenda', 'cheg', 'said', 'hcli', 'dias',
                'rota', 'hped', 'qped', 'qoc', 'hoc', 'oc', 'aberto', 'obs', 'ini', 'inif', 'fim', 'fimf', 'dur', 'rnova', 'p924', 'r300', 'qr300']
TIPO_ACOMP = {'agenda': 'dh', 'cheg': 'dh', 'said': 'dh', 'ini': 'dh', 'fim': 'dh', 'dur': 'dur', 'hcli': 'dur', 'rota': 'dur', 'hped': 'dur', 'hoc': 'dur', 'r300': 'dur',
              'dias': 'int', 'qped': 'int', 'qoc': 'int', 'qr300': 'int'}


def _dur(v):
    """Duração em minutos (aceita hora, timedelta, número do Excel ou texto 'hh:mm')."""
    if v is None or v == '':
        return None
    if isinstance(v, datetime.timedelta):
        return round(v.total_seconds() / 60)
    if isinstance(v, datetime.time):
        return v.hour * 60 + v.minute + round(v.second / 60)
    if isinstance(v, datetime.datetime):  # duração > 24 h gravada como data do Excel (1900-01-xx)
        if v.year < 1901:
            return round((v - datetime.datetime(1899, 12, 30)).total_seconds() / 60)
        return None
    if isinstance(v, (int, float)):
        return round(float(v) * 1440) if 0 <= v < 60 else None
    m = re.match(r'^(\d{1,4}):(\d\d)', str(v).strip())
    return int(m.group(1)) * 60 + int(m.group(2)) if m else None


def _dh(v):
    if isinstance(v, datetime.datetime):
        return v.strftime('%Y-%m-%d %H:%M')
    return None


def _hora(v):
    """Hora ou duração em minutos; None quando vazio."""
    if v is None or isinstance(v, datetime.datetime):
        return None
    if isinstance(v, (datetime.time, datetime.timedelta)):
        return mins(v)
    if isinstance(v, (int, float)):
        return round(float(v) * 1440) if 0 <= v < 2 else None
    s = str(v).strip()
    return mins(s) if re.match(r'^\d{1,3}:\d\d', s) else None


def _txt(v, n=300):
    s = ' '.join(str(v).replace('"', ' ').split()) if v is not None else ''
    return s[:n]


RX_OP = [(0, r'CARREGAMENTO\s*[>:\-]\s*(.+)'), (0, r'CARREGAR EM\s+(.+)'),
         (1, r'(?:NOTAS\s*/\s*)?REMESSAS?\s*[:>\-]?\s*(.+)'), (1, r'CARREGAR\s+(NF.+)'),
         (2, r'CLIENTE\s*[:>\-]?\s*(.+)'), (3, r'DESTINO\s*[:>\-]?\s*(.+)'), (3, r'^PARA\s*[:>\-]\s*(.+)'),
         (4, r'AGENDA\s*[>:\-]?\s*(.+)'), (4, r'CARGA AGENDADA PARA\s*[:>\-]?\s*(.+)')]


def ler_operacao(v):
    """Separa o texto da ordem de carregamento em [carregamento, remessa, cliente, destino, agenda] (ou o texto)."""
    if not v:
        return 0
    out = ['', '', '', '', '']
    for linha in str(v).replace('"', '').splitlines():
        t = ' '.join(linha.split())
        u = _cab(t)
        for i, rx in RX_OP:
            if not out[i]:
                m = re.match(rx, u)
                if m:
                    ini = len(u) - len(m.group(1))
                    out[i] = t[ini:].strip(' :->')[:120] if len(t) == len(u) else m.group(1).strip(' :->')[:120]
                    break
    return out if any(out) else _txt(v)


def montar_acomp(wb, mots):
    aba = next((n for n in wb.sheetnames if _cab(n).startswith('ACOMPANHAMENTO')), None) \
        or next((n for n in wb.sheetnames if _cab(n).startswith('ACOMP')), None)
    if aba is None:
        return None
    chaves = {chave_nome(n): i for i, n in enumerate(mots)}
    cache, linhas, blocos, extras_nomes = {}, [], 0, []
    col, extras = None, {}
    for r in wb[aba].iter_rows(values_only=True):
        # o cabeçalho pode estar em qualquer linha e se repetir no meio da aba com outras colunas:
        # cada cabeçalho vale para as linhas abaixo dele, até o próximo
        cab = [_cab(c) if isinstance(c, str) else '' for c in r]
        if any(n in cab for n in COLS_ACOMP['data']) and any(n in cab for n in COLS_ACOMP['mot']):
            col = {}
            for campo, nomes in COLS_ACOMP.items():
                for n in nomes:
                    if n in cab and cab.index(n) not in col.values():
                        col[campo] = cab.index(n)
                        break
            # colunas que o programa ainda não conhece também vão, para o site poder usá-las sem nova versão daqui
            extras = {'x:' + h: i for i, h in enumerate(cab) if h and i not in col.values()}
            extras_nomes += [n for n in extras if n not in extras_nomes]
            blocos += 1
            continue
        if col is None:
            continue
        g = lambda c: r[col[c]] if c in col and col[c] < len(r) else None
        d, m = g('data'), g('mot')
        if not isinstance(d, datetime.datetime) or not m:
            continue
        nome = limpar(m, '')
        k = achar_motorista(chave_nome(nome), set(chaves), cache)
        x = [d.strftime('%Y-%m-%d'), chaves[k] if k is not None else nome]
        for c in CAMPOS_ACOMP[2:]:
            v, t = g(c), TIPO_ACOMP.get(c)
            if t == 'dh':
                x.append(_dh(v))
            elif t == 'dur':
                x.append(_dur(v))
            elif t == 'int':
                x.append(int(v) if isinstance(v, (int, float)) else None)
            else:
                x.append(_txt(v, 1500 if c == 'oc' else 200) or 0)
        ex = {}
        for n, i in extras.items():
            v = r[i] if i < len(r) else None
            ex[n] = (_dh(v) if isinstance(v, datetime.datetime) else
                     (_dur(v) if isinstance(v, (datetime.time, datetime.timedelta)) else (_txt(v, 500) or 0)))
        linhas.append((x, ex))
    if not blocos:
        log(f'Aba {aba}: não achei as colunas Dia e Motorista; casos do dia não enviados.')
        return None
    linhas = [x + [ex.get(n, 0) for n in extras_nomes] for x, ex in linhas]
    log(f'Aba {aba}: {len(linhas)} registros de acompanhamento' + (f', em {blocos} blocos com cabeçalho próprio.' if blocos > 1 else '.'))
    return {'aba': aba, 'campos': CAMPOS_ACOMP + extras_nomes, 'versao': 5, 'linhas': linhas}


def montar_dados(caminho, salvo_em):
    wb = openpyxl.load_workbook(caminho, read_only=True, data_only=True)
    perf_dia, perf_mot, viagens = perfis_veiculo(wb)
    conhecidos = set(perf_mot) | {m for (_, m) in viagens}
    cache_nomes = {}
    ws = wb['Hs. Lotação']
    it = ws.iter_rows(values_only=True)
    h = list(next(it))
    nomes = ['data', 'Motorista', 'Interjornada', 'EXTRA 50%', 'EXTRA 100%', 'EMBARCADOR',
             'cliente', 'Destino', 'Folha', 'Tipo', 'Semana']
    faltando = [n for n in nomes if n not in h]
    if faltando:
        raise ValueError('Colunas não encontradas na aba Hs. Lotação: ' + ', '.join(faltando))
    I = {n: h.index(n) for n in nomes}

    dims = {k: [] for k in ['mot', 'emb', 'cli', 'dst', 'tipo', 'perf']}
    ix = {k: {} for k in dims}

    def code(k, v):
        if v not in ix[k]:
            ix[k][v] = len(dims[k])
            dims[k].append(v)
        return ix[k][v]

    def semana(d):
        return (d - datetime.timedelta(days=(d.weekday() + 1) % 7)).strftime('%Y-%m-%d')

    def viagem_do(dia_iso, motorista):
        """Remessas, clientes, destinos e embarcadores da Programação no dia (ou no dia antes/depois)."""
        m = achar_motorista(chave_nome(motorista), conhecidos, cache_nomes)
        if m is None:
            return 0
        d0 = datetime.date.fromisoformat(dia_iso)
        for delta in (0, -1, 1):
            vs = viagens.get(((d0 + datetime.timedelta(days=delta)).isoformat(), m))
            if vs:
                junta = lambda i: ', '.join(dict.fromkeys(x[i] for x in vs if x[i]))
                return [junta(0), junta(1), junta(2), junta(3)]
        return 0

    def perfil_do(dia_iso, motorista):
        m = achar_motorista(chave_nome(motorista), conhecidos, cache_nomes)
        if m is not None and m not in perf_mot:
            m = None
        if m is None:
            return 'SEM PERFIL'
        return perf_dia.get((dia_iso, m)) or perf_mot[m]

    wklab = collections.defaultdict(collections.Counter)
    rows, folhas = [], {}
    for r in it:
        d = r[I['data']]
        if not isinstance(d, datetime.datetime) or not r[I['Motorista']]:
            continue
        a, b, c = mins(r[I['Interjornada']]), mins(r[I['EXTRA 50%']]), mins(r[I['EXTRA 100%']])
        y, m = folha_de(d)
        fk = f'{y}-{m:02d}'
        folhas.setdefault(fk, f"{MESES[m - 1].capitalize()}/{y}")  # pela data: a coluna Folha às vezes fica com o mês anterior
        w = semana(d)
        if r[I['Semana']]:
            wklab[w][' '.join(str(r[I['Semana']]).split()).capitalize()] += 1
        if a == 0 and b == 0 and c == 0:
            continue
        rows.append([d.strftime('%Y-%m-%d'), code('mot', limpar(r[I['Motorista']], 'SEM NOME')),
                     code('emb', limpar(r[I['EMBARCADOR']], 'NÃO INFORMADO')),
                     code('cli', limpar(r[I['cliente']], 'NÃO INFORMADO')),
                     code('dst', limpar(r[I['Destino']], 'NÃO INFORMADO')),
                     code('tipo', limpar(r[I['Tipo']], 'NÃO INFORMADO')), fk, a, b, c, w,
                     code('perf', perfil_do(d.strftime('%Y-%m-%d'), r[I['Motorista']])),
                     viagem_do(d.strftime('%Y-%m-%d'), r[I['Motorista']])])

    weeks = {}
    for w in sorted(set(r[10] for r in rows)):
        if wklab[w]:
            weeks[w] = wklab[w].most_common(1)[0][0]
        else:
            d = datetime.datetime.strptime(w, '%Y-%m-%d')
            sab = d + datetime.timedelta(days=6)
            off = (sab.replace(day=1).weekday() + 1) % 7
            weeks[w] = f'Semana {(sab.day + off - 1) // 7 + 1}'

    mdias = []
    if 'Horas Mdias' in wb.sheetnames:
        for r in wb['Horas Mdias'].iter_rows(min_row=2, values_only=True):
            if not r or not isinstance(r[0], datetime.datetime) or not r[1]:
                continue
            y, m = folha_de(r[0])
            mdias.append([r[0].strftime('%Y-%m-%d'), code('mot', limpar(r[1], 'SEM NOME')),
                          f'{y}-{m:02d}', mins(r[2])])
    try:
        acomp = montar_acomp(wb, dims['mot'])
    except Exception as e:  # o relatório principal não pode parar por causa desta aba
        log(f'Aviso: não consegui ler a aba de acompanhamento ({e}).')
        acomp = None
    wb.close()
    return {'weeks': weeks, 'mdias': mdias, 'gerado': salvo_em.strftime('%d/%m/%Y %H:%M'),
            'folhas': folhas, **dims, 'rows': rows, 'acomp': acomp}


# ---------------------------------------------------------------- envio
def enviar(cfg, dados):
    corpo = gzip.compress(json.dumps(dados, ensure_ascii=False, separators=(',', ':')).encode('utf-8'))
    req = urllib.request.Request(cfg['url'], data=corpo, method='POST', headers={
        'Content-Type': 'application/json', 'Content-Encoding': 'gzip', 'x-upload-token': cfg['token']})
    with urllib.request.urlopen(req, timeout=120) as r:
        return r.read().decode('utf-8', 'replace')


def copiar_planilha(origem):
    """Copia a planilha para uma pasta temporária (evita conflito com o Excel aberto)."""
    destino = os.path.join(tempfile.gettempdir(), 'ef_controle_jornada_copia.xlsx')
    for tentativa in range(6):
        try:
            shutil.copy2(origem, destino)
            return destino
        except Exception as e:
            log(f'Planilha ocupada, tentando de novo em 10 s ({e})')
            time.sleep(10)
    raise RuntimeError('Não consegui copiar a planilha.')


def sincronizar(cfg, forcar=False):
    p = cfg['planilha']
    mt = os.path.getmtime(p)
    ultimo = None
    if os.path.exists(ESTADO):
        try:
            ultimo = float(open(ESTADO).read().strip())
        except Exception:
            pass
    if not forcar and ultimo is not None and abs(mt - ultimo) < 1:
        return False
    time.sleep(0 if forcar else 15)  # dá tempo do Excel terminar de salvar
    mt = os.path.getmtime(p)
    copia = copiar_planilha(p)
    t0 = time.time()
    dados = montar_dados(copia, datetime.datetime.fromtimestamp(mt))
    resp = enviar(cfg, dados)
    with open(ESTADO, 'w') as f:
        f.write(str(mt))
    ult = max((r[0] for r in dados['rows']), default='-')
    log(f'Enviado: {len(dados["rows"])} lançamentos, último dia {ult}, em {time.time() - t0:.0f} s. Resposta: {resp[:120]}')
    return True


def resolver_planilha(p):
    """Aceita o caminho do arquivo, sem extensão, ou da pasta onde ele está."""
    if os.path.isfile(p):
        return p
    for ext in ('.xlsx', '.xlsm'):
        if os.path.isfile(p + ext):
            return p + ext
    if os.path.isdir(p):
        c = [f for f in os.listdir(p) if f.lower().endswith(('.xlsx', '.xlsm')) and not f.startswith('~$')]
        c.sort(key=lambda f: ('controle de jornada' not in f.lower(), f))
        if c:
            return os.path.join(p, c[0])
    return p


def main():
    cfg = ler_config()
    cfg['planilha'] = resolver_planilha(cfg['planilha'])
    if not os.path.exists(cfg['planilha']):
        log('Planilha não encontrada: ' + cfg['planilha'] + '  (confira o caminho no config.ini e se a rede está acessível)')
    if '--agora' in sys.argv:
        sincronizar(cfg, forcar=True)
        return
    # impede duas cópias rodando ao mesmo tempo
    import socket
    global _trava
    _trava = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    try:
        _trava.bind(('127.0.0.1', 47811))
    except OSError:
        print('A sincronização já está rodando neste PC.')
        return
    log('Sincronização iniciada. Vigiando: ' + cfg['planilha'])
    while True:
        try:
            if os.path.exists(cfg['planilha']):
                sincronizar(cfg)
        except Exception as e:
            log('ERRO: ' + str(e))
            time.sleep(60)
        time.sleep(cfg['intervalo'])


if __name__ == '__main__':
    main()
