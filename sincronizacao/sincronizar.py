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
import collections, configparser, datetime, gzip, json, os, shutil, sys, tempfile, time, urllib.request, warnings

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


def montar_dados(caminho, salvo_em):
    wb = openpyxl.load_workbook(caminho, read_only=True, data_only=True)
    ws = wb['Hs. Lotação']
    it = ws.iter_rows(values_only=True)
    h = list(next(it))
    nomes = ['data', 'Motorista', 'Interjornada', 'EXTRA 50%', 'EXTRA 100%', 'EMBARCADOR',
             'cliente', 'Destino', 'Folha', 'Tipo', 'Semana']
    faltando = [n for n in nomes if n not in h]
    if faltando:
        raise ValueError('Colunas não encontradas na aba Hs. Lotação: ' + ', '.join(faltando))
    I = {n: h.index(n) for n in nomes}

    dims = {k: [] for k in ['mot', 'emb', 'cli', 'dst', 'tipo']}
    ix = {k: {} for k in dims}

    def code(k, v):
        if v not in ix[k]:
            ix[k][v] = len(dims[k])
            dims[k].append(v)
        return ix[k][v]

    def semana(d):
        return (d - datetime.timedelta(days=(d.weekday() + 1) % 7)).strftime('%Y-%m-%d')

    wklab = collections.defaultdict(collections.Counter)
    rows, folhas = [], {}
    for r in it:
        d = r[I['data']]
        if not isinstance(d, datetime.datetime) or not r[I['Motorista']]:
            continue
        a, b, c = mins(r[I['Interjornada']]), mins(r[I['EXTRA 50%']]), mins(r[I['EXTRA 100%']])
        y, m = folha_de(d)
        fk = f'{y}-{m:02d}'
        folhas.setdefault(fk, f"{limpar(r[I['Folha']], MESES[m - 1]).capitalize()}/{y}")
        w = semana(d)
        if r[I['Semana']]:
            wklab[w][' '.join(str(r[I['Semana']]).split()).capitalize()] += 1
        if a == 0 and b == 0 and c == 0:
            continue
        rows.append([d.strftime('%Y-%m-%d'), code('mot', limpar(r[I['Motorista']], 'SEM NOME')),
                     code('emb', limpar(r[I['EMBARCADOR']], 'NÃO INFORMADO')),
                     code('cli', limpar(r[I['cliente']], 'NÃO INFORMADO')),
                     code('dst', limpar(r[I['Destino']], 'NÃO INFORMADO')),
                     code('tipo', limpar(r[I['Tipo']], 'NÃO INFORMADO')), fk, a, b, c, w])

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
    wb.close()
    return {'weeks': weeks, 'mdias': mdias, 'gerado': salvo_em.strftime('%d/%m/%Y %H:%M'),
            'folhas': folhas, **dims, 'rows': rows}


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
