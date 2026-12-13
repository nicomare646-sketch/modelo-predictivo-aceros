import os
import re
import sys
import zlib
import numpy as np
import pandas as pd
from datetime import timedelta

RUTA_EXCEL = r"C:\Users\nikoo\Desktop\Base de datos tesismas simulaciones .xlsx"
SEMILLA    = 42

USAR_SELENIUM = False
CONFIG_ONEDRIVE = {
    "url_carpeta": "https://<tenant>.sharepoint.com/.../CarpetaMediciones",
    "descarga_a":  os.path.join(os.path.expanduser("~"), "Downloads"),
    "usuario_env": "ONEDRIVE_USUARIO", "clave_env": "ONEDRIVE_CLAVE",
}
VENTANA_RITMO_DIAS = 21
GENERAR_FIGURAS = True
CARPETA_SALIDA = "salidas_modelo_v4"

np.random.seed(SEMILLA)

def extraer_desde_onedrive(cfg):
    from selenium import webdriver
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC

    usuario = os.environ.get(cfg["usuario_env"])
    clave   = os.environ.get(cfg["clave_env"])
    if not (usuario and clave):
        raise RuntimeError("Credenciales no disponibles en variables de entorno.")

    opts = webdriver.ChromeOptions()
    opts.add_argument("--headless=new")
    prefs = {"download.default_directory": cfg["descarga_a"]}
    opts.add_experimental_option("prefs", prefs)
    driver = webdriver.Chrome(options=opts)
    try:
        driver.get(cfg["url_carpeta"])
        espera = WebDriverWait(driver, 60)
        espera.until(EC.presence_of_element_located((By.NAME, "loginfmt"))).send_keys(usuario)
        driver.find_element(By.ID, "idSIButton9").click()
        espera.until(EC.presence_of_element_located((By.NAME, "passwd"))).send_keys(clave)
        driver.find_element(By.ID, "idSIButton9").click()
        espera.until(EC.presence_of_element_located(
            (By.CSS_SELECTOR, "[data-automationid='FieldRenderer-name']")))
        driver.find_elements(By.CSS_SELECTOR,
            "[data-automationid='FieldRenderer-name']")[0].click()
        espera.until(EC.element_to_be_clickable(
            (By.CSS_SELECTOR, "button[data-automationid='downloadCommand']"))).click()
        WebDriverWait(driver, 120).until(
            lambda d: any(f.endswith(".xlsx") for f in os.listdir(cfg["descarga_a"])))
        archivo = max((os.path.join(cfg["descarga_a"], f)
                       for f in os.listdir(cfg["descarga_a"]) if f.endswith(".xlsx")),
                      key=os.path.getmtime)
        return archivo
    finally:
        driver.quit()

MESES = {'ene': 1, 'jan': 1, 'feb': 2, 'mar': 3, 'abr': 4, 'apr': 4, 'may': 5, 'jun': 6, 'jul': 7, 'ago': 8,
         'aug': 8, 'sep': 9, 'set': 9, 'oct': 10, 'nov': 11, 'dic': 12, 'dec': 12}
FECHA_CON_MES = re.compile(r'(?:[a-zñáéíóú]+\.?,?\s+)?(\d{1,2})\s*(?:[-/.]|\s+de\s+|\s)\s*([a-z]{3,10})\.?'
                           r'\s*(?:[-/.,]|\s+del?\s+|\s)\s*(\d{4}|\d{2})(?!\d)(.*)', re.I)
RANGO_FECHA_EXCEL = (36526, 73050)


def _fecha(x):
    if isinstance(x, str):
        s = re.sub(r'(\d{4}|:\d{2})\.\d{1,2}$', r'\1', x.strip())
        if re.fullmatch(r'\d{5}([.,]\d+)?', s):
            x = float(s.replace(',', '.'))
        else:
            m = FECHA_CON_MES.fullmatch(s)
            if m and m.group(2)[:3].lower() in MESES:
                s = f"{m.group(1)}/{MESES[m.group(2)[:3].lower()]}/{m.group(3)}{m.group(4)}"
            if not re.match(r'\d{1,4}[-/.]\d{1,2}[-/.]\d{1,4}', s):
                return pd.NaT
            return pd.to_datetime(s, dayfirst=not re.match(r'\d{4}', s), errors='coerce')
    if isinstance(x, (int, float, np.integer, np.floating)):
        lo, hi = RANGO_FECHA_EXCEL
        return (pd.Timestamp('1899-12-30') + pd.Timedelta(days=float(x))).round('s') if lo <= x < hi else pd.NaT
    return pd.Timestamp(x) if hasattr(x, 'year') else pd.NaT


def _fechas(serie):
    return pd.to_datetime(serie.map(_fecha))


def cargar_cambios(ruta):
    raw = pd.read_excel(ruta, sheet_name="Cambio de aceros", header=1)
    raw.columns = ['id','fecha_creado','x2','x3','x4','tipo','nombre_op','apellido_op',
                   'nombre_acero','x9','x10','serial','fabricante','modelo','tamano',
                   'fecha_ini','fecha_fin','equipo','posicion','motivo_cambio',
                   'motivo_desmontado','metros','hrs','rend','diametro']
    regs, rows, i = [], raw.to_dict('records'), 0
    while i < len(rows):
        r = rows[i]
        if pd.notna(r['id']):
            b = rows[i+1] if i+1 < len(rows) and pd.isna(rows[i+1]['id']) else {}
            regs.append({'id': int(r['id']), 'tipo': r['tipo'], 'serial': str(r['serial']),
                         'fabricante': r['fabricante'], 'modelo': r['modelo'],
                         'fecha_ini': b.get('fecha_ini'), 'fecha_fin': b.get('fecha_fin'),
                         'equipo': str(b.get('equipo')),
                         'motivo_desmontado': b.get('motivo_desmontado'),
                         'metros': b.get('metros'), 'hrs': b.get('hrs'),
                         'diametro': b.get('diametro')})
            i += 2 if b else 1      # si falta la segunda fila, el registro siguiente no se salta
        else:
            i += 1
    df = pd.DataFrame(regs)
    leido = df[['fecha_ini', 'fecha_fin', 'metros']].copy()
    df['fecha_ini'] = _fechas(df['fecha_ini'])
    df['fecha_fin'] = _fechas(df['fecha_fin'])
    df['metros'] = pd.to_numeric(df['metros'], errors='coerce')
    df['hrs'] = pd.to_numeric(df['hrs'], errors='coerce')
    df['motivo_desmontado'] = (df['motivo_desmontado'].astype(str).str.strip()
                               .str.replace('_', ' ').str.upper())
    df['censurado'] = df['motivo_desmontado'].eq('ACERO ACTUALMENTE MONTADO')
    df['familia'] = df['tipo'].astype(str) + ' ' + df['diametro'].astype(str)

    df['descartado'] = ''
    df.loc[df['metros'].isna(), 'descartado'] = 'metros no numérico'
    df.loc[df['metros'] <= 0, 'descartado'] = 'metros <= 0'
    df.loc[df['fecha_fin'] < df['fecha_ini'], 'descartado'] = 'fecha_fin < fecha_ini'
    sin_fecha = df['fecha_ini'].isna() | (df['fecha_fin'].isna() & ~df['censurado'])
    df.loc[(df['descartado'] == '') & sin_fecha, 'descartado'] = 'fecha no válida'

    def _celda(v):
        return 'celda vacía' if pd.isna(v) else f"«{v}»"
    df['detalle_descarte'] = ''
    for i in df.index[df['descartado'] != '']:
        v = leido.loc[i]
        if v.isna().all():
            txt = 'falta la segunda fila del registro'
        elif df.at[i, 'descartado'].startswith('metros'):
            txt = f"metros: {_celda(v['metros'])}"
        else:
            txt = f"montaje: {_celda(v['fecha_ini'])}, retiro: {_celda(v['fecha_fin'])}"
        df.at[i, 'detalle_descarte'] = txt
    return df


def resumen_descartes(df):
    n = df.loc[df['descartado'] != '', 'descartado'].value_counts()
    return ', '.join(f"{k} por «{m}»" for m, k in n.items()) if len(n) else 'ninguno'


def cargar_metros_diarios(ruta):
    raw = pd.read_excel(ruta, sheet_name="Metros perforados", header=0)
    col = raw.columns[0]
    raw = raw[~raw[col].astype(str).str.contains('Total', case=False, na=True)]
    fechas = [c for c in raw.columns if pd.notna(_fecha(c))]
    ignoradas = [str(c) for c in raw.columns[1:] if c not in fechas and not re.match(r'Unnamed|Total', str(c), re.I)]
    if ignoradas:
        print(f"  ATENCIÓN: en 'Metros perforados' hay {len(ignoradas)} columna(s) cuyo encabezado no es una fecha y "
              f"no se usan: {', '.join(ignoradas[:5])}")
    md = raw.melt(id_vars=[col], value_vars=fechas, var_name='fecha',
                  value_name='metros_dia')
    md.columns = ['equipo', 'fecha', 'metros_dia']
    md['equipo'] = md['equipo'].astype(str).str.strip()
    md['fecha'] = _fechas(md['fecha']).dt.normalize()
    md['metros_dia'] = pd.to_numeric(md['metros_dia'], errors='coerce')
    return (md.dropna(subset=['metros_dia']).drop_duplicates(['equipo', 'fecha'], keep='last')
            .sort_values(['equipo', 'fecha']))


def cargar_hoja_opcional(ruta, hoja):
    try:
        return pd.read_excel(ruta, sheet_name=hoja)
    except Exception:
        return None


def calcular_ritmos(metros_diarios, ventana_dias=VENTANA_RITMO_DIAS):
    f_max = metros_diarios['fecha'].max()
    rec = metros_diarios[metros_diarios['fecha'] >= f_max - timedelta(days=ventana_dias)]
    ritmo_eq = rec.groupby('equipo')['metros_dia'].mean().to_dict()
    def flota(e): return 'PV' if str(e).startswith('PE') else 'DTH'
    por_flota = {}
    for e, r in ritmo_eq.items():
        por_flota.setdefault(flota(e), []).append(r)
    por_flota = {k: float(np.mean(v)) for k, v in por_flota.items()}
    return ritmo_eq, por_flota, pd.Timestamp(f_max)


FECHA_EVALUACION = None
N_SIMULACIONES = 2000
N_BOOTSTRAP = 1000
N_BOOTSTRAP_PRINCIPAL = 500


def _generadores_bootstrap(rng, clave):
    extra = np.random.default_rng([SEMILLA, zlib.crc32(str(clave).encode('utf-8'))])
    for k in range(N_BOOTSTRAP):
        yield rng if k < N_BOOTSTRAP_PRINCIPAL else extra


RESOLUCION_MEDICION_MM = 0.5
MOTIVOS_CENSURA = {'ACERO ACTUALMENTE MONTADO'}
FAMILIAS_WEIBULL_MIN_FALLAS = 8
UMBRAL_ATIPICO_MAD = 3.5
EXCLUIR_ATIPICOS_DEL_AJUSTE = True

TIPOS_UNICOS_POR_EQUIPO = ('Tricono', 'BIT DTH', 'Martillo DTH')

HORIZONTE_PLANIFICACION_DIAS = 7
HORIZONTE_INMEDIATO_DIAS = 1
HORIZONTES_ALERTA = {'Broca': (0.5, 1.0), 'Barra/martillo': (HORIZONTE_INMEDIATO_DIAS, HORIZONTE_PLANIFICACION_DIAS)}
PERCENTIL_CONSERVADOR = 10
HORIZONTE_FECHAS_DIAS = 3650

INTERVALO_TURNO_H = 12
TRONADURAS_POR_SEMANA = 3
INTERVALO_TRONADURA_H = 7 * 24 / TRONADURAS_POR_SEMANA

AUMENTO_ACERO_MAX = 0.10
NIVELES_AUMENTO_BROCAS = [0.05, 0.10, 0.25, 0.50]

FECHA_CORTE_VALIDACION = None

HORAS_CAMBIO = {
    "Tricono 12-1/4''": 0.5,
}
HORAS_ESPERA_REACTIVO = None
COSTO_HORARIO_EQUIPO_USD = {}
PRECIO_COMPONENTE_USD = {"Tricono 12-1/4''": 3900, "Tricono 9-7/8''": 2600, 'BIT DTH 6-1/2"': 700,
                         'Martillo DTH 146 mm': 4000}
LARGO_POZO_M = None
ALTURA_BANCO_M = 15.0
PASADURA_DIAMETROS = 10


def largo_pozo_m(flota):
    if LARGO_POZO_M:
        return float(LARGO_POZO_M)
    fam = FAMILIA_BROCA_FLOTA.get(flota)
    d_mm = pulg_a_mm(fam.split()[-1]) if fam else np.nan
    return ALTURA_BANCO_M + PASADURA_DIAMETROS * d_mm / 1000

HOJA_TRONADURA = "Ventanas tronadura"
HOJA_STOCK = "Stock SAP"

COLORES = {'Recambio inmediato': '#d03b3b', 'Planificar recambio': '#eda100',
           'Operación normal': '#1baf7a', 'Sin estimación': '#9e9e9e'}


def m3_validar(df, desg):
    obs = []
    d = desg.copy()
    d['obs_validacion'] = ''
    sup = d['d_act'] > d['d_nom'] + 0.1
    d.loc[sup, 'obs_validacion'] += 'diámetro actual > nominal; '
    pulg = (d['d_act'] > 0) & (d['d_act'] < d['d_nom'] / 5)
    d.loc[pulg, 'obs_validacion'] += 'posible registro en pulgadas; '
    grupo = d['flota'] + np.where(d['posicion'].str.contains('Martillo', case=False), ' martillo', ' barra')
    da_moda = d.groupby(grupo)['da'].transform(lambda s: s.mode().iloc[0])
    d.loc[d['da'] != da_moda, 'obs_validacion'] += 'DA distinto al resto de la flota; '
    d.loc[d['d_act'].fillna(0) <= 0, 'obs_validacion'] += 'sin medición; '
    d.loc[d['fecha_med'].isna() & d['flota'].notna(), 'obs_validacion'] += 'fecha de medición no válida: no se usa; '
    con_ns = d[d['ns'].notna()].sort_values('fecha_med')
    for ns, g in con_ns.groupby('ns'):
        crece = g['d_act'].diff() > 0
        d.loc[g.index[crece], 'obs_validacion'] += 'diámetro creció respecto a medición anterior; '
    for _, r in d[d['obs_validacion'] != ''].iterrows():
        obs.append(('Medición', f"{r['equipo_txt']} {r['posicion']}", r['obs_validacion'].strip('; ')))

    c = df.copy()
    c['atipico'] = False
    for _, r in c[c['descartado'] != ''].iterrows():
        eq = '' if r['equipo'] in ('None', 'nan') else f" ({r['equipo']})"
        obs.append(('Ciclo', f"{r['tipo']} serial {r['serial']}{eq}",
                    f"descartado al leer: {r['descartado']} ({r['detalle_descarte']})"))
    val = c[c['descartado'] == ''].sort_values(['censurado', 'fecha_fin'], ascending=[True, False], kind='stable')
    for i in val.index[val.duplicated(['serial', 'fecha_ini', 'equipo', 'tipo'], keep='first')]:
        c.at[i, 'descartado'] = 'duplicado'
        obs.append(('Ciclo', f"{c.at[i, 'familia']} serial {c.at[i, 'serial']} ({c.at[i, 'equipo']})",
                    'registro repetido: se usa el más reciente'))

    val = c[c['descartado'] == '']
    for i, r in val[val['censurado'] & val['tipo'].isin(TIPOS_UNICOS_POR_EQUIPO)].iterrows():
        post = val[(val['equipo'] == r['equipo']) & (val['tipo'] == r['tipo']) & (val['fecha_ini'] > r['fecha_ini'])]
        if len(post):
            c.at[i, 'descartado'] = 'retiro no registrado'
            obs.append(('Ciclo', f"{r['familia']} serial {r['serial']} ({r['equipo']})",
                        f"figura montado desde {r['fecha_ini']:%d-%m-%Y} ({r['metros']:,.0f} m) pero después se "
                        f"montaron {len(post)} {r['tipo']} en el mismo equipo: retiro no registrado, se descarta"))

    for fam, g in c[c['descartado'] == ''].groupby('familia'):
        if len(g) < 8:
            continue
        lm = np.log(g['metros'])
        mad = np.median(np.abs(lm - lm.median())) * 1.4826
        if mad == 0:
            continue
        z = (lm - lm.median()) / mad
        idx = g.index[np.abs(z) > UMBRAL_ATIPICO_MAD]
        alto = g.index[z > UMBRAL_ATIPICO_MAD]
        c.loc[alto, 'atipico'] = True
        for i in idx:
            obs.append(('Ciclo', f"{fam} serial {c.at[i, 'serial']} ({c.at[i, 'equipo']})",
                        f"{c.at[i, 'metros']:,.0f} m vs mediana {np.exp(lm.median()):,.0f} m — "
                        + ('excluido del ajuste hasta verificar' if i in alto else 'falla temprana: se conserva')))
    bit = pd.DataFrame(obs, columns=['tipo', 'elemento', 'observacion'])
    return c, d, bit


from scipy import optimize, stats
from scipy.special import gamma as fgamma, gammainc, gammaincinv


def _weibull_nll(p, t, falla):
    b, e = np.exp(p)
    with np.errstate(over='ignore', invalid='ignore'):
        z = (t / e) ** b
        v = -(np.sum(falla * (np.log(b) - b * np.log(e) + (b - 1) * np.log(t))) - np.sum(z))
    return v if np.isfinite(v) else 1e300


def _weibull_mle(t, falla):
    t = np.asarray(t, float); falla = np.asarray(falla, bool).astype(float)
    mejor = None
    for b0 in (0.7, 1.5, 3.0):
        r = optimize.minimize(_weibull_nll, [np.log(b0), np.log(np.median(t))], args=(t, falla),
                              method='L-BFGS-B')
        if mejor is None or r.fun < mejor.fun:
            mejor = r
    return tuple(np.exp(mejor.x))


def _lognormal_nll(p, t, falla):
    mu, ls = p
    s = np.exp(ls); z = (np.log(t) - mu) / s
    return -(np.sum(falla * (stats.norm.logpdf(z) - np.log(s * t))) + np.sum((1 - falla) * stats.norm.logsf(z)))


def aic_weibull_lognormal(t, falla):
    t = np.asarray(t, float); f = np.asarray(falla, bool).astype(float)
    b, e = _weibull_mle(t, f)
    r = optimize.minimize(_lognormal_nll, [np.log(np.median(t)), 0.0], args=(t, f), method='L-BFGS-B')
    return 4 + 2 * _weibull_nll(np.log([b, e]), t, f), 4 + 2 * r.fun, r.x[0], np.exp(r.x[1])


def _ciclos_ajuste(df):
    v = df[(df['descartado'] == '') & df['tipo'].isin(['Tricono', 'BIT DTH', 'Martillo DTH'])].copy()
    if EXCLUIR_ATIPICOS_DEL_AJUSTE:
        v = v[~v['atipico']]
    v['falla'] = ~v['motivo_desmontado'].isin(MOTIVOS_CENSURA)
    return v


def kaplan_meier(t, falla):
    o = np.argsort(t); t = np.asarray(t)[o]; f = np.asarray(falla)[o]
    n, s, xs, ys = len(t), 1.0, [0], [1.0]
    for i, (ti, fi) in enumerate(zip(t, f)):
        if fi:
            s *= 1 - 1 / (n - i)
            xs.append(ti); ys.append(s)
    return np.array(xs), np.array(ys)


def regimen(beta, lo, hi, n_fallas=99):
    if n_fallas < 15:
        return f'muestra pequeña ({n_fallas} fallas): régimen no concluyente'
    if lo <= 1 <= hi:
        return 'falla aleatoria (β≈1): el recambio por edad no reduce fallas; gestionar con stock y oportunidad'
    if beta > 1:
        return 'desgaste progresivo (β>1): el recambio preventivo programado sí reduce fallas en servicio'
    return 'mortalidad temprana (β<1): revisar montaje, calidad del lote o condición inicial'


def m5_weibull(df, rng):
    v = _ciclos_ajuste(df)
    filas, modelos = [], {}
    for fam, g in v.groupby('familia'):
        nf = int(g['falla'].sum())
        if nf < FAMILIAS_WEIBULL_MIN_FALLAS:
            filas.append(dict(familia=fam, n=len(g), fallas=nf, censurados=len(g) - nf,
                              observacion='fallas insuficientes para ajustar Weibull'))
            continue
        t, f = g['metros'].values, g['falla'].values
        b, e = _weibull_mle(t, f)
        boot = []
        for gen in _generadores_bootstrap(rng, fam):
            i = gen.integers(0, len(t), len(t))
            if f[i].sum() >= 3:
                boot.append(_weibull_mle(t[i], f[i]))
        boot = np.array(boot)
        blo, bhi = np.percentile(boot[:, 0], [2.5, 97.5])
        q = lambda p, bb, ee: ee * (-np.log(1 - p)) ** (1 / bb)
        kw_p = np.nan
        grupos_eq = [x['metros'].values for _, x in g[g['falla']].groupby('equipo') if len(x) >= 3]
        if len(grupos_eq) >= 2:
            kw_p = stats.kruskal(*grupos_eq).pvalue
        aic_w, aic_ln, mu_ln, s_ln = aic_weibull_lognormal(t, f)
        # sensibilidad a un solo registro: β sin el ciclo con falla más largo
        i_max = np.flatnonzero(f)[np.argmax(t[f])]
        b_sin_max = _weibull_mle(np.delete(t, i_max), np.delete(f, i_max))[0]
        modelos[fam] = dict(beta=b, eta=e, boot=boot, t=t, f=f, beta_lo=blo, beta_hi=bhi, n_fallas=nf)
        filas.append(dict(
            familia=fam, n=len(g), fallas=nf, censurados=len(g) - nf,
            beta=b, beta_IC95=f"[{blo:.2f} – {bhi:.2f}]", eta_m=e,
            B10_m=q(0.10, b, e), mediana_m=q(0.5, b, e), MTTF_m=e * fgamma(1 + 1 / b),
            kruskal_wallis_equipos_p=kw_p, AIC_weibull=aic_w, AIC_lognormal=aic_ln,
            B10_lognormal_m=float(np.exp(mu_ln + s_ln * stats.norm.ppf(0.10))),
            ciclo_mas_largo_m=float(t[i_max]), beta_sin_ciclo_mas_largo=b_sin_max,
            regimen=regimen(b, blo, bhi, nf)))
    return pd.DataFrame(filas), modelos


def validacion_temporal(df, rng):
    v = _ciclos_ajuste(df)
    f_fin_bd = v['fecha_fin'].max()
    filas = []
    for fam, g in v.groupby('familia'):
        if g['falla'].sum() < 2 * FAMILIAS_WEIBULL_MIN_FALLAS:
            continue
        corte = (pd.Timestamp(FECHA_CORTE_VALIDACION) if FECHA_CORTE_VALIDACION
                 else g.loc[g['falla'], 'fecha_fin'].quantile(0.65))
        ini_antes = g[g['fecha_ini'] <= corte].copy()
        en_curso = ini_antes['fecha_fin'].isna() | (ini_antes['fecha_fin'] > corte)
        dur = (ini_antes['fecha_fin'] - ini_antes['fecha_ini']).dt.total_seconds()
        frac = ((corte - ini_antes['fecha_ini']).dt.total_seconds() / dur).clip(0, 1).fillna(1)
        t_tr = np.where(en_curso, ini_antes['metros'] * frac, ini_antes['metros'])
        f_tr = np.where(en_curso, False, ini_antes['falla'])
        ok = t_tr > 0
        if f_tr[ok].sum() < FAMILIAS_WEIBULL_MIN_FALLAS:
            continue
        b, e = _weibull_mle(t_tr[ok], f_tr[ok])
        vel = (g['metros'] / ((g['fecha_fin'] - g['fecha_ini']).dt.total_seconds() / 86400)).median()
        q90_dias = e * (-np.log(0.1)) ** (1 / b) / vel
        te = g[(g['fecha_ini'] > corte) & (g['fecha_ini'] <= f_fin_bd - pd.Timedelta(days=q90_dias))]
        if len(te) < 5:
            continue
        fila = dict(familia=fam, fecha_corte=corte, n_ajuste=int(ok.sum()), n_prueba=len(te),
                    beta_ajuste=b, eta_ajuste=e)
        calibrado = True
        for p in (0.10, 0.50, 0.90):
            qp = e * (-np.log(1 - p)) ** (1 / b)
            eleg = te[(te['falla'] & (te['metros'] < qp)) | (te['metros'] >= qp)]
            k = int((eleg['falla'] & (eleg['metros'] < qp)).sum())
            pv = stats.binomtest(k, len(eleg), p).pvalue if len(eleg) else np.nan
            calibrado &= (pv > 0.05) if pv == pv else False
            fila[f'cuantil_P{int(p*100)}_m'] = qp
            fila[f'frac_bajo_P{int(p*100)}'] = k / len(eleg) if len(eleg) else np.nan
            fila[f'p_binomial_P{int(p*100)}'] = pv
        fila['resultado'] = 'calibrado' if calibrado else 'descalibrado: revisar'
        filas.append(fila)
    return pd.DataFrame(filas)


def politica_edad(beta, eta, aumento):
    beta = np.asarray(beta, float); eta = np.asarray(eta, float)
    z = gammaincinv(1 / beta, 1 / (1 + aumento))
    reduccion = 1 - (1 + aumento) * (1 - np.exp(-z))
    return eta * z ** (1 / beta), reduccion


def politica_p10(beta, eta):
    z = -np.log(0.9)
    P = gammainc(1 / np.asarray(beta, float), z)
    return eta * z ** (1 / np.asarray(beta, float)), 1 / P - 1, 1 - 0.1 / P


def _dias(metros, ritmo):
    return metros / ritmo if ritmo and ritmo > 0 else np.inf


def m6a_rul_weibull(df, modelos, ritmo_eq, f_eval, rng):
    mont = df[(df['descartado'] == '') & df['censurado'] & df['familia'].isin(modelos)]
    filas = []
    for _, r in mont.iterrows():
        m = modelos[r['familia']]; t = r['metros']
        if r.get('atipico', False):
            filas.append(dict(componente=r['tipo'], familia=r['familia'], equipo=str(r['equipo']).strip(),
                              posicion='', serial=r['serial'], fecha_base=f_eval, edad_m=t,
                              metodo='no proyectado: metros acumulados atípicos, revisar registro'))
            continue
        bb = m['boot'][rng.integers(0, len(m['boot']), N_SIMULACIONES)]
        u = rng.random(N_SIMULACIONES)
        tot = bb[:, 1] * ((t / bb[:, 1]) ** bb[:, 0] - np.log(1 - u)) ** (1 / bb[:, 0])
        x = tot - t
        p10, p50, p90 = np.percentile(x, [PERCENTIL_CONSERVADOR, 50, 90])
        rit = ritmo_eq.get(str(r['equipo']).strip(), 0)
        metodo = 'Weibull condicional (bootstrap)'
        if m['beta_lo'] <= 1 <= m['beta_hi']:
            metodo += ' — β≈1: la vida remanente no depende de la edad (alerta solo informativa)'
        if not rit or rit <= 0:
            metodo += f' — equipo sin metros en los últimos {VENTANA_RITMO_DIAS} días: sin fecha'
        filas.append(dict(componente=r['tipo'], familia=r['familia'], equipo=str(r['equipo']).strip(),
                          posicion='', serial=r['serial'], fecha_base=f_eval, edad_m=t,
                          desgaste_pct=np.nan, rul_P10_m=p10, rul_P50_m=p50, rul_P90_m=p90,
                          ritmo_m_dia=rit, rul_P10_dias=_dias(p10, rit), rul_P50_dias=_dias(p50, rit),
                          metodo=metodo))
    return pd.DataFrame(filas)


def m7_alertas(rul):
    r = rul.copy()

    def nivel(x):
        if pd.isna(x.get('rul_P50_m')) or not np.isfinite(x.get('rul_P50_dias', np.nan)):
            return 'Sin estimación'
        inm, plan = HORIZONTES_ALERTA['Barra/martillo' if x['componente'] == 'Barra/martillo' else 'Broca']
        if (x['desgaste_pct'] >= 1) or x['rul_P50_dias'] <= inm:
            return 'Recambio inmediato'
        if (x['desgaste_pct'] >= UMBRAL_ALERTA) or x['rul_P10_dias'] <= plan:
            return 'Planificar recambio'
        return 'Operación normal'
    r['alerta'] = r.apply(nivel, axis=1)
    def _fecha(fb, d):
        return fb + timedelta(days=float(d)) if np.isfinite(d) and d <= HORIZONTE_FECHAS_DIAS else pd.NaT
    r['fecha_limite_P10'] = [_fecha(fb, d) for fb, d in zip(r['fecha_base'], r['rul_P10_dias'].fillna(np.inf))]
    r['fecha_limite_P50'] = [_fecha(fb, d) for fb, d in zip(r['fecha_base'], r['rul_P50_dias'].fillna(np.inf))]
    orden = {'Recambio inmediato': 0, 'Planificar recambio': 1, 'Operación normal': 2, 'Sin estimación': 3}
    return r.sort_values(by=['alerta', 'rul_P10_dias'], key=lambda s: s.map(orden) if s.name == 'alerta' else s)


def cargar_ventanas(ruta):
    v = cargar_hoja_opcional(ruta, HOJA_TRONADURA)
    if v is None or v.empty:
        return None
    v = v.iloc[:, :5]
    v.columns = ['inicio', 'fin', 'fase', 'equipos', 'tonelaje_kt'][:len(v.columns)]
    v['inicio'] = _fechas(v['inicio']); v['fin'] = _fechas(v['fin'])
    if 'equipos' not in v:
        v['equipos'] = np.nan
    v['fin'] = v['fin'].fillna(v['inicio'])
    return v.dropna(subset=['inicio']).sort_values('inicio')


def m8_sincronizar(alertas, ventanas):
    if ventanas is None:
        return None
    filas = []
    for _, a in alertas[alertas['alerta'].isin(['Recambio inmediato', 'Planificar recambio'])].iterrows():
        aplica = ventanas[ventanas['equipos'].isna() |
                          ventanas['equipos'].astype(str).str.contains(a['equipo'], regex=False)]
        cand = aplica[(aplica['inicio'] >= a['fecha_base']) &
                      (aplica['inicio'] <= (a['fecha_limite_P10'] if pd.notna(a['fecha_limite_P10'])
                                            else pd.Timestamp.max))]
        if len(cand):
            w = cand.iloc[-1]
            sacrif = max((a['fecha_limite_P50'] - w['inicio']).days, 0) * a['ritmo_m_dia'] \
                if pd.notna(a['fecha_limite_P50']) else np.nan
            filas.append(dict(equipo=a['equipo'], familia=a['familia'], serial=a['serial'],
                              alerta=a['alerta'], ventana=w['inicio'], fase=w['fase'],
                              decision='Recambio en ventana de tronadura',
                              metros_vida_no_usados_P50=sacrif))
        else:
            filas.append(dict(equipo=a['equipo'], familia=a['familia'], serial=a['serial'],
                              alerta=a['alerta'], ventana=pd.NaT, fase='',
                              decision='Recambio en turno (sin ventana antes del P10)',
                              metros_vida_no_usados_P50=0.0))
    return pd.DataFrame(filas)


def familia_equipo(df):
    b = df[(df['descartado'] == '') & df['tipo'].isin(['Tricono', 'BIT DTH'])]
    return b.groupby('equipo')['familia'].agg(lambda s: s.value_counts().index[0]).to_dict()


def m9_stock(ruta, df, modelos, ritmo_eq, rul_barras):
    s = cargar_hoja_opcional(ruta, HOJA_STOCK)
    if s is None or s.empty:
        return None
    s.columns = ['codigo_sap', 'familia', 'stock_patio', 'stock_bodega', 'lead_time_dias'][:len(s.columns)]
    fam_eq = familia_equipo(df)
    filas = []
    for _, r in s.iterrows():
        fam, lt = str(r['familia']).strip(), float(r['lead_time_dias'])
        stock = float(np.nansum([pd.to_numeric(r['stock_patio'], errors='coerce'),
                                 pd.to_numeric(r['stock_bodega'], errors='coerce')]))
        if fam in modelos:
            m = modelos[fam]; mttf = m['eta'] * fgamma(1 + 1 / m['beta'])
            metros = sum(ritmo_eq.get(e, 0) for e, f in fam_eq.items() if f == fam) * lt
            demanda = metros / mttf
        else:
            g = rul_barras[rul_barras['familia'].str.contains(fam, case=False, regex=False)]
            demanda = float((g['rul_P10_dias'] <= lt).sum()) if len(g) else np.nan
        p90 = stats.poisson.ppf(0.9, demanda) if demanda == demanda else np.nan
        estado = ('Sin demanda estimable' if demanda != demanda else
                  'Quiebre probable' if stock < demanda else
                  'Reponer (bajo P90 de demanda)' if stock < p90 else 'OK')
        filas.append(dict(codigo_sap=r['codigo_sap'], familia=fam, stock_total=stock,
                          lead_time_dias=lt, demanda_esperada_LT=demanda, demanda_P90_LT=p90,
                          estado=estado))
    return pd.DataFrame(filas)


def m10_economia(df, modelos, md):
    fam_eq = familia_equipo(df)
    dias = (md['fecha'].max() - md['fecha'].min()).days + 1
    v = df[df['descartado'] == '']
    filas = []
    for fam, m in modelos.items():
        eqs = [e for e, f in fam_eq.items() if f == fam]
        metros_anio = md[md['equipo'].isin(eqs)]['metros_dia'].sum() / dias * 365
        md_fam = md[md['equipo'].isin(eqs)]['metros_dia']
        ritmo_eq_fam = float(md_fam.mean()) if len(md_fam) else np.nan
        mttf = m['eta'] * fgamma(1 + 1 / m['beta'])
        cambios = metros_anio / mttf
        g = v[v['familia'] == fam]
        rop = float((g['metros'] / g['hrs']).replace([np.inf, -np.inf], np.nan).median())
        especifico = fam in HORAS_CAMBIO
        hc = HORAS_CAMBIO.get(fam, HORAS_CAMBIO_BARRA['cota_superior']); he = HORAS_ESPERA_REACTIVO or 0
        precio = PRECIO_COMPONENTE_USD.get(fam)
        flota = 'SMART-ROC' if fam.startswith('BIT') else ('DML' if '9-7/8' in fam else 'PIT VIPER')
        ch = COSTO_HORARIO_EQUIPO_USD.get(flota)
        m_turno = ritmo_eq_fam * INTERVALO_TURNO_H / 24
        m_tronadura = ritmo_eq_fam * INTERVALO_TRONADURA_H / 24
        bb, ee = m['boot'][:, 0], m['boot'][:, 1]
        comun = dict(componente='Broca', familia=fam, beta=m['beta'], metros_anio_flota=metros_anio, MTTF_m=mttf,
                     cambios_anio=cambios, ROP_mediana_m_h=rop, horas_cambio=hc, horas_espera=he,
                     metros_entre_cambios_turno=m_turno, metros_entre_tronaduras=m_tronadura,
                     largo_pozo_m=largo_pozo_m(flota), precio_usd=precio if precio else np.nan,
                     costo_acero_base_usd_anio=cambios * precio if precio else np.nan,
                     TDC_herramienta_usd_m=precio / mttf if precio else np.nan)
        filas.append({**comun, 'escenario': 'B0', 'politica': 'Reactivo: cambio al fallar (base)',
                      'aumento_consumo': 0.0, 'brocas_extra_anio': 0.0, 'reduccion_no_programados': 0.0,
                      'frac_cambios_planificados': 0.0,
                      'horas_recuperadas_anio': 0.0, 'metros_recuperados_anio': 0.0,
                      'cambios_no_programados_anio': cambios})
        politicas = ([('B1', 'Antes del P10 (M7/M8)', None)]
                     + [(f'B{k + 2}', f'Recambio por edad, consumo +{a:.0%}', a)
                        for k, a in enumerate(NIVELES_AUMENTO_BROCAS)])
        for cod, nombre, a in politicas:
            if a is None:
                T, a_, red = politica_p10(m['beta'], m['eta'])
                _, _, red_b = politica_p10(bb, ee)
                a = float(a_)
            else:
                T, red = politica_edad(m['beta'], m['eta'], a)
                _, red_b = politica_edad(bb, ee, a)
            T, red = float(T), float(red)
            lo, hi = np.percentile(red_b, [5, 95])
            h_rec = cambios * red * (hc + he)
            extra = cambios * a
            filas.append(dict(
                **comun, escenario=cod, politica=nombre,
                edad_recambio_m=T, aumento_consumo=a, brocas_extra_anio=extra,
                frac_cambios_planificados=float(np.exp(-(T / m['eta']) ** m['beta'])),
                reduccion_no_programados=red, reduccion_IC90=f"[{lo:.0%} – {hi:.0%}]",
                cambios_no_programados_anio=cambios * (1 - red),
                horas_recuperadas_anio=h_rec, metros_recuperados_anio=h_rec * rop,
                pozos_recuperados_anio=h_rec * rop / largo_pozo_m(flota),
                horas_recuperadas_por_broca_extra=h_rec / extra if extra > 0 else np.nan,
                factible_en_cambio_turno=m_turno <= T / 4, factible_en_tronadura=m_tronadura <= T / 4,
                costo_acero_extra_usd_anio=extra * precio if precio else np.nan,
                costo_horario_equilibrio_usd_h=_equilibrio(extra * precio, h_rec) if precio else np.nan,
                TDC_equipo_usd_m=ch / rop if ch else np.nan,
                ahorro_neto_anual_usd=(h_rec * ch - extra * precio) if ch and precio else np.nan,
                nota=('t_cambio 0,5 h (OpenCodelco, 2025)' if especifico else
                      't_cambio ≤ 1 h, cota superior (Valdés Soto, 2016)')
                     + ('; sin espera reactiva (no medida)' if not HORAS_ESPERA_REACTIVO else '')))
    return pd.DataFrame(filas)


def _miles(x):
    return f"{x:,.0f}".replace(',', '.')


def figura_escenarios_tricono(econ, ruta_png, familia="Tricono 12-1/4''"):
    import matplotlib; matplotlib.use('Agg'); import matplotlib.pyplot as plt
    e = econ[(econ['familia'] == familia) & econ['escenario'].isin([f'B{k + 2}' for k in range(len(NIVELES_AUMENTO_BROCAS))])]
    if e.empty:
        return
    gris, azul, tinta, tenue = '#7F7F7F', '#1F4E9A', '#222222', '#666666'
    x = np.arange(len(e)); w = 0.36
    fig, ax = plt.subplots(figsize=(7.6, 5.0))
    b1 = ax.bar(x - w / 2 - 0.01, e['aumento_consumo'] * 100, w, color=gris, edgecolor='white', linewidth=2,
                label='Triconos adicionales (lo que se gasta)')
    b2 = ax.bar(x + w / 2 + 0.01, e['reduccion_no_programados'] * 100, w, color=azul, edgecolor='white', linewidth=2,
                label='Cambios no programados evitados (lo que se gana)')
    for rect, pct, n in zip(b1, e['aumento_consumo'], e['brocas_extra_anio']):
        ax.text(rect.get_x() + rect.get_width() / 2, rect.get_height() + 0.8, f"{pct:.0%}".replace('%', ' %') + f"\n+{n:.0f}/año",
                ha='center', va='bottom', fontsize=8.5, color=tinta)
    for rect, pct, n in zip(b2, e['reduccion_no_programados'], e['cambios_anio'] * e['reduccion_no_programados']):
        ax.text(rect.get_x() + rect.get_width() / 2, rect.get_height() + 0.8, f"{pct:.0%}".replace('%', ' %') + f"\n−{n:.0f}/año",
                ha='center', va='bottom', fontsize=8.5, color=tinta)
    ax.set_xticks(x)
    ax.set_xticklabels([f"Cambiar a los\n{_miles(t)} m\n{p:.0%} planificados".replace('%', ' %')
                        for t, p in zip(e['edad_recambio_m'], e['frac_cambios_planificados'])],
                       fontsize=9, color=tinta)
    ax.set_ylabel('% respecto del recambio actual', fontsize=9, color=tenue)
    base = econ[(econ['familia'] == familia) & (econ['escenario'] == 'B0')]
    hoy = f" ({_miles(base['cambios_anio'].iloc[0])} cambios/año)" if len(base) else ''
    ax.set_title(f"Hoy: el tricono se cambia cuando falla{hoy}.\nCada escenario lo cambia al llegar a esos metros, o antes si falla.",
                 loc='left', fontsize=9, color=tenue)
    ax.set_ylim(0, max(e['aumento_consumo'].max(), e['reduccion_no_programados'].max()) * 100 * 1.28)
    ax.yaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda v, _: f"{v:.0f} %"))
    ax.grid(axis='y', color='#e5e5e5', lw=0.8); ax.set_axisbelow(True)
    for s in ('top', 'right'):
        ax.spines[s].set_visible(False)
    ax.legend(fontsize=8.5, frameon=False, loc='upper left')
    fig.tight_layout(); fig.savefig(ruta_png, dpi=220); plt.close(fig)


def figura_tradeoff_brocas(modelos, ruta_png):
    import matplotlib; matplotlib.use('Agg'); import matplotlib.pyplot as plt
    if not modelos:
        return
    col = ['#2a78d6', '#eb6834', '#1baf7a', '#eda100']
    a = np.linspace(0.005, 1.0, 200)
    fig, ax = plt.subplots(figsize=(7.5, 4.2))
    for k, (fam, m) in enumerate(modelos.items()):
        _, red = politica_edad(m['beta'], m['eta'], a)
        bb, ee = m['boot'][:, 0], m['boot'][:, 1]
        bandas = np.array([politica_edad(bb, ee, x)[1] for x in a])
        lo, hi = np.percentile(bandas, [5, 95], axis=1)
        c = col[k % len(col)]
        ax.fill_between(a * 100, lo * 100, hi * 100, color=c, alpha=0.15, lw=0)
        ax.plot(a * 100, red * 100, color=c, lw=2, label=f"{fam} (β={m['beta']:.2f})")
        niv = np.array(NIVELES_AUMENTO_BROCAS)
        ax.scatter(niv * 100, politica_edad(m['beta'], m['eta'], niv)[1] * 100, color=c, s=22, zorder=3)
    for k, x in enumerate(NIVELES_AUMENTO_BROCAS):
        ax.annotate(f'B{k + 2}', (x * 100, 0), xytext=(0, -14), textcoords='offset points',
                    ha='center', fontsize=7.5, color='#555')
    ax.axvline(AUMENTO_ACERO_MAX * 100, color='#888', ls='--', lw=1)
    ax.text(AUMENTO_ACERO_MAX * 100 + 1, 2, f'criterio +{AUMENTO_ACERO_MAX:.0%}', fontsize=8, color='#555')
    ax.axhline(0, color='#888', lw=0.8)
    ax.set_xlabel('Aumento del consumo de brocas vs reactivo [%]')
    ax.set_ylabel('Cambios no programados evitados [%]')
    ax.set_title('Recambio por edad: lo que se gana vs lo que se gasta (banda = IC 90 % bootstrap)',
                 loc='left', fontsize=10)
    ax.legend(fontsize=8, frameon=False); ax.grid(color='#e5e5e5', lw=0.8)
    for s in ('top', 'right'):
        ax.spines[s].set_visible(False)
    fig.tight_layout(); fig.savefig(ruta_png, dpi=200); plt.close(fig)


def m11_tendencia(df, familias, ruta_png=None):
    v = df[(df['descartado'] == '') & ~df['censurado'] & ~df['atipico']]
    res, series = [], []
    for fam in [f for f in familias if (v['familia'] == f).sum() >= 12]:
        g = v[v['familia'] == fam].sort_values('fecha_fin').reset_index(drop=True)
        y = np.log(g['metros'].values)
        cl = y.mean(); sig = np.mean(np.abs(np.diff(y))) / 1.128
        ucl, lcl = cl + 3 * sig, cl - 3 * sig
        lado = np.sign(y - cl); racha = 0
        g['mediana_movil_8'] = g['metros'].rolling(8, min_periods=4).median()
        g['lc_m'], g['lcs_m'], g['lci_m'] = np.exp(cl), np.exp(ucl), np.exp(lcl)
        g['senal'] = ''
        for i in range(len(y)):
            racha = racha + 1 if i and lado[i] == lado[i - 1] else 1
            fuera = y[i] > ucl or y[i] < lcl
            if fuera or racha >= 8:
                regla = 'fuera de límites 3σ' if fuera else '8 ciclos seguidos a un lado de la media'
                g.loc[i, 'senal'] = regla
                res.append(dict(familia=fam, fecha=g['fecha_fin'].iloc[i], equipo=g['equipo'].iloc[i],
                                metros=g['metros'].iloc[i], regla=regla))
        series.append(g[['familia', 'equipo', 'serial', 'fecha_fin', 'metros', 'mediana_movil_8',
                         'lc_m', 'lcs_m', 'lci_m', 'senal']])
    serie = pd.concat(series, ignore_index=True) if series else pd.DataFrame()
    if ruta_png and len(serie):
        import matplotlib; matplotlib.use('Agg'); import matplotlib.pyplot as plt
        fams = list(serie['familia'].unique())
        fig, ax = plt.subplots(len(fams), 1, figsize=(10, 3.2 * len(fams)), squeeze=False)
        for k, fam in enumerate(fams):
            g = serie[serie['familia'] == fam]; a = ax[k, 0]
            a.plot(g['fecha_fin'], g['metros'], color='#2a78d6', lw=1.5, marker='o', ms=4)
            a.plot(g['fecha_fin'], g['mediana_movil_8'], color='#eb6834', lw=2, label='mediana móvil (8 ciclos)')
            for col, ls in (('lc_m', '-'), ('lcs_m', '--'), ('lci_m', '--')):
                a.axhline(g[col].iloc[0], color='#888', lw=1, ls=ls)
            s_ = g[g['senal'] != '']
            if len(s_):
                a.scatter(s_['fecha_fin'], s_['metros'], color='#d03b3b', zorder=5, s=40, label='señal')
            a.set_yscale('log'); a.set_ylabel('Vida [m]')
            a.set_title(f'{fam} — carta de control de vida por ciclo (escala log)', loc='left', fontsize=10)
            a.legend(fontsize=8, frameon=False)
            for sp in ('top', 'right'):
                a.spines[sp].set_visible(False)
        fig.tight_layout(); fig.savefig(ruta_png, dpi=200); plt.close(fig)
    return pd.DataFrame(res), serie


def figura_weibull(modelos, ruta_png):
    import matplotlib; matplotlib.use('Agg'); import matplotlib.pyplot as plt
    if not modelos:
        return
    fig, ax = plt.subplots(1, len(modelos), figsize=(5 * len(modelos), 3.8), squeeze=False)
    for k, (fam, m) in enumerate(modelos.items()):
        a = ax[0, k]
        xs, ys = kaplan_meier(m['t'], m['f'])
        a.step(xs, ys, where='post', color='#2a78d6', lw=2, label='Kaplan-Meier (datos)')
        x = np.linspace(0, np.percentile(m['t'], 97), 300)
        a.plot(x, np.exp(-(x / m['eta']) ** m['beta']), color='#eb6834', lw=2,
               label=f"Weibull β={m['beta']:.2f}, η={m['eta']:,.0f} m")
        a.set_title(fam, loc='left', fontsize=10); a.set_xlabel('Metros perforados')
        a.set_ylabel('Confiabilidad R(m)'); a.legend(fontsize=8, frameon=False)
        a.grid(color='#e5e5e5', lw=0.8)
        for s in ('top', 'right'):
            a.spines[s].set_visible(False)
    fig.tight_layout(); fig.savefig(ruta_png, dpi=200); plt.close(fig)


def figura_gantt(alertas, ventanas, ruta_png, max_filas=30, horizonte_dias=30):
    import matplotlib; matplotlib.use('Agg'); import matplotlib.pyplot as plt
    a = alertas[alertas['alerta'] != 'Sin estimación'].copy()
    a = a[np.isfinite(a['rul_P50_dias']) & (a['rul_P10_dias'] <= horizonte_dias)].head(max_filas)
    if a.empty:
        return
    a = a.iloc[::-1]
    fig, ax = plt.subplots(figsize=(11, 0.35 * len(a) + 1.8))
    for i, (_, r) in enumerate(a.iterrows()):
        c = COLORES[r['alerta']]
        ax.barh(i, r['rul_P50_dias'], left=r['fecha_base'], color=c, alpha=0.35, height=0.6)
        ax.barh(i, r['rul_P10_dias'], left=r['fecha_base'], color=c, height=0.6)
    if ventanas is not None:
        for _, w in ventanas.iterrows():
            ax.axvspan(w['inicio'], w['fin'] if pd.notna(w['fin']) else w['inicio'] + timedelta(hours=2),
                       color='#555', alpha=0.15, lw=0)
    x0 = a['fecha_base'].min()
    ax.set_xlim(x0, max((a['fecha_base'] + pd.to_timedelta(a['rul_P50_dias'], unit='D')).max(),
                        x0 + timedelta(days=7)))
    ax.set_yticks(range(len(a)))
    ax.set_yticklabels([f"{r['equipo']} · {r['familia']}"[:42] for _, r in a.iterrows()], fontsize=7.5)
    ax.set_title(f'Carta Gantt de recambio (próximos {horizonte_dias} días): sólida = hasta P10, clara = hasta P50',
                 loc='left', fontsize=10)
    h = [plt.Rectangle((0, 0), 1, 1, color=COLORES[k]) for k in COLORES if k != 'Sin estimación']
    fig.legend(h, [k for k in COLORES if k != 'Sin estimación'], fontsize=8, frameon=False, loc='lower center', ncol=3)
    for s in ('top', 'right'):
        ax.spines[s].set_visible(False)
    fig.autofmt_xdate(); fig.tight_layout(rect=(0, 0.04, 1, 1)); fig.savefig(ruta_png, dpi=200); plt.close(fig)


HOJA_DESGASTE = "Desgaste diametral"
TOLERANCIA_AUMENTO_MM = RESOLUCION_MEDICION_MM
UMBRAL_RUIDO_MM = 2 * RESOLUCION_MEDICION_MM
TOLERANCIA_NOMINAL_MM = 1.0
SIGMA_LECTURA_MM = None
MIN_DESGASTE_TASA_PROPIA_MM = 2 * RESOLUCION_MEDICION_MM
UMBRAL_ALERTA = 0.80


def _sigma_lectura():
    return SIGMA_LECTURA_MM if SIGMA_LECTURA_MM else RESOLUCION_MEDICION_MM / np.sqrt(12)


def _min_tasa_propia():
    return max(MIN_DESGASTE_TASA_PROPIA_MM, 3 * np.sqrt(2) * _sigma_lectura())

FAMILIA_BROCA_FLOTA = {'DML': "Tricono 9-7/8''", 'PIT VIPER': "Tricono 12-1/4''",
                       'SMART-ROC': 'BIT DTH 6-1/2"'}

HORAS_CAMBIO_BARRA = {'cota_superior': 1.0}
HORAS_CAMBIO_SET = None

ESCENARIOS_DA = [
    ("E0", "Base: DA vigente",                                1.00, "individual"),
    ("E1", "Conservador: cambio al gatillar alerta (80% DA)", 0.80, "individual"),
    ("E2", "Extendido: DA +20%",                              1.20, "individual"),
    ("E3", "Cambio sincronizado del set completo (DA vigente)", 1.00, "set"),
]
PRECIO_BARRA_USD = {'PIT VIPER barra': 10053, 'DML barra': 5642, 'SMART-ROC barra': 810,
                    'SMART-ROC martillo': 4000}


COSTO_HORARIO_REFERENCIA_USD_2019 = {
    'PIT VIPER': (243, 280, 318),
    'DML': (243, 280, 318),
    'SMART-ROC': (148, 150, 158),
}
IPC_EEUU = {'base': ('jul-2019', 256.571), 'actual': ('sep-2026', 336.940)}
FACTOR_ACTUALIZACION_USD = IPC_EEUU['actual'][1] / IPC_EEUU['base'][1]
COSTO_HORARIO_REFERENCIA_USD = {fl: tuple(round(v * FACTOR_ACTUALIZACION_USD) for v in t)
                                for fl, t in COSTO_HORARIO_REFERENCIA_USD_2019.items()}


def _texto_referencia():
    r, d = COSTO_HORARIO_REFERENCIA_USD['PIT VIPER'], COSTO_HORARIO_REFERENCIA_USD['SMART-ROC']
    return (f"rotativas {r[0]}–{r[2]} USD/h, DTH {d[0]}–{d[2]} USD/h, en USD de {IPC_EEUU['actual'][0]} "
            f"(Quispe Huisa, 2019, actualizado por IPC ×{FACTOR_ACTUALIZACION_USD:.3f})")


def _flota_de_familia(fam):
    fam = str(fam)
    if fam.startswith('BIT') or fam.startswith('SMART-ROC'):
        return 'SMART-ROC'
    return 'DML' if ('9-7/8' in fam or fam.startswith('DML')) else 'PIT VIPER'


def _decision_referencia(eq_usd_h, flota):
    lo, mid, hi = COSTO_HORARIO_REFERENCIA_USD.get(flota, (np.nan,) * 3)
    if eq_usd_h != eq_usd_h or mid != mid:
        return ''
    return 'conviene' if eq_usd_h <= lo else ('no conviene' if eq_usd_h >= hi else 'depende del costo real')


def _equilibrio(costo_extra, horas):
    return costo_extra / horas if horas and horas > 0 and costo_extra == costo_extra else np.nan


def pulg_a_mm(txt):
    s = str(txt).replace("''", "").replace('"', "").strip()
    if s.endswith("mm"):
        return float(s[:-2])
    try:
        if "-" in s:
            ent, fr = s.split("-")
            n, d = fr.split("/")
            return (float(ent) + float(n) / float(d)) * 25.4
        return float(s) * 25.4
    except Exception:
        return np.nan


def cargar_desgaste(ruta):
    d = pd.read_excel(ruta, sheet_name=HOJA_DESGASTE)
    d = d.iloc[:, :12]
    d.columns = ['fecha_med', 'flota', 'equipo_txt', 'equipo', 'ns', 'posicion', 'perf_mt',
                 'd_nom', 'd_act', 'da', 'fase', 'origen']
    d['fecha_med'] = _fechas(d['fecha_med'])
    for c in ('perf_mt', 'd_nom', 'd_act', 'da'):
        d[c] = pd.to_numeric(d[c], errors='coerce')
    d['posicion'] = d['posicion'].astype(str).str.strip()
    d['tipo'] = np.where(d['posicion'].str.contains('Martillo', case=False), 'martillo', 'barra')
    d['grupo'] = d['flota'] + ' ' + d['tipo']
    d['medido'] = (d['d_act'].fillna(0) > 0) & (d['d_act'] <= d['d_nom'] + 0.1) & d['fecha_med'].notna()
    d['desgaste_mm'] = np.where(d['medido'], d['d_nom'] - d['d_act'], np.nan)
    d['desgaste_pct'] = d['desgaste_mm'] / d['da']
    return d


def m4_tasas_campanas(desg, ritmo_eq):
    d = desg.copy()
    clave = ['equipo', 'posicion', 'fecha_med']
    dup = d.duplicated(clave, keep=False)
    filas = []
    for (eq, pos), g in d[~dup].sort_values('fecha_med').groupby(['equipo', 'posicion']):
        g = g.reset_index(drop=True)
        for i in range(1, len(g)):
            a, b = g.loc[i - 1], g.loc[i]
            dias = (b['fecha_med'] - a['fecha_med']).days
            base = dict(flota=b['flota'], grupo=b['grupo'], equipo=eq, posicion=pos,
                        fecha_ini=a['fecha_med'], fecha_fin=b['fecha_med'], dias=dias,
                        d_ini=a['d_act'], d_fin=b['d_act'], da=b['da'])
            if not (a['medido'] and b['medido']) or dias <= 0:
                filas.append({**base, 'clase': 'sin dato válido'}); continue
            delta = a['d_act'] - b['d_act']
            nueva = b['d_act'] >= b['d_nom'] - TOLERANCIA_NOMINAL_MM
            if delta < -TOLERANCIA_AUMENTO_MM and nueva:
                filas.append({**base, 'delta_mm': delta, 'clase': 'intervención (recambio)'})
            elif delta < -UMBRAL_RUIDO_MM:
                filas.append({**base, 'delta_mm': delta, 'clase': 'intervención (rotación o barra usada)'})
            else:
                rit = ritmo_eq.get(eq, np.nan)
                td = delta / dias
                filas.append({**base, 'delta_mm': delta, 'clase': 'desgaste', 'td_mm_dia': td,
                              'ritmo_hist_m_dia': rit,
                              'tf_mm_m': td / rit if rit and rit > 0 else np.nan})
    for _, r in d[dup].iterrows():
        filas.append(dict(flota=r['flota'], grupo=r['grupo'], equipo=r['equipo'], posicion=r['posicion'],
                          fecha_fin=r['fecha_med'], clase='posición duplicada sin rótulo (no emparejable)'))
    return pd.DataFrame(filas)


def estimar_error_lectura(tasas):
    d = tasas[tasas['clase'] == 'desgaste']
    piso = RESOLUCION_MEDICION_MM / np.sqrt(12)
    if d.empty:
        return piso, 0, 0
    k = int((d['delta_mm'] <= -UMBRAL_RUIDO_MM + 1e-9).sum())
    if k == 0:
        return piso, 0, len(d)
    sigma = UMBRAL_RUIDO_MM / (np.sqrt(2) * stats.norm.ppf(1 - k / len(d)))
    return max(float(sigma), piso), k, len(d)


def muestras_td(tasas, grupo, rng, n=None):
    n = n or N_SIMULACIONES
    g = tasas[(tasas['grupo'] == grupo) & (tasas['clase'] == 'desgaste')]
    if g.empty:
        return None
    i = rng.integers(0, len(g), n)
    err = rng.normal(0, np.sqrt(2) * _sigma_lectura(), n)
    td = (g['delta_mm'].values[i] + err) / g['dias'].values[i]
    return np.clip(td, 1e-4, None)


def resumen_tasas(tasas):
    t = tasas.copy()
    t['es_desgaste'] = t['clase'] == 'desgaste'
    t['es_interv'] = t['clase'].astype(str).str.startswith('intervención')
    t['es_recambio'] = t['clase'] == 'intervención (recambio)'
    t['dias_validos'] = np.where(t['clase'] != 'sin dato válido', t['dias'], 0)
    d = t[t['es_desgaste']]
    res = pd.DataFrame({
        'intervalos_desgaste': t.groupby('grupo')['es_desgaste'].sum(),
        'intervenciones': t.groupby('grupo')['es_interv'].sum(),
        'recambios': t.groupby('grupo')['es_recambio'].sum(),
        'td_media_mm_dia': d.groupby('grupo')['td_mm_dia'].mean(),
        'td_mediana_mm_dia': d.groupby('grupo')['td_mm_dia'].median(),
        'tf_media_mm_1000m': d.groupby('grupo')['tf_mm_m'].mean() * 1000,
        'delta_mediano_mm': d.groupby('grupo')['delta_mm'].median(),
        'dias_posicion_observados': t.groupby('grupo')['dias_validos'].sum(),
    })
    res['senal_ruido'] = res['delta_mediano_mm'] / (np.sqrt(2) * _sigma_lectura())
    res['intervenciones_por_posicion_anio'] = res['intervenciones'] / res['dias_posicion_observados'] * 365
    res['recambios_por_posicion_anio'] = res['recambios'] / res['dias_posicion_observados'] * 365
    return res.reset_index()


def m6b_rul_barras(desg, tasas, ritmo_eq, rng):
    ult, antiguas = mediciones_vigentes(desg)
    filas = [dict(componente='Barra/martillo', familia=r['grupo'], equipo=r['equipo'], posicion=r['posicion'],
                  serial=r['ns'], fecha_base=r['fecha_med'], desgaste_pct=r['desgaste_pct'],
                  metodo='no proyectada: medición fuera de la campaña vigente')
             for _, r in antiguas.iterrows()]
    for _, r in ult.iterrows():
        rit = ritmo_eq.get(r['equipo'], 0)
        propio = tasas[(tasas['equipo'] == r['equipo']) & (tasas['posicion'] == r['posicion'])
                       & (tasas['clase'] == 'desgaste') & (tasas['fecha_fin'] == r['fecha_med'])
                       & (tasas['delta_mm'] >= _min_tasa_propia())]
        if len(propio):
            q = propio.iloc[0]
            err = rng.normal(0, np.sqrt(2) * _sigma_lectura(), N_SIMULACIONES)
            td = np.clip((q['delta_mm'] + err) / q['dias'], 1e-4, None)
            fuente_td = 'Td propio de la posición'
        else:
            td = muestras_td(tasas, r['grupo'], rng)
            fuente_td = 'Td de la flota (posición sin intervalo propio)'
        base_extra = dict(fuente_td=fuente_td)
        base = dict(componente='Barra/martillo', familia=r['grupo'], equipo=r['equipo'],
                    posicion=r['posicion'], serial=r['ns'], fecha_base=r['fecha_med'],
                    edad_m=np.nan, desgaste_pct=r['desgaste_pct'], ritmo_m_dia=rit)
        if td is None:
            filas.append({**base, 'metodo': 'sin Td (falta segunda campaña de medición)'}); continue
        e = rng.normal(0, _sigma_lectura(), len(td))
        dias = np.clip((r['da'] - (r['desgaste_mm'] + e)) / td, 0, None)
        p10, p50, p90 = np.percentile(dias, [PERCENTIL_CONSERVADOR, 50, 90])
        filas.append({**base, **base_extra, 'td_media_mm_dia': float(td.mean()),
                      'vida_total_dias': r['da'] / float(td.mean()),
                      'rul_P10_dias': p10, 'rul_P50_dias': p50, 'rul_P90_dias': p90,
                      'rul_P10_m': p10 * rit, 'rul_P50_m': p50 * rit, 'rul_P90_m': p90 * rit,
                      'metodo': 'Degradación lineal Td entre campañas (Monte Carlo)'})
    return pd.DataFrame(filas)


def perdida_barrido(D, d0, desgaste):
    return 1 - (D**2 - d0**2) / (D**2 - (d0 - desgaste)**2)


def evaluar_escenarios(desg, tasas, df, rng):
    v = df[df['descartado'] == '']
    ult, _ = mediciones_vigentes(desg)
    vig, excluidos = campana_vigente(desg)
    filas, supuestos = [], []
    for eq in excluidos:
        g_ = desg.loc[desg['equipo'] == eq, 'grupo'].iloc[0]
        supuestos.append((g_, f'{eq} excluido: no fue medido en la campaña vigente (equipo sin actividad reciente).'))
    for grupo, gu in ult.groupby('grupo'):
        td = muestras_td(tasas, grupo, rng)
        flota = gu['flota'].iloc[0]
        if td is None:
            supuestos.append((grupo, 'Sin intervalos de desgaste entre campañas: no evaluable.')); continue
        n_obs = int(((tasas['grupo'] == grupo) & (tasas['clase'] == 'desgaste')).sum())
        gv = vig[vig['grupo'] == grupo]
        n_pos = gv.groupby('equipo')['posicion'].nunique().sum(); n_eq = gv['equipo'].nunique()
        pos_eq = n_pos / n_eq
        DA = float(gu['da'].mode().iloc[0]); d0 = float(gu['d_nom'].mode().iloc[0])
        fam = FAMILIA_BROCA_FLOTA.get(flota)
        D = pulg_a_mm(fam.split()[-1]) if fam else np.nan
        b = v[v['familia'] == fam]
        rop = float((b['metros'] / b['hrs']).replace([np.inf, -np.inf], np.nan).median()) if len(b) else np.nan
        g_obs = tasas[(tasas['grupo'] == grupo) & (tasas['clase'] == 'desgaste')]
        boots = np.array([muestras_td(tasas, grupo, gen, n=len(g_obs)).mean()
                          for gen in _generadores_bootstrap(rng, grupo)])
        td_m = float(td.mean())
        k = max(int(round(pos_eq)), 1)
        td_max = (td_m if k == 1 else
                  float(np.max(muestras_td(tasas, grupo, rng, n=k * 2000).reshape(2000, k), axis=1).mean()))
        supuestos.append((grupo, f"{n_eq} equipos × {pos_eq:.1f} posiciones; Td media {td_m:.4f} mm/día "
                                 f"(n={n_obs} intervalos); DA {DA} mm; pozo {fam} = {D:.1f} mm; "
                                 f"ROP mediana {rop:.1f} m/h"))
        if n_obs < 3:
            supuestos.append((grupo, f'Solo {n_obs} intervalo(s): valores absolutos muy inciertos.'))
        base = None
        for cod, nombre, kf, pol in ESCENARIOS_DA:
            if pol == 'set' and k == 1:
                continue
            DAs = DA * kf
            if pol == 'individual':
                barras = n_pos * td_m * 365 / DAs; eventos = barras
                barras_lo, barras_hi = ((n_pos * np.percentile(boots, [10, 90]) * 365 / DAs)
                                        if n_obs >= 3 else (np.nan, np.nan))
                vida = DAs / td_m
            else:
                barras = n_pos * td_max * 365 / DAs; eventos = barras / k
                barras_lo = barras_hi = np.nan
                vida = DAs / td_max
            h_ev = HORAS_CAMBIO_SET if pol == 'set' and HORAS_CAMBIO_SET else HORAS_CAMBIO_BARRA['cota_superior']
            horas = eventos * h_ev
            f = dict(grupo=grupo, escenario=cod, descripcion=nombre, DA_mm=round(DAs, 2), rop_m_h=rop,
                     n_equipos=n_eq, n_posiciones=n_pos,
                     vida_media_dias=vida, barras_anio=barras, barras_anio_P10=barras_lo,
                     barras_anio_P90=barras_hi, detenciones_anio=eventos,
                     horas_detencion_anio_max=horas, metros_no_perforados_anio_max=horas * rop,
                     pozos_no_perforados_anio_max=horas * rop / largo_pozo_m(flota),
                     perdida_barrido_fin_vida=perdida_barrido(D, d0, DAs) if D == D else np.nan)
            precio = PRECIO_BARRA_USD.get(grupo)
            ch = COSTO_HORARIO_EQUIPO_USD.get(flota)
            f['costo_acero_usd'] = barras * precio if precio else np.nan
            f['costo_detencion_usd'] = horas * ch if ch else np.nan
            f['costo_total_usd'] = f['costo_acero_usd'] + f['costo_detencion_usd']
            if base is None:
                base = f
            for c in ('barras_anio', 'detenciones_anio', 'costo_total_usd'):
                f['var_' + c] = f[c] / base[c] - 1 if base[c] else np.nan
            f['delta_barras_anio'] = f['barras_anio'] - base['barras_anio']
            f['delta_horas_recuperadas_anio'] = base['horas_detencion_anio_max'] - f['horas_detencion_anio_max']
            f['delta_metros_recuperados_anio'] = f['delta_horas_recuperadas_anio'] * rop
            f['delta_pozos_recuperados_anio'] = f['delta_metros_recuperados_anio'] / largo_pozo_m(flota)
            trade = f['delta_barras_anio'] > 1e-9 and f['delta_horas_recuperadas_anio'] > 1e-9
            f['horas_recuperadas_por_barra_extra'] = (f['delta_horas_recuperadas_anio'] / f['delta_barras_anio']
                                                      if trade else np.nan)
            f['metros_recuperados_por_barra_extra'] = (f['delta_metros_recuperados_anio'] / f['delta_barras_anio']
                                                       if trade else np.nan)
            f['delta_costo_acero_usd_anio'] = (f['costo_acero_usd'] - base['costo_acero_usd']) if precio else np.nan
            f['costo_horario_equilibrio_usd_h'] = (_equilibrio(f['delta_costo_acero_usd_anio'],
                                                               f['delta_horas_recuperadas_anio']) if trade else np.nan)
            f['horas_max_cambio_set_equilibrio'] = (base['horas_detencion_anio_max'] / eventos
                                                    if pol == 'set' and eventos > 0 else np.nan)
            f['advertencia'] = ('no incluye el costo de la menor velocidad de barrido al extender el DA'
                                if kf > 1 else
                                f'supone {h_ev:.1f} h por cambio de set completo (no medido)'
                                if pol == 'set' and not HORAS_CAMBIO_SET else '')
            filas.append(f)
    supuestos.append(('todos', 'Con desgaste lineal y sin costo por extender el DA, E2 reduce barras y detenciones '
                               'por construcción: su conveniencia depende de la pérdida de barrido (no costeada).'))
    return pd.DataFrame(filas), pd.DataFrame(supuestos, columns=['grupo', 'supuesto'])


def figura_escenarios(res, ruta_png):
    import matplotlib; matplotlib.use('Agg'); import matplotlib.pyplot as plt
    col = {'E0': '#2a78d6', 'E1': '#eb6834', 'E2': '#1baf7a', 'E3': '#eda100'}
    grupos = list(res['grupo'].unique())
    campos = [('barras_anio', 'Barras consumidas [barras/año]'),
              ('horas_detencion_anio_max', 'Detención por cambios [h/año, cota sup.]')]
    fig, ax = plt.subplots(len(grupos), 2, figsize=(10, 3.2 * len(grupos)), squeeze=False)
    for i, gname in enumerate(grupos):
        r = res[res['grupo'] == gname]
        for j, (campo, tit) in enumerate(campos):
            a = ax[i, j]
            bars = a.bar(r['escenario'], r[campo], color=[col[e] for e in r['escenario']],
                         width=0.6, edgecolor='white', linewidth=2)
            if campo == 'barras_anio':
                lo, hi = r['barras_anio_P10'].values, r['barras_anio_P90'].values
                m = ~np.isnan(lo)
                a.errorbar(np.arange(len(r))[m], r[campo].values[m],
                           yerr=[r[campo].values[m] - lo[m], hi[m] - r[campo].values[m]],
                           fmt='none', ecolor='#555', elinewidth=1, capsize=3)
            var = r['var_barras_anio' if campo == 'barras_anio' else 'var_detenciones_anio']
            alto = r[campo].values.copy()
            if campo == 'barras_anio':
                alto = np.fmax(alto, r['barras_anio_P90'].values)
            for rect, v_, h_, dv in zip(bars, r[campo], alto, var):
                lab = f"{v_:.1f}" + ('' if abs(dv) < 1e-9 else f"\n({dv:+.0%})")
                a.text(rect.get_x() + rect.get_width() / 2, h_, lab, ha='center', va='bottom',
                       fontsize=8, color='#333')
            a.set_title(f"{gname} — {tit.replace('Barras', 'Unidades').replace('barras/año', 'unid./año') if 'martillo' in gname else tit}",
                        fontsize=9.5, loc='left')
            p90 = r['barras_anio_P90'].max() if campo == 'barras_anio' else 0
            top = max(r[campo].max(), 0 if pd.isna(p90) else p90)
            a.set_ylim(0, top * 1.35)
            for s in ('top', 'right'):
                a.spines[s].set_visible(False)
            a.grid(axis='y', color='#e5e5e5', linewidth=0.8); a.set_axisbelow(True)
    ley = [plt.Rectangle((0, 0), 1, 1, color=col[c]) for c, *_ in ESCENARIOS_DA]
    fig.legend(ley, [f"{c}: {n}" for c, n, *_ in ESCENARIOS_DA], loc='lower center', ncol=2,
               fontsize=8.5, frameon=False)
    fig.tight_layout(rect=(0, 0.05, 1, 1))
    fig.savefig(ruta_png, dpi=200); plt.close(fig)


INTERVALO_TRONADURA_DIAS = INTERVALO_TRONADURA_H / 24


def _vida_perdida_sarta(rul, intervalo_dias):
    b = rul[(rul['componente'] == 'Barra/martillo') & rul['rul_P50_dias'].notna()].copy()
    if len(b):
        b['vida_perdida'] = (b['rul_P50_dias'] - b['rul_P10_dias']) + intervalo_dias / 2
        b['frac_vida_perdida'] = (b['vida_perdida'] / b['vida_total_dias']).clip(upper=1.0)
        b['aumento_acero'] = np.where(b['frac_vida_perdida'] < 1, 1 / (1 - b['frac_vida_perdida']) - 1, np.inf)
    return b


def contraste_hipotesis(rul, res, res_tasas, modelos=None, valid_t=None):
    filas = []
    for fam, m in (modelos or {}).items():
        vt = valid_t[valid_t['familia'] == fam] if valid_t is not None and len(valid_t) else pd.DataFrame()
        _, red = politica_edad(m['beta'], m['eta'], AUMENTO_ACERO_MAX)
        _, red_b = politica_edad(m['boot'][:, 0], m['boot'][:, 1], AUMENTO_ACERO_MAX)
        lo, hi = np.percentile(red_b, [5, 95])
        _, aum_p10, _ = politica_p10(m['beta'], m['eta'])
        if m['n_fallas'] < 15:
            ver = f"no concluyente: {m['n_fallas']} fallas"
        elif m['beta_lo'] <= 1 <= m['beta_hi']:
            ver = 'se rechaza: falla aleatoria (β≈1), anticiparse solo agrega consumo'
        elif vt.empty:
            ver = 'no concluyente: sin validación fuera de muestra'
        elif vt['resultado'].iloc[0] != 'calibrado':
            ver = 'no concluyente: modelo descalibrado fuera de muestra'
        elif lo > 0:
            ver = f'se acepta con consumo +{AUMENTO_ACERO_MAX:.0%}'
        else:
            ver = 'no concluyente: la reducción no es distinta de 0'
        filas.append(dict(
            grupo=fam, componente='Broca', politica=f'recambio por edad (consumo +{AUMENTO_ACERO_MAX:.0%})',
            reduccion_detencion_no_programada=float(red), reduccion_IC90=f"[{lo:.0%} – {hi:.0%}]",
            fuente_reduccion='modelo Weibull' + (' validado fuera de muestra' if len(vt) else ''),
            aumento_acero=AUMENTO_ACERO_MAX, aumento_acero_politica_P10=float(aum_p10), veredicto=ver))

    b = _vida_perdida_sarta(rul, INTERVALO_TRONADURA_DIAS)
    reduccion_no_prog = 1 - PERCENTIL_CONSERVADOR / 100
    for g, x in (b.groupby('familia') if len(b) else []):
        ind = x[x['fuente_td'] == 'Td propio de la posición']
        flo = x[x['fuente_td'] != 'Td propio de la posición']
        t = res_tasas[res_tasas['grupo'] == g]
        n_int = int(t['intervalos_desgaste'].iloc[0]) if len(t) else 0
        snr = float(t['senal_ruido'].iloc[0]) if len(t) else np.nan
        aum_ind = float(ind['aumento_acero'].median()) if len(ind) else np.nan
        aum_flo = float(flo['aumento_acero'].median()) if len(flo) else np.nan
        perd_ind = float(ind['frac_vida_perdida'].median()) if len(ind) else np.nan
        perd_flo = float(flo['frac_vida_perdida'].median()) if len(flo) else np.nan
        e0 = res[(res['grupo'] == g) & (res['escenario'] == 'E0')]
        req = 365 / float(e0['vida_media_dias'].iloc[0]) if len(e0) else np.nan
        obs = float(t['recambios_por_posicion_anio'].iloc[0]) if len(t) else np.nan
        if n_int < 3:
            ver = 'no concluyente: menos de 3 intervalos medidos'
        elif snr < 3:
            ver = f'no concluyente: desgaste entre campañas ≈ error de lectura (señal/ruido {snr:.1f})'
        elif pd.isna(aum_ind):
            ver = 'no concluyente: ninguna posición con desgaste propio medible'
        elif aum_ind <= AUMENTO_ACERO_MAX:
            ver = 'se acepta (condicional: calibración del P10 pendiente, 3ª campaña)'
        else:
            ver = f'se rechaza: consumo +{aum_ind:.0%} > criterio +{AUMENTO_ACERO_MAX:.0%}'
        filas.append(dict(
            grupo=g, componente='Sarta', politica='última tronadura antes del P10 de la vida remanente',
            reduccion_detencion_no_programada=reduccion_no_prog,
            fuente_reduccion='supuesto (P10 calibrado), no verificable con 2 campañas',
            senal_ruido=snr, intervalos_medidos=n_int,
            barras_con_seguimiento_individual=len(ind), barras_solo_tasa_flota=len(flo),
            vida_perdida_seguimiento_individual=perd_ind, aumento_acero_seguimiento_individual=aum_ind,
            vida_perdida_solo_tasa_flota=perd_flo, aumento_acero_solo_tasa_flota=aum_flo,
            aumento_acero=aum_ind, veredicto=ver, recambios_requeridos_por_posicion_anio=req,
            recambios_observados_por_posicion_anio=obs,
            razon_observado_requerido=obs / req if req else np.nan))
    return pd.DataFrame(filas)


def m13_escenarios_desgaste(desg, tasas, df, rng, carpeta_salida="."):
    res, sup = evaluar_escenarios(desg, tasas, df, rng)
    for _, s in sup.iterrows():
        print(f"  · {s['grupo']}: {s['supuesto']}")
    corto = {'grupo': 'grupo', 'escenario': 'esc', 'DA_mm': 'DA[mm]', 'vida_media_dias': 'vida[d]',
             'barras_anio': 'barras/año', 'var_barras_anio': 'Δbarras', 'horas_detencion_anio_max': 'h det/año',
             'metros_no_perforados_anio_max': 'm perdidos/año', 'perdida_barrido_fin_vida': 'pérd.barrido',
             'horas_recuperadas_por_barra_extra': 'h/barra extra'}
    t = res[list(corto)].rename(columns=corto)
    for c in ('Δbarras', 'pérd.barrido'):
        t[c] = t[c].map(lambda v: f"{v:+.0%}" if c == 'Δbarras' else f"{v:.0%}")
    print("\n" + t.to_string(index=False, float_format=lambda x: f"{x:,.1f}"))
    if GENERAR_FIGURAS:
        figura_escenarios(res, os.path.join(carpeta_salida, "F13_escenarios_DA.png"))
    return res, sup


HORAS_CAMBIO_TURNO = (8, 20)
VENTANA_TURNO_H = 1


def m2b_linea_base_reactiva(ruta):
    c = cargar_hoja_opcional(ruta, "Control de aceros")
    if c is None or 'time' not in c.columns:
        return None, None
    c = c.copy()
    c['fecha_hora'] = _fechas(c['time'])
    malas = c.loc[c['fecha_hora'].isna() & c['time'].notna(), 'time']
    if len(malas):
        print(f"  ATENCIÓN: en 'Control de aceros' hay {len(malas)} registro(s) con fecha no válida que no se usan, "
              f"p. ej. «{malas.iloc[0]}»")
    c = c.dropna(subset=['fecha_hora'])
    c['tipo_acero'] = c['Tipo Acero'].fillna('Sin tipo').astype(str).str.strip().replace({'nan': 'Sin tipo'})
    c['hora'] = c['fecha_hora'].dt.hour
    cerca = set()
    for h0 in HORAS_CAMBIO_TURNO:
        for k in range(-VENTANA_TURNO_H, VENTANA_TURNO_H):
            cerca.add((h0 + k) % 24)
    c['cerca_cambio_turno'] = c['hora'].isin(cerca)
    por_hora = (c.groupby(['hora', 'tipo_acero']).size().rename('n_registros').reset_index())
    res = (c.groupby('tipo_acero').agg(n_registros=('hora', 'size'),
                                       frac_cerca_cambio_turno=('cerca_cambio_turno', 'mean'))
           .reset_index())
    p0 = len(cerca) / 24
    k = int(c['cerca_cambio_turno'].sum())
    prueba = stats.binomtest(k, len(c), p0)
    total = pd.DataFrame([dict(tipo_acero='TOTAL', n_registros=len(c),
                               frac_cerca_cambio_turno=k / len(c), frac_esperada_hora_uniforme=p0,
                               p_valor_binomial=prueba.pvalue)])
    return por_hora, pd.concat([res, total], ignore_index=True)


VIGENCIA_MEDICION_DIAS = 60


def flota_de_equipo(eq, desg=None):
    if desg is not None and len(desg):
        m = desg.loc[desg['equipo'] == eq, 'flota']
        if len(m):
            return m.iloc[0]
    e = str(eq).strip()
    if e.startswith('R'):
        return 'SMART-ROC'
    return 'DML' if e in ('PE115', 'PE118') else 'PIT VIPER'


TOLERANCIA_CAMPANA_DIAS = 10


def campana_vigente(desg):
    d = desg.dropna(subset=['fecha_med'])
    if d.empty:
        return d, []
    eq_last = d.groupby('equipo')['fecha_med'].transform('max')
    corte = d['fecha_med'].max() - timedelta(days=VIGENCIA_MEDICION_DIAS)
    vig = d[(eq_last >= corte) & (d['fecha_med'] >= eq_last - timedelta(days=TOLERANCIA_CAMPANA_DIAS))]
    excluidos = sorted(set(d.loc[eq_last < corte, 'equipo']))
    return vig, excluidos


def mediciones_vigentes(desg):
    m = desg[desg['medido']]
    if m.empty:
        return m, m
    vig, _ = campana_vigente(desg)
    vig = vig[vig['medido']].sort_values('fecha_med').groupby(['equipo', 'posicion'], as_index=False).tail(1)
    ult = m.sort_values('fecha_med').groupby(['equipo', 'posicion'], as_index=False).tail(1)
    clave = set(zip(vig['equipo'], vig['posicion']))
    antiguas = ult[[(e, p) not in clave for e, p in zip(ult['equipo'], ult['posicion'])]]
    return vig, antiguas


def validacion_vida(df, modelos, ritmo_eq, res13, desg, md):
    v = df[df['descartado'] == ''].copy()
    v['dias'] = (v['fecha_fin'] - v['fecha_ini']).dt.total_seconds() / 86400
    v['flota'] = v['equipo'].map(lambda e: flota_de_equipo(e, desg))
    fam_eq = familia_equipo(df)
    filas = []
    for fam, m in modelos.items():
        g = v[v['familia'] == fam]
        cerr = g[~g['censurado'] & ~g['atipico']]
        r_eq = md.groupby('equipo')['metros_dia'].mean()
        w = g['equipo'].astype(str).str.strip().value_counts()
        w = w[w.index.isin(r_eq.index)]
        rit_m = float((r_eq[w.index] * w).sum() / w.sum()) if len(w) else np.nan
        med_m = m['eta'] * np.log(2) ** (1 / m['beta'])
        filas.append(dict(componente='Broca', familia=fam, modelo='Weibull con censura',
                          vida_modelo_mediana_m=med_m, vida_modelo_mediana_dias=med_m / rit_m,
                          vida_real_mediana_m=cerr['metros'].median(), **_vida_ciclos_cerrados(cerr)))
    if res13 is not None:
        b = v[v['tipo'].isin(['Barra Patera', 'Barra Seguidora'])]
        for _, e0 in res13[res13['escenario'] == 'E0'].iterrows():
            if 'martillo' in e0['grupo']:
                g = v[(v['tipo'] == 'Martillo DTH')]
            else:
                g = b[b['flota'] == e0['grupo'].replace(' barra', '')]
            filas.append(dict(componente='Sarta', familia=e0['grupo'], modelo='Degradación lineal Td',
                              vida_modelo_mediana_dias=e0['vida_media_dias'],
                              **_vida_ciclos_cerrados(g[~g['censurado']])))
    out = pd.DataFrame(filas)
    razon = out['vida_modelo_mediana_dias'] / out['vida_real_mediana_dias']
    notas = []
    for (_, r), q in zip(out.iterrows(), razon):
        n = []
        if r['componente'] == 'Broca':
            n.append('comparación dentro de muestra (ver r_validacion_temporal para fuera de muestra)')
        if r['ciclos_cerrados'] < 5:
            n.append(f"{r['ciclos_cerrados']} ciclos cerrados: solo orden de magnitud")
        if q == q and q > 2:
            n.append(f"el modelo da {q:.1f} veces la mediana de los ciclos cerrados "
                     f"(motivos de retiro: {r['motivos_retiro'] or 's/i'})")
            if r['ciclos_cerrados_desgaste']:
                n.append(f"{r['ciclos_cerrados_desgaste']} retiro(s) por desgaste, con mediana de "
                         f"{r['vida_real_desgaste_mediana_dias']:.0f} d")
        notas.append('; '.join(n))
    out['razon_modelo_real'] = razon
    out['nota'] = notas
    return out


def _vida_ciclos_cerrados(cerr):
    des = cerr[cerr['motivo_desmontado'].astype(str).str.upper().eq('DESGASTE')]
    hay = len(cerr) > 0
    return dict(ciclos_cerrados=len(cerr),
                vida_real_mediana_dias=cerr['dias'].median() if hay else np.nan,
                vida_real_p25_dias=cerr['dias'].quantile(.25) if hay else np.nan,
                vida_real_p75_dias=cerr['dias'].quantile(.75) if hay else np.nan,
                ciclos_cerrados_desgaste=len(des),
                vida_real_desgaste_mediana_dias=des['dias'].median() if len(des) else np.nan,
                motivos_retiro=_motivos(cerr))


def _motivos(g):
    if g is None or len(g) == 0:
        return ''
    vc = g['motivo_desmontado'].astype(str).str.title().value_counts()
    return '; '.join(f"{k} ({v})" for k, v in vc.head(3).items())


def m10b_sarta(res13, hip):
    if res13 is None or hip is None:
        return pd.DataFrame()
    filas = []
    f_sinc = 1 - PERCENTIL_CONSERVADOR / 100
    h = HORAS_CAMBIO_BARRA['cota_superior']
    for _, e0 in res13[res13['escenario'] == 'E0'].iterrows():
        hp = hip[hip['grupo'] == e0['grupo']]
        aum = float(hp['aumento_acero_seguimiento_individual'].iloc[0]) if len(hp) else np.nan
        origen_aum = 'seguimiento individual'
        if aum != aum and len(hp):
            aum = float(hp['aumento_acero_solo_tasa_flota'].iloc[0]); origen_aum = 'solo tasa de flota'
        cambios = e0['detenciones_anio']
        cambios_pred = cambios * (1 + (aum if aum == aum and np.isfinite(aum) else 0))
        h_reac = cambios * h
        h_pred = cambios_pred * (1 - f_sinc) * h
        precio = PRECIO_BARRA_USD.get(e0['grupo'])
        extra_usd = (cambios_pred - cambios) * precio if precio else np.nan
        filas.append(dict(componente='Sarta', familia=e0['grupo'], cambios_anio=cambios,
                          precio_usd=precio if precio else np.nan,
                          costo_acero_base_usd_anio=cambios * precio if precio else np.nan,
                          costo_acero_extra_usd_anio=extra_usd,
                          costo_horario_equilibrio_usd_h=_equilibrio(extra_usd, h_reac - h_pred),
                          ROP_mediana_m_h=e0['rop_m_h'], horas_cambio=h, fraccion_sincronizada=f_sinc,
                          origen_fraccion=f'política P{PERCENTIL_CONSERVADOR} + ventana semanal',
                          horas_no_programadas_reactivo=h_reac, horas_no_programadas_predictivo=h_pred,
                          horas_recuperadas_anio=h_reac - h_pred,
                          metros_recuperados_anio=(h_reac - h_pred) * e0['rop_m_h'],
                          largo_pozo_m=largo_pozo_m(_flota_de_familia(e0['grupo'])),
                          pozos_recuperados_anio=(h_reac - h_pred) * e0['rop_m_h'] / largo_pozo_m(_flota_de_familia(e0['grupo'])),
                          acero_extra_pct=aum, origen_acero_extra=origen_aum,
                          veredicto_hipotesis=hp['veredicto'].iloc[0] if len(hp) else '',
                          nota='t_cambio ≤ 1 h, cota superior (Valdés Soto, 2016); fracción sincronizada '
                               'supuesta (P10 calibrado), no verificable con 2 campañas'))
    return pd.DataFrame(filas)


RAZONES_PRECIO_COSTO_H = [0.25, 0.5, 1, 2, 4, 8, 16, 32]


def mapa_decision_e3(res13):
    if res13 is None:
        return pd.DataFrame()
    filas = []
    for _, e3 in res13[res13['escenario'] == 'E3'].iterrows():
        for r in RAZONES_PRECIO_COSTO_H:
            d = e3['delta_barras_anio'] * r - e3['delta_horas_recuperadas_anio']
            filas.append(dict(grupo=e3['grupo'], razon_precio_barra_costo_hora=r,
                              delta_costo_horas_equivalentes_anio=d,
                              conviene_E3='sí' if d < 0 else 'no'))
    return pd.DataFrame(filas)


HORAS_ESPERA_SENSIBILIDAD = [0.0, 0.5, 1.0, 2.0]
TRONADURAS_SEMANA_SENSIBILIDAD = [2, 3, 4]


def m14_sensibilidad(econ, res13, hip, rul):
    ver = (dict(zip(hip['grupo'], hip['veredicto'])) if hip is not None and len(hip) else {})
    esp = []
    for _, e in econ[econ['escenario'] != 'B0'].iterrows():
        extra = e['brocas_extra_anio']
        precio = PRECIO_COMPONENTE_USD.get(e['familia'], np.nan)
        for he in HORAS_ESPERA_SENSIBILIDAD:
            h = e['cambios_anio'] * e['reduccion_no_programados'] * (e['horas_cambio'] + he)
            esp.append(dict(componente='Broca', familia=e['familia'], escenario=e['escenario'],
                            politica=e['politica'], espera_h=he, horas_recuperadas_anio=h,
                            metros_recuperados_anio=h * e['ROP_mediana_m_h'],
                            pozos_recuperados_anio=h * e['ROP_mediana_m_h'] / largo_pozo_m(_flota_de_familia(e['familia'])),
                            aceros_extra_anio=extra, horas_por_acero_extra=h / extra if extra > 0 else np.nan,
                            costo_acero_extra_usd_anio=extra * precio,
                            costo_horario_equilibrio_usd_h=_equilibrio(extra * precio, h),
                            flota=_flota_de_familia(e['familia']),
                            veredicto_hipotesis=ver.get(e['familia'], '')))
    if res13 is not None and hip is not None and len(hip):
        f = 1 - PERCENTIL_CONSERVADOR / 100
        for _, e0 in res13[res13['escenario'] == 'E0'].iterrows():
            hp = hip[hip['grupo'] == e0['grupo']]
            if hp.empty:
                continue
            aum = hp['aumento_acero_seguimiento_individual'].iloc[0]
            if pd.isna(aum):
                aum = hp['aumento_acero_solo_tasa_flota'].iloc[0]
            aum = float(aum) if pd.notna(aum) and np.isfinite(aum) else np.nan
            cambios = e0['detenciones_anio']
            precio = PRECIO_BARRA_USD.get(e0['grupo'], np.nan)
            for he in HORAS_ESPERA_SENSIBILIDAD:
                hh = HORAS_CAMBIO_BARRA['cota_superior'] + he
                h = cambios * hh - cambios * (1 + (aum if aum == aum else 0)) * (1 - f) * hh
                extra = cambios * aum if aum == aum else np.nan
                esp.append(dict(componente='Sarta', familia=e0['grupo'], escenario='P10 + tronadura',
                                politica='última tronadura antes del P10', espera_h=he,
                                horas_recuperadas_anio=h, aceros_extra_anio=extra,
                                metros_recuperados_anio=h * e0['rop_m_h'],
                                pozos_recuperados_anio=h * e0['rop_m_h'] / largo_pozo_m(_flota_de_familia(e0['grupo'])),
                                horas_por_acero_extra=h / extra if extra == extra and extra > 0 else np.nan,
                                costo_acero_extra_usd_anio=extra * precio,
                                costo_horario_equilibrio_usd_h=_equilibrio(extra * precio, h),
                                flota=_flota_de_familia(e0['grupo']),
                                veredicto_hipotesis=ver.get(e0['grupo'], '')))
    tro = []
    for n in TRONADURAS_SEMANA_SENSIBILIDAD:
        for _, e in econ[econ['escenario'] != 'B0'].iterrows():
            m = e['metros_entre_tronaduras'] * TRONADURAS_POR_SEMANA / n
            tro.append(dict(componente='Broca', familia=e['familia'], escenario=e['escenario'],
                            tronaduras_semana=n, metros_entre_tronaduras=m,
                            edad_recambio_m=e['edad_recambio_m'], factible_en_tronadura=bool(m <= e['edad_recambio_m'] / 4)))
        b = _vida_perdida_sarta(rul, 7 / n)
        for g, x in (b.groupby('familia') if len(b) else []):
            ind = x[x['fuente_td'] == 'Td propio de la posición']
            flo = x[x['fuente_td'] != 'Td propio de la posición']
            tro.append(dict(componente='Sarta', familia=g, escenario='P10 + tronadura', tronaduras_semana=n,
                            aumento_acero_individual=float(ind['aumento_acero'].median()) if len(ind) else np.nan,
                            aumento_acero_flota=float(flo['aumento_acero'].median()) if len(flo) else np.nan,
                            veredicto_hipotesis=ver.get(g, '')))
    esp = pd.DataFrame(esp)
    if len(esp):
        ref = esp['flota'].map(lambda fl: COSTO_HORARIO_REFERENCIA_USD.get(fl, (np.nan,) * 3))
        esp['costo_ref_min_usd_h'] = [r[0] for r in ref]
        esp['costo_ref_usd_h'] = [r[1] for r in ref]
        esp['costo_ref_max_usd_h'] = [r[2] for r in ref]
        esp['decision_con_referencia'] = [_decision_referencia(q, fl) for q, fl in
                                          zip(esp['costo_horario_equilibrio_usd_h'], esp['flota'])]
        esp['ahorro_neto_ref_usd_anio'] = esp['horas_recuperadas_anio'] * esp['costo_ref_usd_h'] - esp['costo_acero_extra_usd_anio']
    return esp, pd.DataFrame(tro)


def figura_sensibilidad_espera(sens, ruta_png):
    import matplotlib; matplotlib.use('Agg'); import matplotlib.pyplot as plt
    if sens is None or sens.empty:
        return
    col = ['#2a78d6', '#eb6834', '#1baf7a', '#eda100', '#8a5cd0', '#d03b3b', '#555555']
    esc_b = f"B{NIVELES_AUMENTO_BROCAS.index(AUMENTO_ACERO_MAX) + 2}" if AUMENTO_ACERO_MAX in NIVELES_AUMENTO_BROCAS else 'B3'
    s = sens[(sens['componente'] == 'Sarta') | (sens['escenario'] == esc_b)]
    fig, ax = plt.subplots(figsize=(8, 4.4))
    for k, ((comp, fam), g) in enumerate(s.groupby(['componente', 'familia'], sort=False)):
        g = g.sort_values('espera_h')
        solido = str(g['veredicto_hipotesis'].iloc[0]).startswith('se acepta')
        ax.plot(g['espera_h'], g['horas_recuperadas_anio'], marker='o', ms=4, lw=2 if solido else 1.3,
                ls='-' if solido else '--', color=col[k % len(col)],
                label=f"{fam}" + ('' if solido else ' (no concluyente / rechazado)'))
    ax.set_xlabel('Espera por cambio no programado [h]')
    ax.set_ylabel('Horas de perforadora recuperadas [h/año]')
    ax.set_ylim(bottom=0)
    ax.set_title(f'Sensibilidad a la espera reactiva (brocas: escenario {esc_b}; sarta: P10 + tronadura)',
                 loc='left', fontsize=10)
    ax.legend(fontsize=7.5, frameon=False); ax.grid(color='#e5e5e5', lw=0.8)
    for sp in ('top', 'right'):
        ax.spines[sp].set_visible(False)
    fig.tight_layout(); fig.savefig(ruta_png, dpi=200); plt.close(fig)


def figura_costo_equilibrio(sens, ruta_png):
    import matplotlib; matplotlib.use('Agg'); import matplotlib.pyplot as plt
    if sens is None or sens.empty or 'costo_horario_equilibrio_usd_h' not in sens:
        return
    col = ['#2a78d6', '#eb6834', '#1baf7a', '#eda100', '#8a5cd0', '#d03b3b', '#555555']
    esc_b = f"B{NIVELES_AUMENTO_BROCAS.index(AUMENTO_ACERO_MAX) + 2}" if AUMENTO_ACERO_MAX in NIVELES_AUMENTO_BROCAS else 'B3'
    s = sens[((sens['componente'] == 'Sarta') | (sens['escenario'] == esc_b)) & sens['costo_horario_equilibrio_usd_h'].notna()]
    if s.empty:
        return
    fig, ax = plt.subplots(figsize=(8, 5.6))
    for k, ((comp, fam), g) in enumerate(s.groupby(['componente', 'familia'], sort=False)):
        g = g.sort_values('espera_h')
        solido = str(g['veredicto_hipotesis'].iloc[0]).startswith('se acepta')
        ax.plot(g['espera_h'], g['costo_horario_equilibrio_usd_h'], marker='o', ms=4, lw=2 if solido else 1.3,
                ls='-' if solido else '--', color=col[k % len(col)],
                label=f"{fam}" + ('' if solido else ' (no concluyente / rechazado)'))
    ax.set_yscale('log')
    usd = f"USD de {IPC_EEUU['actual'][0]}"
    for (lo, _, hi), etiqueta, c in ((COSTO_HORARIO_REFERENCIA_USD['PIT VIPER'], f'Referencia rotativas (Toquepala, {usd})', '#eb6834'),
                                     (COSTO_HORARIO_REFERENCIA_USD['SMART-ROC'], f'Referencia DTH (Toquepala, {usd})', '#888888')):
        ax.axhspan(lo, hi, color=c, alpha=0.18, lw=0, label=f'{etiqueta}: {lo}–{hi} USD/h')
    ax.set_xlabel('Espera por cambio no programado [h]')
    ax.set_ylabel('Costo horario de equilibrio [USD/h]')
    ax.set_title('El recambio predictivo conviene si una hora de perforadora vale más que la curva',
                 loc='left', fontsize=10)
    ax.legend(fontsize=7.5, frameon=False, loc='upper center', bbox_to_anchor=(0.5, -0.16), ncol=2)
    ax.grid(color='#e5e5e5', lw=0.8, which='both')
    for sp in ('top', 'right'):
        ax.spines[sp].set_visible(False)
    fig.tight_layout(); fig.savefig(ruta_png, dpi=200); plt.close(fig)


NOMBRE_EXCEL_POWERBI = "Resultados_modelo_PowerBI.xlsx"
HORIZONTE_GANTT_DIAS = 365


def _snake(c):
    import unicodedata
    c = unicodedata.normalize('NFKD', str(c)).encode('ascii', 'ignore').decode()
    c = re.sub(r'[^0-9a-zA-Z]+', '_', c).strip('_').lower()
    return c or 'col'


def tabla_gantt(alertas, desg):
    a = alertas[alertas['fecha_limite_P50'].notna() &
                (alertas['rul_P10_dias'] <= HORIZONTE_GANTT_DIAS)].copy()
    a['flota'] = a['equipo'].map(lambda e: flota_de_equipo(e, desg))
    a['tarea'] = (a['equipo'].astype(str) + ' · ' + a['familia'].astype(str)
                  + np.where(a['posicion'].fillna('').astype(str) != '',
                             ' · ' + a['posicion'].fillna('').astype(str), ''))
    a['tipo_componente'] = np.where(a['componente'] == 'Barra/martillo', 'Sarta', 'Broca')
    a['fin_programar_P10'] = a['fecha_limite_P10'].fillna(a['fecha_base'])
    g = a[['tarea', 'equipo', 'flota', 'tipo_componente', 'familia', 'posicion', 'serial', 'fecha_base',
           'fin_programar_P10', 'fecha_limite_P50', 'rul_P10_dias', 'rul_P50_dias', 'alerta']].copy()
    g = g.rename(columns={'fecha_base': 'inicio', 'fecha_limite_P50': 'fin_probable_P50'})
    g['orden_alerta'] = g['alerta'].map({'Recambio inmediato': 1, 'Planificar recambio': 2,
                                         'Operación normal': 3}).fillna(4)
    return g.sort_values(['orden_alerta', 'fin_programar_P10']).reset_index(drop=True)


def escenarios_largo(res13):
    if res13 is None:
        return pd.DataFrame()
    metricas = ['DA_mm', 'vida_media_dias', 'barras_anio', 'detenciones_anio', 'horas_detencion_anio_max',
                'metros_no_perforados_anio_max', 'perdida_barrido_fin_vida', 'var_barras_anio',
                'var_detenciones_anio', 'delta_barras_anio', 'delta_horas_recuperadas_anio',
                'horas_recuperadas_por_barra_extra']
    return res13.melt(id_vars=['grupo', 'escenario', 'descripcion'], value_vars=metricas,
                      var_name='metrica', value_name='valor')


def tabla_parametros():
    filas = [
        ('RESOLUCION_MEDICION_MM', RESOLUCION_MEDICION_MM, 'paso de lectura observado en las planillas de desgaste'),
        ('SIGMA_LECTURA_MM', _sigma_lectura(), 'estimado en M4 desde aumentos espurios de diámetro (cota inferior)'),
        ('MIN_DESGASTE_TASA_PROPIA_MM', _min_tasa_propia(), '3σ de la diferencia de dos lecturas'),
        ('UMBRAL_RUIDO_MM', UMBRAL_RUIDO_MM, 'aumento ≤ 2 pasos sin llegar al nominal = error de lectura'),
        ('PERCENTIL_CONSERVADOR', PERCENTIL_CONSERVADOR, '§5.5.4 marco teórico'),
        ('TRONADURAS_POR_SEMANA', TRONADURAS_POR_SEMANA, 'formulario de inscripción: 2–4 por semana'),
        ('INTERVALO_TRONADURA_DIAS', round(INTERVALO_TRONADURA_DIAS, 2), '7 días / tronaduras por semana'),
        ('INTERVALO_TURNO_H', INTERVALO_TURNO_H, 'turnos de 12 h'),
        ('HORIZONTE_PLANIFICACION_DIAS', HORIZONTE_PLANIFICACION_DIAS, 'plan semanal (sarta)'),
        ('HORIZONTES_ALERTA brocas [d]', str(HORIZONTES_ALERTA['Broca']), 'turno / día (vida de broca ≈ 7 d)'),
        ('AUMENTO_ACERO_MAX', AUMENTO_ACERO_MAX, 'criterio "sin aumento significativo" de la hipótesis (validar con la empresa)'),
        ('HORAS_CAMBIO_BARRA', HORAS_CAMBIO_BARRA['cota_superior'], 'Valdés Soto (2016), cota superior'),
        ('HORAS_CAMBIO tricono 12-1/4', HORAS_CAMBIO.get("Tricono 12-1/4''"), 'OpenCodelco (2025)'),
        ('VIGENCIA_MEDICION_DIAS', VIGENCIA_MEDICION_DIAS, 'criterio del modelo'),
        ('N_SIMULACIONES', N_SIMULACIONES, 'Monte Carlo'),
        ('N_BOOTSTRAP', N_BOOTSTRAP, 'réplicas de los intervalos de confianza'),
        ('SEMILLA', SEMILLA, 'reproducibilidad'),
        ('PRECIO_COMPONENTE_USD', str(PRECIO_COMPONENTE_USD), 'precios entregados por la empresa (USD/unidad)'),
        ('PRECIO_BARRA_USD', str(PRECIO_BARRA_USD), 'precios entregados por la empresa (USD/unidad)'),
        ('COSTO_HORARIO_EQUIPO_USD', str(COSTO_HORARIO_EQUIPO_USD) if COSTO_HORARIO_EQUIPO_USD else 'pendiente',
         'sin dato: se informa el costo horario de equilibrio'),
        ('ALTURA_BANCO_M', ALTURA_BANCO_M, 'altura de banco de referencia; confirmar con el plan minero'),
        ('PASADURA_DIAMETROS', PASADURA_DIAMETROS, 'criterio de diseño de la pasadura; confirmar con el plan de perforación'),
        ('Largo de pozo [m] PV / DML / SMART-ROC',
         ' / '.join(f"{largo_pozo_m(fl):.1f}" for fl in ('PIT VIPER', 'DML', 'SMART-ROC')),
         'banco + pasadura; LARGO_POZO_M lo reemplaza si se conoce'),
        ('COSTO_HORARIO_REFERENCIA_USD_2019', str(COSTO_HORARIO_REFERENCIA_USD_2019),
         'Quispe Huisa (2019), Toquepala jul-2019, USD de 2019 (mín, ponderado, máx)'),
        ('FACTOR_ACTUALIZACION_USD', round(FACTOR_ACTUALIZACION_USD, 4),
         f"IPC EE. UU. (CPI-U, BLS) {IPC_EEUU['actual'][0]} / {IPC_EEUU['base'][0]} = "
         f"{IPC_EEUU['actual'][1]} / {IPC_EEUU['base'][1]}"),
        ('COSTO_HORARIO_REFERENCIA_USD', str(COSTO_HORARIO_REFERENCIA_USD),
         f"referencia en USD de {IPC_EEUU['actual'][0]}, comparable con los precios de los aceros"),
    ]
    return pd.DataFrame(filas, columns=['parametro', 'valor', 'fuente'])


def exportar_powerbi(ruta_xlsx, tablas):
    from openpyxl import load_workbook
    from openpyxl.worksheet.table import Table, TableStyleInfo
    from openpyxl.utils import get_column_letter
    escritas = []
    with pd.ExcelWriter(ruta_xlsx, engine='openpyxl') as w:
        for nombre, t in tablas.items():
            if t is None or len(t) == 0:
                continue
            t = t.copy()
            t.columns = [_snake(c) for c in t.columns]
            t = t.loc[:, ~pd.Index(t.columns).duplicated()]
            t = t.replace([np.inf, -np.inf], np.nan)
            for c in t.columns:
                if t[c].dtype == object:
                    t[c] = t[c].map(lambda x: x if x is None or isinstance(x, (str, int, float, bool, pd.Timestamp))
                                    else str(x))
            t.to_excel(w, sheet_name=nombre[:31], index=False)
            escritas.append((nombre[:31], t.shape))
    wb = load_workbook(ruta_xlsx)
    for hoja, (nf, nc) in escritas:
        ws = wb[hoja]
        ref = f"A1:{get_column_letter(nc)}{nf + 1}"
        tb = Table(displayName='tbl_' + _snake(hoja), ref=ref)
        tb.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
        ws.add_table(tb)
        for i in range(1, nc + 1):
            ws.column_dimensions[get_column_letter(i)].width = 16
        for col in ws.iter_cols(min_row=2):
            for cell in col:
                if hasattr(cell.value, 'year'):
                    cell.number_format = 'yyyy-mm-dd'
        ws.freeze_panes = "A2"
    wb.save(ruta_xlsx)
    return escritas

def _titulo(t):
    print("\n" + "-" * 70 + f"\n{t}\n" + "-" * 70)


def main():
    for flujo in (sys.stdout, sys.stderr):
        try:
            flujo.reconfigure(encoding='utf-8', errors='replace')
        except (AttributeError, ValueError):
            pass
    print("=" * 70)
    print("MODELO PREDICTIVO DE ACEROS DE PERFORACIÓN")
    print("=" * 70)
    rng = np.random.default_rng(SEMILLA)

    if USAR_SELENIUM:
        ruta = extraer_desde_onedrive(CONFIG_ONEDRIVE)
        print(f"[M1] Archivo descargado desde OneDrive: {ruta}")
    else:
        ruta = RUTA_EXCEL
        print(f"[M1] Extracción remota desactivada (USAR_SELENIUM=False). Usando archivo local: {ruta}")
    global SIGMA_LECTURA_MM
    salida = os.path.join(os.path.dirname(os.path.abspath(ruta)), CARPETA_SALIDA)
    os.makedirs(salida, exist_ok=True)

    df = cargar_cambios(ruta)
    md = cargar_metros_diarios(ruta)
    ritmo_eq, por_flota, f_max = calcular_ritmos(md)
    f_eval = pd.Timestamp(FECHA_EVALUACION) if FECHA_EVALUACION else f_max
    desg = cargar_desgaste(ruta) if cargar_hoja_opcional(ruta, HOJA_DESGASTE) is not None else None
    if desg is None:
        n_camp = 0
    else:
        org = desg['origen'].astype(str)
        n_camp = org.str.split(' / ').str[0].nunique() if org.str.contains(' / ').any() else 1
    print(f"\n[M2] {len(df)} ciclos leídos | {(df['descartado'] == '').sum()} válidos | "
          f"metros diarios hasta {f_max.date()} | "
          f"{0 if desg is None else int(desg['medido'].sum())} mediciones diametrales en {n_camp} campaña(s)")
    if (df['descartado'] != '').any():
        print(f"     Descartados al leer: {resumen_descartes(df)}. El detalle de cada uno está en [M3].")

    _titulo("[M2b] Línea base reactiva: hora de los cambios de acero")
    lb_hora, lb_res = m2b_linea_base_reactiva(ruta)
    if lb_res is not None:
        print(lb_res.drop(columns=['p_valor_binomial']).to_string(
            index=False, float_format=lambda x: f"{x:.0%}", na_rep=''))
        tot = lb_res.iloc[-1]
        concentrado = (tot['frac_cerca_cambio_turno'] > tot['frac_esperada_hora_uniforme']
                       and tot['p_valor_binomial'] < 0.05)
        print(f"  Cambio de turno considerado: {HORAS_CAMBIO_TURNO} ±{VENTANA_TURNO_H} h. "
              "La hora es la de creación del registro.\n"
              f"  Observado {tot['frac_cerca_cambio_turno']:.1%} vs {tot['frac_esperada_hora_uniforme']:.1%} "
              f"si la hora fuera al azar (binomial p = {tot['p_valor_binomial']:.1e}): "
              + ("los cambios se concentran en el cambio de turno -> parte del recambio ya es programado."
                 if concentrado else
                 "los cambios no se concentran en la detención programada del cambio de turno -> recambio reactivo."))

    _titulo("[M3] Validación física y atípicos")
    if desg is None:
        desg = pd.DataFrame(columns=['fecha_med', 'flota', 'equipo_txt', 'equipo', 'ns', 'posicion', 'perf_mt',
                                     'd_nom', 'd_act', 'da', 'fase', 'origen', 'tipo', 'grupo', 'medido',
                                     'desgaste_mm', 'desgaste_pct'])
    df, desg, bitacora = m3_validar(df, desg)
    print(bitacora.to_string(index=False) if len(bitacora) else "  Sin observaciones.")
    print(f"  Ciclos que usa el modelo: {(df['descartado'] == '').sum()} de {len(df)}. Descartados: {resumen_descartes(df)}.")

    _titulo("[M4] Tasa de desgaste diametral entre campañas")
    validos = df[df['descartado'] == '']
    tasas = m4_tasas_campanas(desg, ritmo_eq) if desg['medido'].any() else pd.DataFrame()
    res_tasas = resumen_tasas(tasas) if len(tasas) else pd.DataFrame()
    if len(tasas) == 0 or not (tasas['clase'] == 'desgaste').any():
        print("  ATENCIÓN: no hay dos campañas de medición de una misma posición, así que no se puede\n"
              "  calcular la tasa de desgaste (Td). Agregue a la hoja 'Desgaste diametral' al menos dos\n"
              "  campañas de las mismas posiciones. Sin Td no se ejecutan M6 para barras ni M13.")
        tasas = pd.DataFrame()
    if len(tasas):
        SIGMA_LECTURA_MM, k_esp, n_par = estimar_error_lectura(tasas)
        res_tasas = resumen_tasas(tasas)
        print(tasas['clase'].value_counts().to_string())
        print(f"  Error de lectura: {k_esp} de {n_par} pares sin intervención muestran un aumento espurio de "
              f"≥ {UMBRAL_RUIDO_MM} mm -> σ por lectura ≥ {SIGMA_LECTURA_MM:.2f} mm. "
              f"Tasa propia solo si el desgaste medido ≥ {_min_tasa_propia():.1f} mm.")
        print(res_tasas.to_string(index=False, float_format=lambda x: f"{x:,.4f}" if x < 1 else f"{x:,.1f}"))
        if tasas['fecha_ini'].min() > f_max:
            print(f"  ATENCIÓN: los metros diarios terminan el {f_max.date()} y las campañas son del "
                  f"{tasas['fecha_ini'].min().date()} al {tasas['fecha_fin'].max().date()}. La tasa por metro "
                  "(tf) y la vida remanente en metros usan el ritmo de un período anterior: actualice las hojas "
                  "'Metros perforados' y 'Cambio de aceros' hasta la última campaña.")

    _titulo("[M5] Supervivencia Weibull con censura")
    weib, modelos = m5_weibull(df, rng)
    print(weib.drop(columns=['regimen', 'observacion'], errors='ignore').to_string(
        index=False, float_format=lambda x: f"{x:,.3f}" if abs(x) < 10 else f"{x:,.0f}"))
    for _, r in weib.dropna(subset=['beta']).iterrows():
        d_aic = r['AIC_weibull'] - r['AIC_lognormal']
        print(f"  · {r['familia']}: {r['regimen']}"
              + (f"\n      (AIC: la lognormal ajusta mejor por {d_aic:.1f} puntos; Weibull se mantiene por la "
                 "interpretación de β y porque su B10 es más conservador: "
                 f"{r['B10_m']:,.0f} m frente a {r['B10_lognormal_m']:,.0f} m de la lognormal, "
                 f"{r['B10_lognormal_m'] / r['B10_m'] - 1:+.0%})" if d_aic > 2 else '')
              + f"\n      (sensibilidad: sin el ciclo más largo, de {r['ciclo_mas_largo_m']:,.0f} m, "
                f"β = {r['beta_sin_ciclo_mas_largo']:.2f})")
    valid_t = validacion_temporal(df, rng)
    _titulo("[M5] Validación fuera de muestra (ajuste con ciclos antiguos, prueba con ciclos nuevos)")
    if len(valid_t):
        print(valid_t[['familia', 'fecha_corte', 'n_ajuste', 'n_prueba', 'frac_bajo_P10', 'frac_bajo_P50',
                       'frac_bajo_P90', 'p_binomial_P10', 'resultado']].to_string(
            index=False, formatters={'fecha_corte': lambda x: f"{x:%Y-%m-%d}",
                                     'p_binomial_P10': lambda x: f"{x:.2f}"},
            float_format=lambda x: f"{x:.0%}"))
        print("  Referencia si el modelo está calibrado: 10 % / 50 % / 90 %.")
    else:
        print("  Fallas insuficientes para separar ajuste y prueba.")

    _titulo("[M6–M7] Vida remanente y alertas")
    rul = pd.concat([m6a_rul_weibull(df, modelos, ritmo_eq, f_eval, rng),
                     m6b_rul_barras(desg, tasas, ritmo_eq, rng) if len(tasas) else None],
                    ignore_index=True)
    alertas = m7_alertas(rul)
    print(alertas['alerta'].value_counts().to_string())
    cols = ['equipo', 'familia', 'serial', 'fecha_base', 'rul_P10_m', 'rul_P50_m', 'rul_P10_dias', 'alerta']
    print(alertas[alertas['alerta'] != 'Sin estimación'][cols].head(15).to_string(
        index=False, float_format=lambda x: f"{x:,.1f}"))

    _titulo("[M8] Sincronización con ventanas de tronadura")
    ventanas = cargar_ventanas(ruta)
    en_alerta = alertas['alerta'].isin(['Recambio inmediato', 'Planificar recambio'])
    if ventanas is not None and ventanas['inicio'].max() < alertas.loc[en_alerta, 'fecha_base'].min():
        print(f"  El plan de tronadura cargado termina el {ventanas['inicio'].max().date()} y no cubre "
              f"el período evaluado: no se sincroniza contra fechas reales (M10 evalúa la política por edad).")
        sinc = None
    else:
        sinc = m8_sincronizar(alertas, ventanas)
    if ventanas is None:
        print(f"  Hoja '{HOJA_TRONADURA}' no disponible: no se sincroniza (falta plan de tronadura).")
    elif sinc is None:
        pass
    else:
        print(sinc['decision'].value_counts().to_string())

    _titulo("[M9] Verificación de stock SAP")
    stock = m9_stock(ruta, df, modelos, ritmo_eq, rul[rul['componente'] == 'Barra/martillo'])
    print(f"  Hoja '{HOJA_STOCK}' no disponible: no se verifica stock." if stock is None
          else stock.to_string(index=False))

    _titulo("[M10] Evaluación económica reactivo vs predictivo")
    econ = m10_economia(df, modelos, md)
    print("  Brocas: recambio por edad en una detención programada vs cambio al fallar.\n"
          "  'evitados' = cambios no programados que se eliminan; 'h/broca extra' = horas de perforadora\n"
          "  recuperadas por cada broca adicional (conviene si precio_broca / costo_hora < h/broca extra).")
    print("  Escenarios: B0 = reactivo actual (base) | B1 = cambiar antes del P10 | "
          + " | ".join(f"B{k + 2} = consumo +{a:.0%}" for k, a in enumerate(NIVELES_AUMENTO_BROCAS)))
    t10 = econ[['familia', 'escenario', 'cambios_anio', 'edad_recambio_m', 'reduccion_no_programados',
                'reduccion_IC90', 'brocas_extra_anio', 'horas_recuperadas_anio', 'horas_recuperadas_por_broca_extra',
                'factible_en_cambio_turno', 'factible_en_tronadura']].rename(columns={
        'escenario': 'esc', 'cambios_anio': 'cambios/año', 'edad_recambio_m': 'T[m]',
        'reduccion_no_programados': 'evitados', 'reduccion_IC90': 'IC90', 'brocas_extra_anio': 'brocas extra/año',
        'horas_recuperadas_anio': 'h rec/año', 'horas_recuperadas_por_broca_extra': 'h/broca extra',
        'factible_en_cambio_turno': 'en turno', 'factible_en_tronadura': 'en tronadura'})
    t10['evitados'] = t10['evitados'].map(lambda x: f"{x:+.0%}")
    print(t10.to_string(index=False, na_rep='—',
                        float_format=lambda x: f"{x:,.2f}" if abs(x) < 10 else f"{x:,.0f}"))

    _titulo("[M11] Monitoreo de tendencia de vida")
    tend, serie_tend = m11_tendencia(df, list(modelos),
                                     os.path.join(salida, "F11_tendencia_vida.png") if GENERAR_FIGURAS else None)
    print(tend.to_string(index=False) if len(tend) else "  Sin señales de cambio de régimen.")

    res13 = sup13 = None
    _titulo("[M13] Escenarios de desgaste admisible (E0 base · E1 alerta 80 % DA · E2 DA +20 % · E3 set completo)")
    if len(tasas):
        res13, sup13 = m13_escenarios_desgaste(desg, tasas, df, rng, carpeta_salida=salida)
    else:
        print("  NO SE PUDIERON EVALUAR: los escenarios E0–E3 necesitan la tasa de desgaste Td, que exige al menos\n"
              "  dos campañas de medición de una misma posición en la hoja 'Desgaste diametral'.")
    hip = contraste_hipotesis(rul, res13, res_tasas, modelos, valid_t)
    _titulo(f"[M13] Contraste de hipótesis (criterio: consumo ≤ +{AUMENTO_ACERO_MAX:.0%})")
    if len(hip):
        th = hip.reindex(columns=['componente', 'grupo', 'reduccion_detencion_no_programada', 'reduccion_IC90',
                                  'aumento_acero', 'aumento_acero_solo_tasa_flota', 'senal_ruido', 'veredicto'])
        th = th.rename(columns={'reduccion_detencion_no_programada': 'no prog. evitados', 'reduccion_IC90': 'IC90',
                                'aumento_acero': 'acero extra', 'aumento_acero_solo_tasa_flota': 'acero extra (flota)',
                                'senal_ruido': 'señal/ruido'})
        for c in ('no prog. evitados', 'acero extra', 'acero extra (flota)'):
            th[c] = th[c].map(lambda x: '' if pd.isna(x) else ('∞' if not np.isfinite(x) else f"{x:+.0%}"))
        th['señal/ruido'] = th['señal/ruido'].map(lambda x: '' if pd.isna(x) else f"{x:.1f}")
        print(th.fillna('').to_string(index=False))

    sarta = m10b_sarta(res13, hip)
    pvr = pd.concat([econ, sarta], ignore_index=True)
    if len(sarta):
        _titulo("[M10b] Sarta: recambio predictivo sincronizado vs reactivo")
        print(sarta[['familia', 'cambios_anio', 'horas_no_programadas_reactivo', 'horas_no_programadas_predictivo',
                     'horas_recuperadas_anio', 'metros_recuperados_anio', 'acero_extra_pct']].to_string(
            index=False, float_format=lambda x: f"{x:,.2f}" if x < 1 else f"{x:,.1f}"))
        print("  Solo es una cifra defendible donde el contraste de hipótesis no quedó 'no concluyente'.")

    valid = validacion_vida(df, modelos, ritmo_eq, res13, desg, md)
    _titulo("[Validación] Vida estimada por el modelo vs vida real registrada")
    print(valid[['componente', 'familia', 'vida_modelo_mediana_m', 'vida_real_mediana_m', 'vida_modelo_mediana_dias',
                 'vida_real_mediana_dias', 'razon_modelo_real', 'ciclos_cerrados', 'ciclos_cerrados_desgaste']]
          .to_string(index=False, float_format=lambda x: f"{x:,.1f}"))
    for _, r in valid[valid['nota'] != ''].iterrows():
        print(f"  · {r['familia']}: {r['nota']}")
    mapa = mapa_decision_e3(res13)

    sens_esp, sens_tro = m14_sensibilidad(econ, res13, hip, rul)
    _titulo("[M14] Sensibilidad: espera por cambio no programado y tronaduras por semana")
    if len(sens_esp):
        esc_b = f"B{NIVELES_AUMENTO_BROCAS.index(AUMENTO_ACERO_MAX) + 2}"
        t = sens_esp[(sens_esp['componente'] == 'Sarta') | (sens_esp['escenario'] == esc_b)]
        print(f"  Horas recuperadas al año según la espera (brocas: escenario {esc_b}, consumo +{AUMENTO_ACERO_MAX:.0%}):")
        print(t.pivot_table(index=['componente', 'familia'], columns='espera_h', values='horas_recuperadas_anio',
                            sort=False).to_string(float_format=lambda x: f"{x:,.1f}"))
        print("  Horas recuperadas por cada acero adicional (= razón precio/costo horario máxima para que convenga):")
        print(t.pivot_table(index=['componente', 'familia'], columns='espera_h', values='horas_por_acero_extra',
                            sort=False).to_string(float_format=lambda x: f"{x:,.2f}"))
        if t['costo_horario_equilibrio_usd_h'].notna().any():
            print("  Costo horario de equilibrio [USD/h] (con precios de la empresa): el recambio predictivo conviene\n"
                  "  si una hora de perforadora, incluida la producción diferida, vale más que este valor:")
            print(t.pivot_table(index=['componente', 'familia'], columns='espera_h',
                                values='costo_horario_equilibrio_usd_h', sort=False)
                  .to_string(float_format=lambda x: f"{x:,.0f}"))
            print(f"  Decisión con el costo horario de REFERENCIA ({_texto_referencia()};\n"
                  "  sin producción diferida):")
            print(t.pivot_table(index=['componente', 'familia'], columns='espera_h',
                                values='decision_con_referencia', aggfunc='first', sort=False).to_string())
        print(f"  Pozos recuperados al año (largo de pozo = banco {ALTURA_BANCO_M:g} m + pasadura "
              f"{PASADURA_DIAMETROS:g} diámetros; Pit Viper {largo_pozo_m('PIT VIPER'):.1f} m):")
        print(t.pivot_table(index=['componente', 'familia'], columns='espera_h', values='pozos_recuperados_anio',
                            sort=False).to_string(float_format=lambda x: f"{x:,.0f}"))
        acep = t[t['veredicto_hipotesis'].astype(str).str.startswith('se acepta')]
        if len(acep):
            r = acep.groupby('espera_h')[['horas_recuperadas_anio', 'pozos_recuperados_anio']].sum() / 12
            print(f"  Grupos con evidencia ({', '.join(acep['familia'].unique())}), por mes "
                  f"[formulario: 8–12 h/mes ≈ 20 pozos/mes]:")
            print(r.rename(columns={'horas_recuperadas_anio': 'horas/mes', 'pozos_recuperados_anio': 'pozos/mes'})
                  .to_string(float_format=lambda x: f"{x:,.1f}"))
    gasto = pd.concat([econ[econ['escenario'] == 'B0'][['componente', 'familia', 'cambios_anio', 'precio_usd',
                                                        'costo_acero_base_usd_anio']],
                       sarta[['componente', 'familia', 'cambios_anio', 'precio_usd', 'costo_acero_base_usd_anio']]
                       if len(sarta) and 'precio_usd' in sarta else None], ignore_index=True)
    if gasto['costo_acero_base_usd_anio'].notna().any():
        print("  Gasto anual en aceros con el recambio reactivo actual (escenario base):")
        print(gasto.to_string(index=False, float_format=lambda x: f"{x:,.0f}"))
        print(f"  Total: USD {gasto['costo_acero_base_usd_anio'].sum():,.0f} al año")
    if len(sens_tro):
        tb = sens_tro[sens_tro['componente'] == 'Broca']
        print("  Brocas: ¿cabe el recambio entre evacuaciones? (por tronaduras/semana)")
        print(tb.pivot_table(index=['familia', 'escenario'], columns='tronaduras_semana',
                             values='factible_en_tronadura', aggfunc='first').replace({True: 'sí', False: 'no'}).to_string())
        ts = sens_tro[sens_tro['componente'] == 'Sarta']
        if len(ts):
            print("  Sarta: acero extra por sincronizar con la tronadura (seguimiento individual):")
            print(ts.pivot_table(index='familia', columns='tronaduras_semana', values='aumento_acero_individual')
                  .to_string(float_format=lambda x: f"{x:+.1%}"))

    if GENERAR_FIGURAS:
        figura_weibull(modelos, os.path.join(salida, "F5_weibull_confiabilidad.png"))
        figura_tradeoff_brocas(modelos, os.path.join(salida, "F10_tradeoff_brocas.png"))
        figura_escenarios_tricono(econ, os.path.join(salida, "F16_escenarios_tricono.png"))
        figura_sensibilidad_espera(sens_esp, os.path.join(salida, "F14_sensibilidad_espera.png"))
        figura_costo_equilibrio(sens_esp, os.path.join(salida, "F15_costo_equilibrio.png"))
        figura_gantt(alertas, ventanas, os.path.join(salida, "F12_gantt_recambio.png"))
    dim_eq = pd.DataFrame({'equipo': sorted(set(md['equipo']) | set(desg['equipo'].dropna()))})
    dim_eq['flota'] = dim_eq['equipo'].map(lambda e: flota_de_equipo(e, desg))
    dim_eq['ritmo_m_dia'] = dim_eq['equipo'].map(ritmo_eq).fillna(0)
    dim_eq['activo_ultimas_semanas'] = dim_eq['ritmo_m_dia'] > 0
    dim_eq['familia_broca'] = dim_eq['equipo'].map(familia_equipo(df))
    f_metros = md.assign(flota=md['equipo'].map(lambda e: flota_de_equipo(e, desg)))
    f_ciclos = df.assign(dias=(df['fecha_fin'] - df['fecha_ini']).dt.total_seconds() / 86400,
                         flota=df['equipo'].map(lambda e: flota_de_equipo(e, desg))).drop(columns='detalle_descarte')
    meta = pd.DataFrame([dict(fecha_ejecucion=pd.Timestamp.now().floor('s'), base_datos=os.path.basename(ruta),
                              metros_hasta=f_max, campanas_desgaste=n_camp,
                              ultima_medicion=desg['fecha_med'].max() if len(desg) else pd.NaT,
                              sigma_lectura_mm=_sigma_lectura(),
                              periodos_desalineados=bool(len(tasas) and tasas['fecha_ini'].min() > f_max))])
    tablas = {
        'meta_ejecucion': meta, 'parametros': tabla_parametros(),
        'dim_equipo': dim_eq, 'f_metros_diarios': f_metros, 'f_ciclos_aceros': f_ciclos,
        'f_mediciones_desgaste': desg, 'f_intervalos_campanas': tasas,
        'r_tasas_grupo': res_tasas, 'r_weibull': weib, 'r_validacion_temporal': valid_t, 'r_alertas_rul': alertas,
        'r_gantt': tabla_gantt(alertas, desg), 'r_ventanas_tronadura': ventanas,
        'r_sincronizacion': sinc, 'r_stock_sap': stock,
        'r_escenarios_da': res13, 'r_escenarios_largo': escenarios_largo(res13), 'r_escenarios_brocas': econ,
        'r_supuestos_escenarios': sup13, 'r_mapa_decision_e3': mapa,
        'r_sens_espera': sens_esp, 'r_sens_tronaduras': sens_tro,
        'r_contraste_hipotesis': hip, 'r_predictivo_vs_reactivo': pvr,
        'r_linea_base_por_hora': lb_hora, 'r_linea_base_resumen': lb_res,
        'r_validacion_vida': valid, 'r_tendencia_senales': tend, 'r_tendencia_serie': serie_tend,
        'r_bitacora_validacion': bitacora,
    }
    ruta_pbi = os.path.join(salida, NOMBRE_EXCEL_POWERBI)
    escritas = exportar_powerbi(ruta_pbi, tablas)
    print(f"\n[M12] Excel para Power BI: {ruta_pbi}  ({len(escritas)} tablas)")
    print(f"      Figuras de apoyo en: {salida}" if GENERAR_FIGURAS else "")
    return df


if __name__ == "__main__":
    main()
