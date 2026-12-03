"""Verificador estático de módulos VBA (sin Excel).

No reemplaza la compilación real (Depurar > Compilar VBAProject), pero atrapa los
errores más comunes antes de importar el módulo:
  1. Bloques sin cerrar (Sub/Function/If/For/Do/With/Select).
  2. Identificadores sin declarar (el módulo usa Option Explicit).
  3. Líneas de más de 1.023 caracteres o más de 24 continuaciones ( _).
  4. Caracteres que no existen en Windows-1252 (el .bas se guarda en esa codificación).
  6. Llamadas a procedimientos del módulo con una cantidad de argumentos que no calza con su firma.
  5. Nombres declarados dos veces en el módulo o en un procedimiento ("nombre ambiguo" / "declaración duplicada").

Uso:  python3 -I lint_vba.py ruta/modulo.bas [otro.bas ...]
El archivo puede estar en UTF-8 o en Windows-1252.
"""
import re
import sys

PALABRAS = set("""
absolute addressof alias and any array as base binary boolean byref byte byval call case cbool cbyte ccur cdate cdbl cdec
cint clng const csng cstr currency cvar cverr date decimal declare defbool defbyte defcur defdate defdbl defint deflng
defobj defsng defstr defvar dim do double each else elseif empty end enum eqv erase error event exit false for friend
function get global gosub goto if imp implements in input integer is let lib like long loop lset me mod new next not nothing
null object on option optional or paramarray preserve print private property public raiseevent redim rem resume return
rset select set single static step stop string sub then to true type typeof until variant wend while with withevents xor
""".split())

CONOCIDOS = set("""
application thisworkbook workbooks workbook worksheet worksheets range cells rows columns names sheets activesheet
format chrw chr left right mid len instr instrrev ucase lcase trim ltrim rtrim replace split join cstr clng cdbl cdate cdec val int
abs isnumeric isdate isempty isnull iserror vartype array ubound lbound environ dir mkdir msgbox inputbox createobject
timer now date dateadd dateserial day month year iif rgb chr err number description raise exists add item count
screenupdating enableevents calculation statusbar cursor goto xlcalculationmanual xlcalculationautomatic xlwait xldefault
xlup xltoleft xlvalues xlpart xlbyrows xlprevious find after what lookin lookat searchorder searchdirection
strconv modcustodia modpruebas freefile open output ismissing strcomp activecell activesheet filename updatelinks readonly local close savechanges saveas savecopyas resize value value2 clearcontents entirerow hidden
unprotect protect password drawingobjects contents scenarios userinterfaceonly allowformattingcolumns allowfiltering
autofilter autofiltermode filtermode showalldata mergearea interior color font visible refersto delete name path fullname
getopenfilename select activate vbcrlf vbyes vbno vbok vbyesno vbquestion vbinformation vbexclamation vbcritical
vbdefaultbutton2 vbobjecterror vbdouble vbstring vbboolean vbdirectory vbbinarycompare path pathseparator
""".split())

ANCHO_MAX = 1023
CONT_MAX = 24


def quitar_cadenas_y_comentarios(linea):
    """Devuelve la línea sin literales de texto ni comentarios."""
    sal, en_cad, i = [], False, 0
    while i < len(linea):
        ch = linea[i]
        if en_cad:
            if ch == '"':
                if i + 1 < len(linea) and linea[i + 1] == '"':
                    i += 1
                else:
                    en_cad = False
        else:
            if ch == '"':
                en_cad = True
                sal.append('""')
            elif ch == "'":
                break
            else:
                sal.append(ch)
        i += 1
    return "".join(sal)


def partir_sentencias(s):
    """Separa sentencias por ':' (ignora ':=' y etiquetas al inicio)."""
    out, actual, prof = [], "", 0
    i = 0
    while i < len(s):
        ch = s[i]
        if ch == "(":
            prof += 1
        elif ch == ")":
            prof -= 1
        if ch == ":" and prof == 0:
            if i + 1 < len(s) and s[i + 1] == "=":
                actual += ":="
                i += 2
                continue
            out.append(actual)
            actual = ""
        else:
            actual += ch
        i += 1
    out.append(actual)
    return [x.strip() for x in out if x.strip()]


def partes_coma(s):
    out, actual, prof = [], "", 0
    for ch in s:
        if ch == "(":
            prof += 1
        elif ch == ")":
            prof -= 1
        if ch == "," and prof == 0:
            out.append(actual)
            actual = ""
        else:
            actual += ch
    out.append(actual)
    return out


def ident_inicial(s):
    m = re.match(r"\s*(?:Optional\s+|ByVal\s+|ByRef\s+|ParamArray\s+|WithEvents\s+)*([A-Za-z_][A-Za-z0-9_]*)", s, re.I)
    return m.group(1).lower() if m else None


def revisar(ruta):
    raw = open(ruta, "rb").read()
    try:
        texto = raw.decode("utf-8")
    except UnicodeDecodeError:
        texto = raw.decode("cp1252")
    problemas = []

    # 4. caracteres fuera de cp1252
    for n, linea in enumerate(texto.splitlines(), 1):
        for ch in linea:
            try:
                ch.encode("cp1252")
            except UnicodeEncodeError:
                problemas.append(f"L{n}: carácter fuera de Windows-1252: {ch!r} (U+{ord(ch):04X})")

    # unir continuaciones
    fisicas = texto.splitlines()
    logicas, cur, ini, ncont = [], "", 0, 0
    for n, linea in enumerate(fisicas, 1):
        if len(linea) > ANCHO_MAX:
            problemas.append(f"L{n}: línea de {len(linea)} caracteres (máx. {ANCHO_MAX})")
        sin = linea.rstrip()
        if not cur:
            ini = n
            ncont = 0
        if sin.endswith(" _"):
            cur += sin[:-2] + " "
            ncont += 1
            if ncont > CONT_MAX:
                problemas.append(f"L{ini}: más de {CONT_MAX} continuaciones de línea")
        else:
            cur += sin
            logicas.append((ini, cur))
            cur = ""

    # 1 y 2: pasada por procedimientos
    globales = set()
    vistos_globales = {}
    for n, l in logicas:
        s = quitar_cadenas_y_comentarios(l).strip()
        m = re.match(r"(?:Public|Private|Friend)?\s*(?:Static\s+)?(?:Sub|Function|Property\s+(?:Get|Let|Set))\s+([A-Za-z_]\w*)", s, re.I)
        if m:
            nm = m.group(1).lower()
            if nm in vistos_globales:
                problemas.append(f"L{n}: nombre duplicado en el módulo: '{m.group(1)}' (ya declarado en L{vistos_globales[nm]}) -> en VBA es 'nombre ambiguo'")
            vistos_globales.setdefault(nm, n)
            globales.add(nm)
            continue
        m = re.match(r"(?:Public|Private|Global)\s+(?:Const\s+)?(?!Sub|Function)(.*)", s, re.I)
        if m and not re.match(r"(?:Sub|Function)\b", m.group(1), re.I):
            for p in partes_coma(m.group(1)):
                p = re.sub(r"^\s*Const\s+", "", p, flags=re.I)
                i = ident_inicial(p)
                if i:
                    if i in vistos_globales:
                        problemas.append(f"L{n}: nombre duplicado en el módulo: '{i}' (ya declarado en L{vistos_globales[i]}) -> en VBA es 'nombre ambiguo'")
                    vistos_globales.setdefault(i, n)
                    globales.add(i)

    procedimientos = set()
    for n, l in logicas:
        mm = re.match(r"\s*(?:Public\s+|Private\s+|Friend\s+)?(?:Static\s+)?(?:Sub|Function)\s+([A-Za-z_]\w*)", quitar_cadenas_y_comentarios(l), re.I)
        if mm:
            procedimientos.add(mm.group(1).lower())
    pila, proc, locales = [], None, set()
    for n, l in logicas:
        s = quitar_cadenas_y_comentarios(l).strip()
        if not s or s.lower().startswith(("attribute ", "option ", "rem ", "#")):
            continue
        # procedimiento
        m = re.match(r"(?:Public\s+|Private\s+|Friend\s+)?(?:Static\s+)?(Sub|Function|Property\s+\w+)\s+([A-Za-z_]\w*)\s*(\(.*\))?", s, re.I)
        if m:
            if proc:
                problemas.append(f"L{n}: '{m.group(2)}' empieza sin cerrar '{proc[0]}' (L{proc[1]})")
            proc = (m.group(2), n, m.group(1).split()[0].lower())
            pila = []
            locales = {m.group(2).lower()}
            dim_locales = set()
            args = m.group(3) or ""
            args = args.strip()[1:-1] if args else ""
            for p in partes_coma(args):
                i = ident_inicial(p)
                if i:
                    locales.add(i)
                    dim_locales.add(i)
            continue
        if re.match(r"End\s+(Sub|Function|Property)\b", s, re.I):
            if pila:
                problemas.append(f"L{n}: '{proc[0]}' termina con bloques abiertos: {pila}")
            proc = None
            continue
        if proc is None:
            if re.match(r"(?:Public|Private)\s+", s, re.I):
                continue
            problemas.append(f"L{n}: código fuera de un procedimiento: {s[:60]}")
            continue

        sentencias = partir_sentencias(s)
        for st in sentencias:
            # etiqueta
            if re.fullmatch(r"[A-Za-z_]\w*", st) and l.strip().lower().startswith(st.lower() + ":") and not re.match(r"(?:Exit|End)\b", st, re.I):
                locales.add(st.lower())
                continue
            # declaraciones
            md = re.match(r"(?:Dim|Static|Const|Private\s+Const)\s+(.*)", st, re.I)
            if md:
                for p in partes_coma(md.group(1)):
                    i = ident_inicial(p)
                    if i:
                        if i in dim_locales:
                            problemas.append(f"L{n}: '{i}' declarada dos veces en '{proc[0]}' (o repite un argumento) -> error de compilación")
                        dim_locales.add(i)
                        locales.add(i)
                        if i in procedimientos and i != (proc[0].lower() if proc else ""):
                            problemas.append(f"L{n}: la variable '{i}' tapa al procedimiento del mismo nombre (VBA no distingue mayúsculas)")
                continue
            # apertura/cierre de bloques
            sl = st.lower()
            if re.match(r"if\b.*\bthen\s*$", sl):
                pila.append(("if", n))
            elif re.match(r"if\b.*\bthen\b.+", sl):
                pass  # If de una línea
            elif re.match(r"end\s+if\b", sl):
                if not pila or pila[-1][0] != "if":
                    problemas.append(f"L{n}: 'End If' sin 'If' abierto")
                else:
                    pila.pop()
            elif re.match(r"select\s+case\b", sl):
                pila.append(("select", n))
            elif re.match(r"end\s+select\b", sl):
                if not pila or pila[-1][0] != "select":
                    problemas.append(f"L{n}: 'End Select' sin 'Select Case' abierto")
                else:
                    pila.pop()
            elif re.match(r"with\b", sl):
                pila.append(("with", n))
            elif re.match(r"end\s+with\b", sl):
                if not pila or pila[-1][0] != "with":
                    problemas.append(f"L{n}: 'End With' sin 'With' abierto")
                else:
                    pila.pop()
            elif re.match(r"for\b", sl):
                pila.append(("for", n))
            elif re.match(r"next\b", sl):
                if not pila or pila[-1][0] != "for":
                    problemas.append(f"L{n}: 'Next' sin 'For' abierto")
                else:
                    pila.pop()
            elif re.match(r"do\b", sl):
                pila.append(("do", n))
            elif re.match(r"loop\b", sl):
                if not pila or pila[-1][0] != "do":
                    problemas.append(f"L{n}: 'Loop' sin 'Do' abierto")
                else:
                    pila.pop()

            # identificadores usados
            u = re.sub(r"\.\s*[A-Za-z_]\w*", ".", st)             # miembros tras '.'
            u = re.sub(r"[A-Za-z_]\w*\s*:=", "", u)               # argumentos con nombre
            u = re.sub(r"\b(?:GoTo|GoSub|Resume)\s+[A-Za-z_]\w*", "", u, flags=re.I)   # etiquetas
            u = re.sub(r"&H[0-9A-F]+", "", u, flags=re.I)
            u = re.sub(r"\b\d+(\.\d+)?\b", "", u)
            for tok in re.findall(r"[A-Za-z_][A-Za-z0-9_]*", u):
                t = tok.lower()
                if t in PALABRAS or t in CONOCIDOS or t in locales or t in globales:
                    continue
                if t.startswith(("vb", "xl", "mso")):
                    continue
                problemas.append(f"L{n}: identificador no declarado: '{tok}'  [{proc[0]}]")
    if proc:
        problemas.append(f"Fin de archivo: '{proc[0]}' (L{proc[1]}) sin cerrar")
    problemas += revisar_llamadas(logicas)
    return sorted(set(problemas), key=lambda x: (int(re.match(r"L(\d+)", x).group(1)) if x.startswith("L") else 10**9, x))


def _args_nivel0(txt):
    """Cuenta argumentos de nivel 0 en una cadena (paréntesis balanceados). Cadena vacía -> 0."""
    txt = txt.strip()
    if not txt:
        return 0
    n, prof = 1, 0
    for ch in txt:
        if ch in "([":
            prof += 1
        elif ch in ")]":
            prof -= 1
        elif ch == "," and prof == 0:
            n += 1
    return n


def revisar_llamadas(logicas):
    """Compara cada llamada a un Sub/Function del módulo con su firma (cantidad de argumentos)."""
    firmas = {}
    for n, l in logicas:
        s = quitar_cadenas_y_comentarios(l).strip()
        m = re.match(r"(?:Public\s+|Private\s+|Friend\s+)?(?:Static\s+)?(Sub|Function)\s+([A-Za-z_]\w*)\s*(?:\((.*)\))?", s, re.I)
        if m:
            ps = [x.strip() for x in partes_coma(m.group(3) or "") if x.strip()]
            firmas[m.group(2).lower()] = (len(ps), sum(1 for x in ps if not re.match(r"(Optional|ParamArray)\b", x, re.I)),
                                          any(re.match(r"ParamArray\b", x, re.I) for x in ps), m.group(2))
    problemas = []
    for n, l in logicas:
        s = quitar_cadenas_y_comentarios(l).strip()
        if not s or re.match(r"(Public\s+|Private\s+|Friend\s+)?(Static\s+)?(Sub|Function)\b|End\s+(Sub|Function)", s, re.I):
            continue
        for st in partes_sentencias_simple(s):
            # llamada como sentencia, sin paréntesis: Nombre arg1, arg2
            m = re.match(r"(?:Call\s+)?([A-Za-z_]\w*)(?:\s+(.*))?$", st, re.I)
            if m and m.group(1).lower() in firmas and not re.match(r"\s*(=|\()", st[len(m.group(1)):], re.I):
                nom = m.group(1).lower()
                total, req, pa, orig = firmas[nom]
                na = _args_nivel0(m.group(2) or "")
                if (na < req) or (not pa and na > total):
                    problemas.append(f"L{n}: llamada a {orig} con {na} argumento(s); la firma acepta {req}..{total}")
            # llamadas con paréntesis dentro de expresiones: Nombre(a, b)
            for nom, (total, req, pa, orig) in firmas.items():
                for mm in re.finditer(r"(?<![\w.])%s\s*\(" % re.escape(orig), st, re.I):
                    i, prof, j = mm.end(), 1, mm.end()
                    while j < len(st) and prof:
                        prof += (st[j] in "(") - (st[j] in ")")
                        j += 1
                    na = _args_nivel0(st[i:j - 1])
                    if (na < req) or (not pa and na > total):
                        problemas.append(f"L{n}: llamada a {orig}(...) con {na} argumento(s); la firma acepta {req}..{total}")
    return problemas


def partes_sentencias_simple(s):
    return partir_sentencias(s)


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(2)
    rc = 0
    for ruta in sys.argv[1:]:
        pr = revisar(ruta)
        print(f"== {ruta}: {len(pr)} observación(es)")
        for p in pr:
            print("  ", p)
        rc = rc or (1 if pr else 0)
    sys.exit(rc)
