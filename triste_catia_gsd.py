import win32com.client

# --- Constantes iguais às do VBA ---
CST_START_CURVE = 1
CST_END_CURVE = 11
CST_START_LOFT = 2
CST_END_LOFT = 22
CST_START_COORD = 3
CST_END_COORD = 33
CST_ERROR_COOL = 99
CST_END = 9999

# -----------------------------------
def parse_line(line):
    """
    Analisa uma linha do arquivo.
    Retorna (x, y, z, code)
    code = 0 para ponto normal
    code = uma das constantes acima para palavras-chave (StartCurve etc.)
    """
    line = line.strip()
    if not line:
        return 0.0, 0.0, 0.0, CST_ERROR_COOL

    # separador ; (pt-BR) ou , (en)
    sep = ';' if ';' in line else ','
    parts = [p.strip() for p in line.split(sep)]
    if not parts:
        return 0.0, 0.0, 0.0, CST_ERROR_COOL

    token = parts[0]

    if token == "StartCurve":
        return 0.0, 0.0, 0.0, CST_START_CURVE
    if token == "EndCurve":
        return 0.0, 0.0, 0.0, CST_END_CURVE
    if token == "StartLoft":
        return 0.0, 0.0, 0.0, CST_START_LOFT
    if token == "EndLoft":
        return 0.0, 0.0, 0.0, CST_END_LOFT
    if token == "StartCoord":
        return 0.0, 0.0, 0.0, CST_START_COORD
    if token == "EndCoord":
        return 0.0, 0.0, 0.0, CST_END_COORD
    if token == "End":
        return 0.0, 0.0, 0.0, CST_END

    # Senão, deve ser coordenada
    if len(parts) < 3:
        return 0.0, 0.0, 0.0, CST_ERROR_COOL

    def parse_float(s):
        # aceita vírgula decimal também
        s = s.replace(',', '.')
        return float(s)

    try:
        x = parse_float(parts[0])
        y = parse_float(parts[1])
        z = parse_float(parts[2])
    except ValueError:
        return 0.0, 0.0, 0.0, CST_ERROR_COOL

    return x, y, z, 0


def load_lines(path):
    with open(path, 'r', encoding='utf-8') as f:
        return f.read().splitlines()


# ---------- CATIA ----------
def get_catia():
    try:
        catia = win32com.client.GetObject(None, "CATIA.Application")
    except Exception:
        catia = win32com.client.Dispatch("CATIA.Application")
        catia.Visible = True
    return catia


def get_part_and_body():
    catia = get_catia()
    if catia is None:
        raise RuntimeError("Não foi possível conectar ao CATIA.")

    # Se não houver nenhum documento aberto, cria um Part novo
    if catia.Documents.Count == 0:
        part_doc = catia.Documents.Add("Part")
    else:
        part_doc = catia.ActiveDocument

    part = part_doc.Part
    hbodies = part.HybridBodies

    try:
        hbody = hbodies.Item("GeometryFromExcel")
    except Exception:
        hbody = hbodies.Add()
        hbody.Name = "GeometryFromExcel"

    return part, hbody



# ---------- Apenas PONTOS ----------
def create_points(lines):
    part, hbody = get_part_and_body()
    hsf = part.HybridShapeFactory

    idx = 0
    code = 0
    while code != CST_END and idx < len(lines):
        x, y, z, code = parse_line(lines[idx])
        idx += 1
        if code == 0:
            pt = hsf.AddNewPointCoord(x, y, z)
            hbody.AppendHybridShape(pt)

    part.Update()


# ---------- PONTOS + SPLINES ----------
def create_splines(lines):
    NB_MAX_PT_PER_SPLINE = 500
    part, hbody = get_part_and_body()
    hsf = part.HybridShapeFactory

    idx = 0
    code = 0
    n = len(lines)

    while code != CST_END and idx < n:
        pts = []

        # pular até achar StartCurve ou End
        while code not in (CST_START_CURVE, CST_END) and idx < n:
            x, y, z, code = parse_line(lines[idx])
            idx += 1

        if code == CST_END:
            break

        # ler pontos até EndCurve ou End
        while code not in (CST_END_CURVE, CST_END) and idx < n:
            x, y, z, code = parse_line(lines[idx])
            idx += 1
            if code == 0:
                if len(pts) >= NB_MAX_PT_PER_SPLINE:
                    print("Aviso: muitos pontos para uma spline; pontos extras serão ignorados.")
                else:
                    pt = hsf.AddNewPointCoord(x, y, z)
                    hbody.AppendHybridShape(pt)
                    pts.append(pt)

        if len(pts) < 2:
            print("Aviso: spline com menos de 2 pontos ignorada.")
        else:
            spline = hsf.AddNewSpline()
            spline.SetSplineType(0)
            spline.SetClosing(0)
            for pt in pts:
                ref = part.CreateReferenceFromObject(pt)
                # V5R12+ : AddPointWithConstraintExplicit
                spline.AddPointWithConstraintExplicit(ref, None, -1, 1, None, 0)
            hbody.AppendHybridShape(spline)

    part.Update()


# ---------- SPLINE AUXILIAR P/ LOFT ----------
def look_for_next_spline(lines, start_idx, part, hbody):
    NB_MAX_PT_PER_SPLINE = 500
    hsf = part.HybridShapeFactory

    idx = start_idx
    code = 0
    n = len(lines)
    pts = []

    # pular até StartCurve ou End
    while code not in (CST_START_CURVE, CST_END) and idx < n:
        x, y, z, code = parse_line(lines[idx])
        idx += 1

    if code == CST_END:
        return None, idx, code

    # ler pontos até EndCurve ou End
    while code not in (CST_END_CURVE, CST_END) and idx < n:
        x, y, z, code = parse_line(lines[idx])
        idx += 1
        if code == 0:
            if len(pts) >= NB_MAX_PT_PER_SPLINE:
                print("Aviso: muitos pontos para uma spline; pontos extras serão ignorados.")
            else:
                pt = hsf.AddNewPointCoord(x, y, z)
                hbody.AppendHybridShape(pt)
                pts.append(pt)

    if len(pts) < 2:
        print("Aviso: spline com menos de 2 pontos ignorada.")
        return None, idx, code

    spline = hsf.AddNewSpline()
    for pt in pts:
        ref = part.CreateReferenceFromObject(pt)
        spline.AddPointWithConstraintExplicit(ref, None, -1, 1, None, 0)
    spline.SetSplineType(0)
    spline.SetClosing(0)
    hbody.AppendHybridShape(spline)
    return spline, idx, code


# ---------- PONTOS + SPLINES + LOFT ----------
def create_loft(lines):
    NB_MAX_SPLINE_PER_LOFT = 50
    part, hbody = get_part_and_body()

    idx = 0
    code = 0
    n = len(lines)
    splines = []

    while code != CST_END and idx < n:
        # procurar StartLoft
        while code not in (CST_START_LOFT, CST_END) and idx < n:
            x, y, z, code = parse_line(lines[idx])
            idx += 1
        if code == CST_END:
            break

        # coletar splines dentro do loft
        while code != CST_END and len(splines) < NB_MAX_SPLINE_PER_LOFT and idx < n:
            spline, idx, code = look_for_next_spline(lines, idx, part, hbody)
            if spline is not None:
                splines.append(spline)
            if code == CST_END:
                break

    if splines:
        hsf = part.HybridShapeFactory
        loft = hsf.AddNewLoft()
        for spline in splines:
            ref = part.CreateReferenceFromGeometry(spline)
            loft.AddSectionToLoft(ref, 1, None)
        hbody.AppendHybridShape(loft)
        part.Update()


# ---------- MAIN ----------
def main():
    import argparse
    parser = argparse.ArgumentParser(description="Gera geometria no CATIA V5 a partir de arquivo CSV.")
    parser.add_argument("arquivo", help="Caminho do arquivo CSV exportado do Excel/LibreOffice.")
    parser.add_argument("modo", type=int, choices=[1, 2, 3],
                        help="1 = apenas pontos, 2 = pontos + splines, 3 = pontos + splines + loft")
    args = parser.parse_args()

    lines = load_lines(args.arquivo)

    if args.modo == 1:
        create_points(lines)
    elif args.modo == 2:
        create_splines(lines)
    elif args.modo == 3:
        create_loft(lines)

    print("Concluído.")


if __name__ == "__main__":
    main()
