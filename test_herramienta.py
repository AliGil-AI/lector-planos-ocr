"""Pruebas. Las de reglas no necesitan OCR; la última corre el flujo completo con el plano de ejemplo."""
import os, shutil
import pytest
from herramienta_planos import normalizar_codigo, extraer_hallazgos, consolidar, cargar_productos

PRODUCTOS = {
    "TD-T6": {"codigo": "TD-T6", "descripcion": "Tubo 6", "unidad": "m", "precio_unitario": 185.0},
    "TD-R60": {"codigo": "TD-R60", "descripcion": "Registro", "unidad": "pza", "precio_unitario": 2450.0},
}

def palabra(t, conf=90): return {"texto": t, "conf": conf, "caja": (0, 0, 10, 10)}

def test_corrige_o_por_cero():
    assert normalizar_codigo("TD-R6O") == "TD-R60"
    assert normalizar_codigo("td-cp,") == "TD-CP"

def test_largo_en_la_misma_linea():
    h = extraer_hallazgos([[palabra("TD-T6"), palabra("L=18.5"), palabra("m")]], 1)
    assert h[0]["codigo"] == "TD-T6" and h[0]["largo"] == 18.5

def test_suma_metros_y_cuenta_piezas():
    h = extraer_hallazgos([[palabra("TD-T6"), palabra("L=10")], [palabra("TD-T6"), palabra("L=2.5")],
                           [palabra("TD-R60")], [palabra("TD-R60")]], 1)
    res, rev = consolidar(h, PRODUCTOS)
    tot = {r["codigo"]: r["cantidad"] for r in res}
    assert tot == {"TD-R60": 2, "TD-T6": 12.5} and rev == []

def test_codigo_desconocido_va_a_revisar_y_no_se_cuenta():
    res, rev = consolidar(extraer_hallazgos([[palabra("TD-X99")]], 2), PRODUCTOS)
    assert res == [] and rev[0]["motivo"].startswith("Código no existe")

def test_tubo_sin_largo_va_a_revisar():
    res, rev = consolidar(extraer_hallazgos([[palabra("TD-T6")]], 1), PRODUCTOS)
    assert res[0]["cantidad"] == 0 and "sin largo" in rev[0]["motivo"]

def test_confianza_baja_se_cuenta_pero_se_marca():
    res, rev = consolidar(extraer_hallazgos([[palabra("TD-R60", conf=40)]], 1), PRODUCTOS)
    assert res[0]["cantidad"] == 1 and "confianza baja" in rev[0]["motivo"]

def test_largo_sin_codigo_va_a_revisar():
    # Caso real del Windows: el código del tubo se leyó mal y solo quedó el largo
    h = extraer_hallazgos([[palabra("ID-T6é"), palabra("L=12.0"), palabra("m")]], 1)
    res, rev = consolidar(h, PRODUCTOS)
    assert res == []
    assert any("L=12.0 sin código" in v["motivo"] for v in rev)
    assert any("no se leyó completo" in v["motivo"] for v in rev)

def test_codigo_truncado_va_a_revisar():
    res, rev = consolidar(extraer_hallazgos([[palabra("TD-R")]], 1), PRODUCTOS)
    assert res == [] and len(rev) == 1

ESPERADO = {"TD-C45": 2, "TD-CP": 3, "TD-R60": 4, "TD-RJ": 15.0,
            "TD-T4": 10.5, "TD-T6": 52.5, "TD-Y64": 2}

@pytest.mark.skipif(not shutil.which("tesseract") and os.name != "nt", reason="Tesseract no instalado")
def test_flujo_completo_nada_se_pierde_sin_avisar():
    """Cada versión de Tesseract lee un poco distinto. La regla que importa:
    nunca contar de más, y todo lo que falte debe aparecer en Revisar."""
    from herramienta_planos import pdf_a_imagenes, leer_pagina
    productos = cargar_productos("ejemplo/productos.xlsx")
    h = []
    for n, img in enumerate(pdf_a_imagenes("ejemplo/plano_ejemplo.pdf", 200), 1):
        h += extraer_hallazgos(leer_pagina(img), n)
    res, rev = consolidar(h, productos)
    tot = {r["codigo"]: r["cantidad"] for r in res}
    faltantes = 0
    for cod, esperado in ESPERADO.items():
        leido = tot.get(cod, 0)
        assert leido <= esperado + 1e-9, f"{cod}: contó de más ({leido} > {esperado})"
        if leido < esperado:
            faltantes += 1
    assert "TD-X99" in [v["codigo"] for v in rev], "El código inexistente debe ir a Revisar"
    avisos = [v for v in rev if v["codigo"] != "TD-X99"]
    assert len(avisos) >= faltantes, f"Faltan {faltantes} productos y solo hay {len(avisos)} avisos"
    print(f"\nExactos: {len(ESPERADO) - faltantes}/{len(ESPERADO)}  |  avisos: {len(avisos)}")
