# Herramienta de lectura de planos (reconstrucción)

> El código original se quedó en Tododren. Esta es una reconstrucción con la misma
> arquitectura, para explicarla y modificarla. Se prueba con un plano y una base de
> productos **inventados** (carpeta `ejemplo/`).

## Qué hace

```
 PLANO (PDF)                       BASE DE PRODUCTOS (Excel)
     |                                        |
     v                                        |
 1. Cada página a imagen (--dpi)              |
     |                                        |
     v                                        |
 2. OCR con Tesseract: palabras,              |
    posición y confianza                      |
     |                                        |
     v                                        |
 3. Reglas en Python: busca códigos           |
    TD-XXX y largos L=12.5 m                  |
     |                                        v
     +---------------> 4. Cruce con la base <-+
                              |
               +--------------+---------------+
               v                              v
  5a. resultado.xlsx                 5b. Plano marcado
   - Productos y cantidades           - verde: encontrado
   - Revisar (dudas)                  - rojo: revisar
   - Tiempos por etapa
```

**No hay LLM dentro del flujo.** Es OCR (Tesseract) y reglas en Python. La IA
(ChatGPT en ese momento) la usé para escribir y depurar el código.

## Reglas
- Producto por pieza (`pza`): cada código encontrado cuenta 1.
- Producto por metro (`m`): suma el `L=` de la misma etiqueta. Si no trae largo, va a **Revisar**.
- Código que no existe en la base: va a **Revisar** y no se cuenta.
- Lectura con confianza menor a 60: se cuenta, pero va a **Revisar**.
- Corrige la `O` leída en lugar de `0` después de un número (`TD-R6O` → `TD-R60`).
- Segunda red: una línea con largo (`L=12.0`) pero sin código válido, o algo que parece
  código pero se leyó incompleto (`TD-R`, `ID-T6`), va a **Revisar**.

## Instalación en Windows (10 minutos)
1. **Tesseract:** instalador de UB Mannheim (busca "tesseract UB Mannheim").
   Instálalo en la ruta por defecto. Opcional: marca *Spanish* en idiomas adicionales.
2. **Librerías de Python** (en CMD):
   ```
   pip install pytesseract pymupdf openpyxl pillow pytest
   ```
   PyMuPDF convierte el PDF sin instalar nada más.
3. **Prueba:**
   ```
   python generar_ejemplo.py
   python -m pytest -q test_herramienta.py
   python herramienta_planos.py ejemplo/plano_ejemplo.pdf ejemplo/productos.xlsx
   ```
   Debe decir `9 passed`. La lista puede variar un poco según la versión de Tesseract:
   lo importante es que nunca cuente de más y que lo que falte aparezca en **Revisar**.

## Resultado esperado con el plano de ejemplo (200 dpi)
| Código | Cantidad |
|---|---|
| TD-C45 | 2 pza |
| TD-CP | 3 pza |
| TD-R60 | 4 pza |
| TD-RJ | 15.0 m |
| TD-T4 | 10.5 m |
| TD-T6 | 52.5 m |
| TD-Y64 | 2 pza |
| Revisar | TD-X99 (no existe en la base) |

## Lo que aprendí al reconstruirla
- Más resolución no es mejor: a 300 y 480 dpi tarda más y lee peor un registro
  pegado a una línea. Mismo aprendizaje que el original (de 720 a 480).
- Probé borrar las líneas del plano antes del OCR y **empeoró**: se comía partes
  del texto. Lo descarté.
- Una lectura equivocada puede venir con confianza alta (`TD-R` con 91).
  Por eso no basta la confianza: el cruce con la base es la segunda red.
- En otra computadora, con otra versión de Tesseract, se perdió un tubo (`TD-T6 L=12.0 m`)
  sin avisar. Agregué la regla de "largo sin código" para atraparlo.
- **Límite real:** si el OCR no ve una etiqueta en absoluto, ninguna regla puede avisar.
  Por eso existe el plano marcado: quien revisa ve qué etiquetas quedaron sin recuadro.
  La revisión humana del plano marcado no es opcional.
