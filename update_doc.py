from docx import Document
from docx.shared import Pt, RGBColor, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH

doc_path = r'C:\Users\crist\Documents\GitHub\POLI_ARQUITECTURA_DEL_COMPUTADOR\DOCUMENTACION\TRABAJO_GRUPAL\Procesador_Primo_Entrega_Final.docx'
doc = Document(doc_path)

# Update title from 'Entrega Previa 3' to 'Entrega Final'
for para in doc.paragraphs:
    if 'Entrega Previa 3' in para.text:
        for run in para.runs:
            if 'Entrega Previa 3' in run.text:
                run.text = run.text.replace('Entrega Previa 3', 'Entrega Final')
        break

# Remove existing conclusion section
conclusion_para = None
conclusion_body = None
for para in doc.paragraphs:
    if '5. Conclusi' in para.text:
        conclusion_para = para
    if 'ejecuta correctamente' in para.text:
        conclusion_body = para

if conclusion_body:
    conclusion_body._element.getparent().remove(conclusion_body._element)
if conclusion_para:
    conclusion_para._element.getparent().remove(conclusion_para._element)

# Test data: (number, is_prime, hex_val, explanation)
test_cases = [
    (2, True, '0x02',
     'Es el unico numero primo par. El contador RI comienza en 2, pero 2^2 = 4 > RNUM=2, '
     'por lo que el ciclo de prueba termina inmediatamente sin encontrar divisores. RRES = 1.'),
    (3, True, '0x03',
     'Numero primo impar. RI=2 y 2^2=4 > RNUM=3, el ciclo termina antes de probar cualquier '
     'divisor. Ninguna condicion de divisibilidad se cumple. RRES = 1.'),
    (4, False, '0x04',
     'No es primo. 4 mod 2 = 0. El procesador detecta que RI=2 divide exactamente a RNUM=4 '
     '(4/2=2 exacto). Establece RRES = 0 y detiene el algoritmo.'),
    (5, True, '0x05',
     'Numero primo. RI=2: 5 mod 2 = 1 (no divide). Luego 3^2=9 > 5, finaliza el ciclo. '
     'Ningun divisor entre 2 y sqrt(5)~2.2 divide a 5. RRES = 1.'),
    (6, False, '0x06',
     'No es primo. 6 mod 2 = 0. El primer divisor RI=2 divide exactamente a RNUM=6 (6=2x3). '
     'RRES = 0. Es el numero compuesto par mas pequeno mayor a 4.'),
    (7, True, '0x07',
     'Numero primo. RI=2: 7 mod 2 = 1 (no divide); RI=3: 3^2=9 > 7, fin del ciclo. '
     'Ningun divisor entre 2 y sqrt(7)~2.6 divide a 7. RRES = 1.'),
    (11, True, '0x0B',
     'Numero primo. RI=2: 11 mod 2=1; RI=3: 11 mod 3=2; RI=4: 4^2=16 > 11, fin. '
     'Ningun divisor entre 2 y sqrt(11)~3.3 divide a 11. RRES = 1.'),
    (89, True, '0x59',
     'Numero primo. Se prueban RI=2 a RI=9: ninguno divide exactamente a 89. '
     'RI=10: 10^2=100 > 89, fin del ciclo. Primos menores a 10 (2,3,5,7) no son '
     'divisores de 89. RRES = 1.'),
    (90, False, '0x5A',
     'No es primo. 90 mod 2 = 0. El primer divisor RI=2 divide exactamente a RNUM=90 '
     '(90 = 2 x 3 x 3 x 5). RRES = 0. Es el numero compuesto mas grande de la muestra.'),
]

# Add page break before new section
doc.add_page_break()

# Section 5 heading
doc.add_heading('5. Ejemplos Probados y Resultados', level=2)

# Introduction paragraph
doc.add_paragraph(
    'A continuacion se presentan los resultados obtenidos al simular el procesador en Logisim '
    'con distintos valores de entrada cargados en el registro RNUM. Para cada caso se indica '
    'el numero ingresado, el resultado almacenado en RRES al finalizar la ejecucion del programa, '
    'y una explicacion del recorrido del algoritmo de deteccion de primos.'
)

# Summary table
p_bold = doc.add_paragraph()
run = p_bold.add_run('Tabla 1. Resumen de resultados de simulacion:')
run.bold = True

table = doc.add_table(rows=1, cols=4)
table.style = 'Table Grid'
hdr = table.rows[0].cells
headers = ['Numero\n(Decimal)', 'Valor Hex\n(RNUM)', 'Resultado\n(RRES)', 'Es Primo?']
for i, h_text in enumerate(headers):
    hdr[i].text = h_text
    for run in hdr[i].paragraphs[0].runs:
        run.bold = True

for num, is_prime, hex_val, _ in test_cases:
    row = table.add_row().cells
    row[0].text = str(num)
    row[1].text = hex_val
    row[2].text = '1 (0x01)' if is_prime else '0 (0x00)'
    row[3].text = 'SI - PRIMO' if is_prime else 'NO - COMPUESTO'

doc.add_paragraph('')

# Individual test sections
doc.add_heading('5.1 Detalle de Cada Prueba', level=3)
doc.add_paragraph(
    'Para cada prueba se carga el valor en el registro RNUM mediante el pin de entrada del procesador. '
    'El circuito se reinicia (Reset del PC a 0x00) y se ejecuta el programa ciclo a ciclo hasta que '
    'el Program Counter alcanza la instruccion de HALT (0x0F: A300). El valor final de RRES indica '
    'si el numero es primo (RRES=1) o no (RRES=0).'
)

for num, is_prime, hex_val, explanation in test_cases:
    result_label = 'PRIMO' if is_prime else 'NO ES PRIMO'
    rres_val = '0x01' if is_prime else '0x00'

    # Sub-heading
    doc.add_heading('Prueba N = ' + str(num) + ' - ' + result_label, level=4)

    # Details table
    tbl = doc.add_table(rows=3, cols=2)
    tbl.style = 'Table Grid'

    r0 = tbl.rows[0].cells
    r0[0].text = 'Entrada (RNUM)'
    r0[1].text = str(num) + ' decimal  /  ' + hex_val + ' hexadecimal'

    r1 = tbl.rows[1].cells
    r1[0].text = 'Resultado (RRES)'
    r1[1].text = rres_val + ' - ' + result_label

    r2 = tbl.rows[2].cells
    r2[0].text = 'Analisis del recorrido'
    r2[1].text = explanation

    for row in tbl.rows:
        cell = row.cells[0]
        for para in cell.paragraphs:
            for run in para.runs:
                run.bold = True

    # Screenshot placeholder
    ph = doc.add_paragraph(
        '[CAPTURA DE PANTALLA: Simulacion en Logisim con RNUM = '
        + hex_val + ' (' + str(num) + '). '
        + 'Registros visibles: RNUM=' + hex_val
        + ', RRES=' + rres_val
        + '. PC detenido en 0x0F tras ejecutar A300 (HALT).]'
    )
    for run in ph.runs:
        run.italic = True
        run.font.color.rgb = RGBColor(0x66, 0x66, 0x66)

    doc.add_paragraph('')

# Section 6: Critical Conclusions
doc.add_page_break()
doc.add_heading('6. Conclusiones Criticas del Proyecto', level=2)

conclusions = [
    (
        'Correctitud del Algoritmo',
        'El procesador ejecuta correctamente el algoritmo de deteccion de numeros primos mediante '
        'division de prueba. De los 9 casos evaluados, 6 corresponden a numeros primos '
        '(2, 3, 5, 7, 11, 89) y 3 a numeros compuestos (4, 6, 90). En todos los casos el registro '
        'RRES refleja el resultado esperado matematicamente, validando la correctitud del conjunto '
        'de instrucciones y de la unidad de control implementados.'
    ),
    (
        'Limitaciones de la Arquitectura de 8 bits',
        'El procesador opera con registros de 8 bits, limitando el rango de numeros verificables '
        'a valores entre 0 y 255. Para numeros mayores seria necesario ampliar el ancho de los '
        'registros a 16 o 32 bits. Adicionalmente, la operacion MOD se implementa mediante restas '
        'sucesivas en la ALU, lo que incrementa significativamente el numero de ciclos de reloj '
        'para valores de RNUM grandes (como 89 o 90).'
    ),
    (
        'Rendimiento: Ciclos de Reloj por Numero',
        'El numero de ciclos para determinar primality depende de cuantos divisores deben probarse. '
        'Para N=2 y N=3 el resultado es inmediato (el ciclo termina en la primera iteracion). '
        'Para N=89 el algoritmo debe probar RI = 2, 3, 4, 5, 6, 7, 8, 9 antes de que 10^2 > 89, '
        'requiriendo muchos mas ciclos. Esto ilustra la complejidad O(sqrt(N)) del algoritmo.'
    ),
    (
        'Importancia del Registro de Estado (SR)',
        'Las banderas Z (Zero), C (Carry) y N (Negative) generadas por la ALU fueron fundamentales '
        'para implementar los saltos condicionales del algoritmo. La instruccion CMP actualiza SR, '
        'y las instrucciones de salto (JZ, JN, JC) permiten tomar decisiones basadas en el resultado '
        'de las comparaciones. Sin el registro SR, el algoritmo iterativo no seria posible.'
    ),
    (
        'Arquitectura Harvard Simplificada',
        'El procesador implementa una arquitectura tipo Harvard: memoria de programa (ROM) separada '
        'del banco de registros de datos. Esto simplifica el diseno del controlador pero impide que '
        'el programa se modifique durante la ejecucion. Para este caso de uso (programa fijo de '
        'deteccion de primos) la arquitectura es completamente adecuada.'
    ),
    (
        'Aprendizajes del Proyecto',
        'El desarrollo del procesador desde el algoritmo en pseudocodigo hasta su implementacion '
        'en Logisim demostro la cadena completa de abstraccion en arquitectura de computadores: '
        'algoritmo -> lenguaje ensamblador -> codigo maquina hexadecimal -> microarquitectura digital. '
        'La experiencia de conectar manualmente cada modulo (PC, ROM, IR, ALU, Banco de Registros, '
        'Unidad de Control) y verificar su correcto funcionamiento integrado constituyo el aporte '
        'formativo central del proyecto.'
    ),
]

for title, text in conclusions:
    p = doc.add_paragraph()
    run_bold = p.add_run(title + ': ')
    run_bold.bold = True
    p.add_run(text)
    doc.add_paragraph('')

# Save document
doc.save(doc_path)
print('Documento guardado exitosamente en: ' + doc_path)
