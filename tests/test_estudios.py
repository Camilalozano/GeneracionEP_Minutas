import ast
import io
import re
from pathlib import Path
import subprocess
import unittest
import zipfile
from unittest.mock import patch
from streamlit.testing.v1 import AppTest

ROOT = Path(__file__).resolve().parents[1]


class EstudiosTests(unittest.TestCase):
    def test_motor_historico(self):
        old = subprocess.check_output(['git', 'show', '7ebb910:streamlit_app.py'], cwd=ROOT).decode('utf-8')
        current = (ROOT/'streamlit_app.py').read_text(encoding='utf-8')
        for name in ['generar_documentos', 'supabase_request',
                     'guardar_estudios_previos_supabase']:
            nodes = [next(n for n in ast.parse(s).body if isinstance(n, ast.FunctionDef) and n.name == name)
                     for s in [old, current]]
            self.assertEqual(ast.dump(nodes[0]), ast.dump(nodes[1]))
        self.assertNotIn('from minutas', current)

    @patch('requests.request', side_effect=AssertionError('Sin red en pruebas'))
    def test_formulario_genera_solo_estudio(self, _):
        app = AppTest.from_file(str(ROOT/'streamlit_app.py'), default_timeout=40)
        for key in ['SUPABASE_URL', 'SUPABASE_PUBLISHABLE_KEY', 'SUPABASE_SERVICE_ROLE_KEY']:
            app.secrets[key] = ''
        app.run()
        self.assertFalse(app.exception)
        self.assertTrue(any('F1_P11_C · Versión 5' in c.value for c in app.caption))
        self.assertFalse(any('Requiere licencias' in radio.label for radio in app.radio))
        for field in app.text_input:
            if field.label.endswith('*') or field.label == 'Contratista':
                field.set_value('Dato de prueba')
        next(f for f in app.text_input if f.label == 'Número de proyecto *').set_value('123')
        from datetime import date
        app.date_input[0].set_value(date(2026, 11, 20))
        for field in app.text_area:
            if not field.disabled:
                field.set_value('Texto de prueba para completar el estudio previo aprobado.')
        next(b for b in app.button if b.label == '✅ Usar este registro').click().run()
        self.assertFalse(app.exception)
        self.assertEqual(next(m.value for m in app.metric if 'Placeholders detectados' in m.label), '27')
        self.assertFalse(any('requiere_licencias_' in c.value for c in app.code))
        next(b for b in app.button if b.label == '🚀 Generar Estudios Previos').click().run()
        self.assertFalse(app.exception)
        self.assertEqual(app.session_state['resultado_generados'], 1)
        with zipfile.ZipFile(io.BytesIO(app.session_state['resultado_zip'])) as z:
            self.assertEqual(len(z.namelist()), 1)
            self.assertNotIn('Minuta', z.namelist()[0])
            from docx import Document
            document = Document(io.BytesIO(z.read(z.namelist()[0])))
            self.assertTrue(any('20/11/2026' in p.text for p in document.paragraphs))
            self.assertFalse(any('{{' in p.text or '}}' in p.text for p in document.paragraphs))
            self.assertEqual([p.text for p in document.paragraphs if p.text.startswith('5. JUSTIFICACIÓN')],
                             ['5. JUSTIFICACIÓN DEL VALOR DEL CONTRATO'])

    def test_licencias_fijas_en_word_y_registros(self):
        import pandas as pd
        from docx import Document
        source = ast.parse((ROOT/'streamlit_app.py').read_text(encoding='utf-8'))
        names = {'LICENCIAS_FIJAS', 'PLANTILLA_VARIABLES', 'SUPABASE_COLUMNAS_ESTUDIOS',
                 'SUPABASE_COLUMNAS_ENTERAS', 'SUPABASE_COLUMNAS_FECHA'}
        functions = {'replace_text_in_paragraph', 'formatear_fecha_documento', 'diligenciar_documento',
                     'normalizar_valor_supabase', 'normalizar_registro_estudios'}
        nodes = [n for n in source.body if
                 (isinstance(n, ast.Assign) and any(isinstance(t, ast.Name) and t.id in names for t in n.targets))
                 or (isinstance(n, ast.FunctionDef) and n.name in functions)]
        from datetime import datetime
        from zoneinfo import ZoneInfo
        namespace = {'re': re, 'pd': pd, 'Document': Document, 'datetime': datetime, 'ZoneInfo': ZoneInfo}
        exec(compile(ast.Module(body=nodes, type_ignores=[]), '<test>', 'exec'), namespace)
        for data in [{}, {'requiere_licencias_si': 'X', 'requiere_licencias_no': ''}]:
            with self.subTest(data=data):
                template = Document()
                template.add_paragraph('Sí: {{requiere_licencias_si}} / No: {{requiere_licencias_no}}')
                template.add_table(rows=1, cols=1).cell(0, 0).text = '{{requiere_licencias_no}}'
                buffer = io.BytesIO()
                template.save(buffer)
                document = namespace['diligenciar_documento'](buffer, pd.Series(data, dtype=object))
                self.assertEqual(document.paragraphs[0].text, 'Sí:  / No: X')
                self.assertEqual(document.tables[0].cell(0, 0).text, 'X')
                record = namespace['normalizar_registro_estudios'](data)
                self.assertIsNone(record['requiere_licencias_si'])
                self.assertEqual(record['requiere_licencias_no'], 'X')

    def test_campos_y_formato_de_la_plantilla_real(self):
        from docx import Document
        from datetime import datetime
        from zoneinfo import ZoneInfo
        import pandas as pd

        source = ast.parse((ROOT/'streamlit_app.py').read_text(encoding='utf-8'))
        names = {'replace_text_in_paragraph', 'formatear_fecha_documento', 'diligenciar_documento'}
        nodes = [n for n in source.body if isinstance(n, ast.FunctionDef) and n.name in names]
        namespace = {'re': re, 'pd': pd, 'Document': Document, 'datetime': datetime, 'ZoneInfo': ZoneInfo,
                     'LICENCIAS_FIJAS': {'requiere_licencias_si': '', 'requiere_licencias_no': 'X'}}
        exec(compile(ast.Module(body=nodes, type_ignores=[]), '<test>', 'exec'), namespace)
        columns = next(ast.literal_eval(n.value) for n in source.body if isinstance(n, ast.Assign)
                       and any(isinstance(t, ast.Name) and t.id == 'PLANTILLA_VARIABLES' for t in n.targets))
        data = {field: f'Dato de prueba {field}' for field in columns}
        data['hoy'] = '2026-04-03'
        filename = ROOT/'Plantilla.docx'
        template = Document(filename)
        with filename.open('rb') as stream:
            generated = namespace['diligenciar_documento'](stream, pd.Series(data))
        before = '\n'.join(p.text for p in template.paragraphs)
        after = '\n'.join(p.text for p in generated.paragraphs)
        markers = set(re.findall(r'\{\{(\w+)\}\}', before))
        self.assertEqual(markers, set(columns) | set(namespace['LICENCIAS_FIJAS']))
        self.assertNotRegex(after, r'\{\{\w+\}\}')
        for field in columns:
            if field != 'hoy':
                self.assertIn(data[field], after)
        values = {**data, **namespace['LICENCIAS_FIJAS'], 'hoy': '03/04/2026'}
        for original, filled in zip(template.paragraphs, generated.paragraphs):
            expected = re.sub(r'\{\{(\w+)\}\}', lambda m: values[m[1]], original.text)
            self.assertEqual(filled.text, expected)
            for run, result in zip(original.runs, filled.runs):
                if run.text and not any(c in run.text for c in '{}') and run.text not in markers:
                    self.assertEqual((run.text, run.bold, run.italic),
                                     (result.text, result.bold, result.italic))

        partial = pd.Series({'contratista': 'Texto {{reviso}}', 'reviso': 'Equipo',
                             'aprobo': float('nan')})
        with filename.open('rb') as stream:
            document = namespace['diligenciar_documento'](stream, partial)
        self.assertEqual(document.paragraphs[1].text, 'Texto {{reviso}}')
        self.assertIn('Revisó: Equipo', [p.text for p in document.paragraphs])
        self.assertEqual(document.paragraphs[-1].text.strip(), 'Aprobó:')
        self.assertNotIn('{{equivalencias}}', '\n'.join(p.text for p in document.paragraphs))

    def test_fecha_en_plantilla_real_carga_masiva(self):
        import pandas as pd
        from docx import Document
        from datetime import datetime
        from zoneinfo import ZoneInfo
        source = ast.parse((ROOT/'streamlit_app.py').read_text(encoding='utf-8'))
        names = {'replace_text_in_paragraph', 'formatear_fecha_documento', 'diligenciar_documento'}
        nodes = [n for n in source.body if isinstance(n, ast.FunctionDef) and n.name in names]
        namespace = {'re': re, 'pd': pd, 'Document': Document, 'datetime': datetime, 'ZoneInfo': ZoneInfo,
                     'LICENCIAS_FIJAS': {'requiere_licencias_si': '', 'requiere_licencias_no': 'X'}}
        exec(compile(ast.Module(body=nodes, type_ignores=[]), '<test>', 'exec'), namespace)
        today = datetime.now(ZoneInfo('America/Bogota')).strftime('%d/%m/%Y')
        for value, expected in [(None, today), ('', today), (float('nan'), today),
                                (pd.NaT, today), ('03/04/2026', '03/04/2026'),
                                ('2026-04-03', '03/04/2026'),
                                (pd.Timestamp('2026-04-03'), '03/04/2026')]:
            with self.subTest(value=value):
                data = {} if value is None else {'hoy': value}
                document = namespace['diligenciar_documento'](
                    io.BytesIO((ROOT/'Plantilla.docx').read_bytes()), pd.Series(data, dtype=object))
                buffer = io.BytesIO()
                document.save(buffer)
                buffer.seek(0)
                downloaded = Document(buffer)
                date_line = next(p.text for p in downloaded.paragraphs if 'Fecha de Elaboración:' in p.text)
                self.assertEqual(date_line, f'Fecha de Elaboración: {expected}')
        with self.assertRaisesRegex(ValueError, 'fecha'):
            namespace['formatear_fecha_documento']('31/02/2026')

    def test_excel_sin_columnas_licencias(self):
        import openpyxl
        workbook = openpyxl.load_workbook(ROOT/'PlantillaCargaMasivaEstudiosPrevios.xlsx')
        sheet = workbook.active
        headers = [cell.value for cell in sheet[1]]
        self.assertNotIn('requiere_licencias_si', headers)
        self.assertNotIn('requiere_licencias_no', headers)
        table = next(iter(sheet.tables.values()))
        self.assertEqual([col.name for col in table.tableColumns], headers)
        self.assertEqual(sheet.max_column, 26)
