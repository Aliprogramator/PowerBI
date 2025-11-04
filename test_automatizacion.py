import unittest
import pandas as pd
import numpy as np
import tempfile
import os
import json
from automatizacion_datos_powerbi import DataAnalyzer

class TestDataAnalyzer(unittest.TestCase):
    def setUp(self):
        """Configuración inicial para las pruebas"""
        self.config = {
            'productos': ['Producto_A', 'Producto_B'],
            'regiones': ['Norte', 'Sur'],
            'clientes': ['Cliente_1', 'Cliente_2'],
            'ruta_archivo': 'test_data.xlsx',
            'num_filas': 50,
            'deepseek_api_key': 'test_key'
        }

        with tempfile.NamedTemporaryFile(mode='w', suffix='.json', delete=False) as f:
            json.dump(self.config, f)
            self.config_path = f.name

        self.analyzer = DataAnalyzer(self.config_path)

    def tearDown(self):
        """Limpieza después de las pruebas"""
        if os.path.exists(self.config_path):
            os.unlink(self.config_path)
        # Limpiar archivos temporales
        for file in ['test_data.xlsx', 'test_export.xlsx', 'test_export.csv']:
            if os.path.exists(file):
                os.unlink(file)

    def test_initialization(self):
        """Prueba la inicialización del analizador"""
        self.assertIsInstance(self.analyzer.config, dict)
        self.assertEqual(self.analyzer.api_key, 'test_key')
        self.assertIsInstance(self.analyzer.logger, type(self.analyzer.logger))

    def test_generate_synthetic_data(self):
        """Prueba la generación de datos sintéticos"""
        result = self.analyzer.generate_synthetic_data(num_rows=10)
        self.assertIn('result', result)
        self.assertIn('message', result)
        self.assertEqual(len(result['result']), 10)

        # Verificar columnas requeridas
        required_cols = ['Fecha', 'Producto', 'Región', 'Cliente', 'Cantidad', 'Precio_Unitario']
        for col in required_cols:
            self.assertIn(col, result['result'].columns)

    def test_data_operations(self):
        """Prueba operaciones básicas de datos"""
        # Generar datos de prueba
        self.analyzer.generate_synthetic_data(num_rows=20)

        # Prueba de filtro
        filter_result = self.analyzer.perform_operation('filter', {
            'column': 'Cantidad',
            'operator': '>',
            'value': 50
        })
        self.assertIn('result', filter_result)

        # Prueba de ordenamiento
        sort_result = self.analyzer.perform_operation('sort', {
            'column': 'Cantidad',
            'ascending': False
        })
        self.assertIn('result', sort_result)

    def test_ml_operations(self):
        """Prueba operaciones de machine learning"""
        # Generar datos de prueba
        self.analyzer.generate_synthetic_data(num_rows=100)

        # Prueba entrenamiento de modelo
        ml_result = self.analyzer.train_ml_model(
            target_column='Total',
            features=['Cantidad', 'Precio_Unitario'],
            model_type='regression'
        )
        self.assertIn('result', ml_result)
        self.assertIn('message', ml_result)

    def test_data_quality_validation(self):
        """Prueba validación de calidad de datos"""
        self.analyzer.generate_synthetic_data(num_rows=50)

        quality_result = self.analyzer.validate_data_quality()
        self.assertIn('result', quality_result)
        self.assertIn('quality_score', quality_result['result'])

    def test_export_operations(self):
        """Prueba operaciones de exportación"""
        self.analyzer.generate_synthetic_data(num_rows=10)

        # Prueba exportación Excel
        excel_result = self.analyzer._export_data({
            'format': 'excel',
            'path': 'test_export'
        })
        self.assertIn('result', excel_result)
        self.assertTrue(os.path.exists('test_export.xlsx'))

        # Prueba exportación CSV
        csv_result = self.analyzer._export_data({
            'format': 'csv',
            'path': 'test_export'
        })
        self.assertIn('result', csv_result)
        self.assertTrue(os.path.exists('test_export.csv'))

    def test_backup_restore(self):
        """Prueba funciones de backup y restauración"""
        self.analyzer.generate_synthetic_data(num_rows=10)

        # Crear backup
        backup_result = self.analyzer.backup_data('test_backup.pkl')
        self.assertIn('result', backup_result)
        self.assertTrue(os.path.exists('test_backup.pkl'))

        # Restaurar backup
        original_data = self.analyzer.current_data.copy()
        self.analyzer.current_data = None

        restore_result = self.analyzer.restore_backup('test_backup.pkl')
        self.assertIn('message', restore_result)
        self.assertIsNotNone(self.analyzer.current_data)

        # Limpiar
        os.unlink('test_backup.pkl')

    def test_transformation_pipeline(self):
        """Prueba pipeline de transformación"""
        self.analyzer.generate_synthetic_data(num_rows=20)

        pipeline = [
            {'type': 'filter', 'params': {'condition': 'Cantidad > 50'}},
            {'type': 'sort', 'params': {'by': 'Total', 'ascending': False}},
            {'type': 'calculate', 'params': {'new_column': 'Doble_Cantidad', 'expression': 'Cantidad * 2'}}
        ]

        pipeline_result = self.analyzer.create_transformation_pipeline(pipeline)
        self.assertIn('result', pipeline_result)
        self.assertIn('Doble_Cantidad', pipeline_result['result'].columns)

if __name__ == '__main__':
    unittest.main()
