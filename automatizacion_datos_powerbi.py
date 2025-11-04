import pandas as pd
import numpy as np
import random
import datetime
import os
import json
import logging
import sys
import requests
import tkinter as tk
from tkinter import messagebox, simpledialog, filedialog, ttk, scrolledtext, Toplevel, colorchooser
from dateutil.relativedelta import relativedelta
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.drawing.image import Image as XLImage
import sqlite3
import threading
import time
import tkinter.font as tkFont
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
import seaborn as sns
from sklearn.linear_model import LinearRegression
from sklearn.model_selection import train_test_split
from sklearn.preprocessing import StandardScaler
from sklearn.cluster import KMeans
from sklearn.ensemble import RandomForestRegressor, RandomForestClassifier
from sklearn.metrics import mean_squared_error, accuracy_score, classification_report
from sklearn.decomposition import PCA
from sklearn.feature_selection import SelectKBest, f_regression
import schedule
from reportlab.lib.pagesizes import letter, A4
from reportlab.pdfgen import canvas
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, Image as RLImage
from reportlab.lib.units import inch
import io
from PIL import Image, ImageTk
import webbrowser
import plotly.graph_objects as go
import plotly.express as px
from plotly.subplots import make_subplots
import dash
from dash import html, dcc
import warnings
warnings.filterwarnings('ignore')

# Configuración de bibliotecas opcionales
MATPLOTLIB_AVAILABLE = True
SKLEARN_AVAILABLE = True
SCHEDULE_AVAILABLE = True
REPORTLAB_AVAILABLE = True

try:
    import matplotlib.pyplot as plt
    from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
    import seaborn as sns
except ImportError:
    MATPLOTLIB_AVAILABLE = False

try:
    from sklearn.linear_model import LinearRegression
    from sklearn.model_selection import train_test_split
    from sklearn.preprocessing import StandardScaler
    from sklearn.cluster import KMeans
except ImportError:
    SKLEARN_AVAILABLE = False

try:
    import schedule
except ImportError:
    SCHEDULE_AVAILABLE = False

try:
    from reportlab.lib.pagesizes import letter, A4
    from reportlab.pdfgen import canvas
    from reportlab.lib import colors
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, Image as RLImage
    from reportlab.lib.units import inch
except ImportError:
    REPORTLAB_AVAILABLE = False

class DataAnalyzer:
    def __init__(self, config_path='config_ai.json'):
        self.config = self.load_config(config_path)
        self.setup_logging()
        self.data_sources = {}
        self.current_data = None
        self.api_key = self.config.get('deepseek_api_key', '')
        self.data_insights = {}
        self.sample_data_cache = {}
        self.ml_models = {}
        self.scheduled_tasks = {}
        self.data_quality_report = {}

    def load_config(self, config_path):
        if os.path.exists(config_path):
            with open(config_path, 'r', encoding='utf-8') as f:
                return json.load(f)
        else:
            return {
                'productos': ['Laptop', 'Monitor', 'Teclado', 'Mouse', 'Webcam', 'Impresora', 'Router'],
                'regiones': ['Norte', 'Sur', 'Este', 'Oeste', 'Centro', 'Noreste', 'Noroeste'],
                'clientes': [f'Cliente_{i}' for i in range(1, 31)],
                'ruta_archivo': 'Datos_PowerBI.xlsx',
                'num_filas': 1000,
                'deepseek_api_key': ''
            }

    def setup_logging(self):
        logging.basicConfig(
            filename='automatizacion.log',
            level=logging.INFO,
            format='%(asctime)s - %(levelname)s - %(message)s',
            encoding='utf-8'
        )
        self.logger = logging.getLogger()

    def load_data_source(self, file_path, source_type='auto'):
        """Carga datos desde diferentes fuentes"""
        try:
            if source_type == 'auto':
                if file_path.endswith('.xlsx') or file_path.endswith('.xls'):
                    source_type = 'excel'
                elif file_path.endswith('.csv'):
                    source_type = 'csv'
                elif file_path.endswith('.db') or file_path.endswith('.sqlite'):
                    source_type = 'sqlite'
                else:
                    raise ValueError("Tipo de archivo no soportado")

            if source_type == 'excel':
                xl = pd.ExcelFile(file_path)
                sheets = {}
                for sheet_name in xl.sheet_names:
                    df = pd.read_excel(xl, sheet_name=sheet_name)
                    sheets[sheet_name] = df
                self.data_sources[file_path] = {'type': 'excel', 'data': sheets, 'path': file_path}
                self.current_data = sheets
            elif source_type == 'csv':
                df = pd.read_csv(file_path, encoding='utf-8')
                self.data_sources[file_path] = {'type': 'csv', 'data': df, 'path': file_path}
                self.current_data = df
            elif source_type == 'sqlite':
                conn = sqlite3.connect(file_path)
                cursor = conn.cursor()
                cursor.execute("SELECT name FROM sqlite_master WHERE type='table';")
                tables = cursor.fetchall()
                db_data = {}
                for table in tables:
                    df = pd.read_sql_query(f"SELECT * FROM {table[0]}", conn)
                    db_data[table[0]] = df
                conn.close()
                self.data_sources[file_path] = {'type': 'sqlite', 'data': db_data, 'path': file_path}
                self.current_data = db_data

            self.analyze_data_structure()
            self.logger.info(f"Datos cargados desde: {file_path}")
            return True
        except Exception as e:
            self.logger.error(f"Error cargando datos: {str(e)}")
            return False

    def analyze_data_structure(self):
        """Analiza la estructura de los datos cargados"""
        if isinstance(self.current_data, dict):
            # Múltiples hojas o tablas
            for name, df in self.current_data.items():
                self.data_insights[name] = self._analyze_dataframe(df)
        else:
            # DataFrame único
            self.data_insights['main'] = self._analyze_dataframe(self.current_data)

    def _analyze_dataframe(self, df):
        """Analiza un DataFrame individual"""
        insights = {
            'shape': df.shape,
            'columns': list(df.columns),
            'dtypes': df.dtypes.to_dict(),
            'null_counts': df.isnull().sum().to_dict(),
            'numeric_columns': df.select_dtypes(include=[np.number]).columns.tolist(),
            'categorical_columns': df.select_dtypes(include=['object']).columns.tolist(),
            'date_columns': [],
            'summary_stats': {}
        }

        # Detectar columnas de fecha
        for col in df.columns:
            if 'fecha' in col.lower() or 'date' in col.lower():
                try:
                    pd.to_datetime(df[col])
                    insights['date_columns'].append(col)
                except:
                    pass

        # Estadísticas resumidas para columnas numéricas
        if insights['numeric_columns']:
            insights['summary_stats'] = df[insights['numeric_columns']].describe().to_dict()

        return insights

    def perform_operation(self, operation, params):
        """Realiza operaciones avanzadas en los datos"""
        try:
            if operation == 'filter':
                return self._filter_data(params)
            elif operation == 'sort':
                return self._sort_data(params)
            elif operation == 'group':
                return self._group_data(params)
            elif operation == 'pivot':
                return self._pivot_data(params)
            elif operation == 'calculate':
                return self._calculate_column(params)
            elif operation == 'merge':
                return self._merge_data(params)
            elif operation == 'clean':
                return self._clean_data(params)
            elif operation == 'visualize':
                return self._create_visualization(params)
            elif operation == 'export':
                return self._export_data(params)
            else:
                return {"error": f"Operación '{operation}' no soportada"}
        except Exception as e:
            return {"error": str(e)}

    def _filter_data(self, params):
        """Filtra datos según criterios"""
        df = self._get_dataframe(params.get('sheet', 'main'))
        if df is None:
            return {"error": "Hoja no encontrada"}

        column = params.get('column')
        operator = params.get('operator', '==')
        value = params.get('value')

        if column not in df.columns:
            return {"error": f"Columna '{column}' no existe"}

        if operator == '==':
            filtered = df[df[column] == value]
        elif operator == '!=':
            filtered = df[df[column] != value]
        elif operator == '>':
            filtered = df[df[column] > value]
        elif operator == '<':
            filtered = df[df[column] < value]
        elif operator == '>=':
            filtered = df[df[column] >= value]
        elif operator == '<=':
            filtered = df[df[column] <= value]
        elif operator == 'contains':
            filtered = df[df[column].str.contains(value, na=False)]
        else:
            return {"error": f"Operador '{operator}' no soportado"}

        return {"result": filtered, "message": f"Filtrados {len(filtered)} registros"}

    def _sort_data(self, params):
        """Ordena datos"""
        df = self._get_dataframe(params.get('sheet', 'main'))
        if df is None:
            return {"error": "Hoja no encontrada"}

        column = params.get('column')
        ascending = params.get('ascending', True)

        if column not in df.columns:
            return {"error": f"Columna '{column}' no existe"}

        sorted_df = df.sort_values(by=column, ascending=ascending)
        return {"result": sorted_df, "message": f"Datos ordenados por '{column}'"}

    def _group_data(self, params):
        """Agrupa y agrega datos"""
        df = self._get_dataframe(params.get('sheet', 'main'))
        if df is None:
            return {"error": "Hoja no encontrada"}

        group_by = params.get('group_by', [])
        agg_funcs = params.get('agg_funcs', {})

        if not group_by:
            return {"error": "Debe especificar columnas para agrupar"}

        grouped = df.groupby(group_by).agg(agg_funcs)
        return {"result": grouped, "message": f"Datos agrupados por {group_by}"}

    def _pivot_data(self, params):
        """Crea tabla pivote"""
        df = self._get_dataframe(params.get('sheet', 'main'))
        if df is None:
            return {"error": "Hoja no encontrada"}

        index = params.get('index')
        columns = params.get('columns')
        values = params.get('values')
        aggfunc = params.get('aggfunc', 'sum')

        if not all([index, columns, values]):
            return {"error": "Debe especificar index, columns y values"}

        pivot = pd.pivot_table(df, values=values, index=index, columns=columns, aggfunc=aggfunc)
        return {"result": pivot, "message": "Tabla pivote creada"}

    def _calculate_column(self, params):
        """Calcula nueva columna"""
        df = self._get_dataframe(params.get('sheet', 'main'))
        if df is None:
            return {"error": "Hoja no encontrada"}

        new_column = params.get('new_column')
        expression = params.get('expression')

        if not new_column or not expression:
            return {"error": "Debe especificar nueva columna y expresión"}

        try:
            df[new_column] = df.eval(expression)
            return {"result": df, "message": f"Columna '{new_column}' calculada"}
        except Exception as e:
            return {"error": f"Error en expresión: {str(e)}"}

    def _merge_data(self, params):
        """Fusiona datos"""
        left_sheet = params.get('left_sheet', 'main')
        right_sheet = params.get('right_sheet')
        left_on = params.get('left_on')
        right_on = params.get('right_on')
        how = params.get('how', 'inner')

        left_df = self._get_dataframe(left_sheet)
        right_df = self._get_dataframe(right_sheet)

        if left_df is None or right_df is None:
            return {"error": "Una de las hojas no existe"}

        try:
            merged = pd.merge(left_df, right_df, left_on=left_on, right_on=right_on, how=how)
            return {"result": merged, "message": f"Datos fusionados ({len(merged)} registros)"}
        except Exception as e:
            return {"error": f"Error fusionando: {str(e)}"}

    def _clean_data(self, params):
        """Limpia datos"""
        df = self._get_dataframe(params.get('sheet', 'main'))
        if df is None:
            return {"error": "Hoja no encontrada"}

        operations = params.get('operations', [])

        for op in operations:
            if op == 'drop_duplicates':
                df = df.drop_duplicates()
            elif op == 'fill_null':
                fill_value = params.get('fill_value', 0)
                df = df.fillna(fill_value)
            elif op == 'drop_null':
                df = df.dropna()
            elif op == 'normalize':
                numeric_cols = df.select_dtypes(include=[np.number]).columns
                scaler = StandardScaler()
                df[numeric_cols] = scaler.fit_transform(df[numeric_cols])

        return {"result": df, "message": "Datos limpiados"}

    def _create_visualization(self, params):
        """Crea visualizaciones"""
        if not MATPLOTLIB_AVAILABLE:
            return {"error": "Matplotlib no disponible"}

        df = self._get_dataframe(params.get('sheet', 'main'))
        if df is None:
            return {"error": "Hoja no encontrada"}

        chart_type = params.get('type', 'bar')
        x_col = params.get('x')
        y_col = params.get('y')
        title = params.get('title', 'Gráfico')

        plt.figure(figsize=(10, 6))

        if chart_type == 'bar':
            plt.bar(df[x_col], df[y_col])
        elif chart_type == 'line':
            plt.plot(df[x_col], df[y_col])
        elif chart_type == 'scatter':
            plt.scatter(df[x_col], df[y_col])
        elif chart_type == 'hist':
            plt.hist(df[x_col], bins=30)
        elif chart_type == 'box':
            sns.boxplot(data=df, x=x_col, y=y_col)

        plt.title(title)
        plt.xticks(rotation=45)
        plt.tight_layout()

        # Guardar imagen
        img_path = f"chart_{int(time.time())}.png"
        plt.savefig(img_path, dpi=300, bbox_inches='tight')
        plt.close()

        return {"result": img_path, "message": f"Gráfico guardado como {img_path}"}

    def generate_synthetic_data(self, num_rows=1000, save_path=None):
        """Genera datos sintéticos para pruebas"""
        try:
            # Configurar datos base
            productos = self.config.get('productos', ['Producto_A', 'Producto_B', 'Producto_C'])
            regiones = self.config.get('regiones', ['Norte', 'Sur', 'Este', 'Oeste'])
            clientes = self.config.get('clientes', [f'Cliente_{i}' for i in range(1, 21)])

            # Generar fechas
            start_date = datetime.date.today() - relativedelta(months=12)
            dates = [start_date + datetime.timedelta(days=i) for i in range(num_rows)]

            # Generar datos sintéticos
            data = {
                'Fecha': random.choices(dates, k=num_rows),
                'Producto': random.choices(productos, k=num_rows),
                'Región': random.choices(regiones, k=num_rows),
                'Cliente': random.choices(clientes, k=num_rows),
                'Cantidad': [random.randint(1, 100) for _ in range(num_rows)],
                'Precio_Unitario': [round(random.uniform(10, 500), 2) for _ in range(num_rows)],
                'Descuento': [round(random.uniform(0, 0.3), 2) for _ in range(num_rows)],
                'Costo_Envio': [round(random.uniform(5, 50), 2) for _ in range(num_rows)]
            }

            # Calcular columnas derivadas
            df = pd.DataFrame(data)
            df['Subtotal'] = df['Cantidad'] * df['Precio_Unitario']
            df['Descuento_Aplicado'] = df['Subtotal'] * df['Descuento']
            df['Total'] = df['Subtotal'] - df['Descuento_Aplicado'] + df['Costo_Envio']
            df['Margen_Beneficio'] = df['Total'] - (df['Cantidad'] * random.uniform(5, 100))

            # Guardar si se especifica ruta
            if save_path:
                df.to_excel(save_path, index=False)
                self.logger.info(f"Datos sintéticos guardados en: {save_path}")

            # Actualizar datos actuales
            self.current_data = df
            self.analyze_data_structure()

            return {"result": df, "message": f"Datos sintéticos generados: {num_rows} filas"}

        except Exception as e:
            self.logger.error(f"Error generando datos sintéticos: {str(e)}")
            return {"error": f"Error generando datos: {str(e)}"}

    def train_ml_model(self, target_column, features=None, model_type='regression'):
        """Entrena un modelo de ML"""
        try:
            if not SKLEARN_AVAILABLE:
                return {"error": "Scikit-learn no disponible"}

            df = self._get_dataframe('main')
            if df is None:
                return {"error": "No hay datos cargados"}

            if target_column not in df.columns:
                return {"error": f"Columna objetivo '{target_column}' no existe"}

            # Preparar features
            if features is None:
                numeric_cols = df.select_dtypes(include=[np.number]).columns.tolist()
                features = [col for col in numeric_cols if col != target_column]

            X = df[features]
            y = df[target_column]

            # Dividir datos
            X_train, X_test, y_train, y_test = train_test_split(X, y, test_size=0.2, random_state=42)

            # Escalar datos
            scaler = StandardScaler()
            X_train_scaled = scaler.fit_transform(X_train)
            X_test_scaled = scaler.transform(X_test)

            # Entrenar modelo
            if model_type == 'regression':
                model = RandomForestRegressor(n_estimators=100, random_state=42)
                model.fit(X_train_scaled, y_train)
                predictions = model.predict(X_test_scaled)
                score = mean_squared_error(y_test, predictions)
                metric_name = "MSE"
            elif model_type == 'classification':
                model = RandomForestClassifier(n_estimators=100, random_state=42)
                model.fit(X_train_scaled, y_train)
                predictions = model.predict(X_test_scaled)
                score = accuracy_score(y_test, predictions)
                metric_name = "Accuracy"
            elif model_type == 'clustering':
                model = KMeans(n_clusters=3, random_state=42)
                model.fit(X_train_scaled)
                score = model.inertia_
                metric_name = "Inertia"
                predictions = model.predict(X_test_scaled)

            # Guardar modelo
            model_key = f"{model_type}_{target_column}_{int(time.time())}"
            self.ml_models[model_key] = {
                'model': model,
                'scaler': scaler,
                'features': features,
                'target': target_column,
                'score': score,
                'metric': metric_name,
                'model_type': model_type
            }

            return {
                "result": model_key,
                "message": f"Modelo {model_type} entrenado. {metric_name}: {score:.4f}",
                "details": {
                    'features': features,
                    'score': score,
                    'metric': metric_name
                }
            }

        except Exception as e:
            return {"error": f"Error entrenando modelo: {str(e)}"}

    def predict_with_model(self, model_key, new_data=None):
        """Realiza predicciones con un modelo entrenado"""
        try:
            if model_key not in self.ml_models:
                return {"error": f"Modelo '{model_key}' no encontrado"}

            model_info = self.ml_models[model_key]
            model = model_info['model']
            scaler = model_info['scaler']
            features = model_info['features']

            if new_data is None:
                # Usar datos actuales
                df = self._get_dataframe('main')
                if df is None:
                    return {"error": "No hay datos disponibles"}
                X = df[features]
            else:
                X = pd.DataFrame([new_data])[features]

            # Escalar y predecir
            X_scaled = scaler.transform(X)
            predictions = model.predict(X_scaled)

            return {
                "result": predictions.tolist(),
                "message": f"Predicciones realizadas con modelo {model_key}"
            }

        except Exception as e:
            return {"error": f"Error en predicción: {str(e)}"}

    def schedule_task(self, task_name, task_func, interval_minutes=60, **kwargs):
        """Programa una tarea automática"""
        try:
            if not SCHEDULE_AVAILABLE:
                return {"error": "Schedule library no disponible"}

            def wrapper():
                try:
                    result = task_func(**kwargs)
                    self.logger.info(f"Tarea programada '{task_name}' ejecutada: {result}")
                except Exception as e:
                    self.logger.error(f"Error en tarea programada '{task_name}': {str(e)}")

            # Agregar a schedule
            schedule.every(interval_minutes).minutes.do(wrapper)

            # Guardar tarea
            task_key = f"{task_name}_{int(time.time())}"
            self.scheduled_tasks[task_key] = {
                'name': task_name,
                'function': wrapper,
                'interval': interval_minutes,
                'kwargs': kwargs,
                'next_run': datetime.datetime.now() + datetime.timedelta(minutes=interval_minutes)
            }

            return {
                "result": task_key,
                "message": f"Tarea '{task_name}' programada cada {interval_minutes} minutos"
            }

        except Exception as e:
            return {"error": f"Error programando tarea: {str(e)}"}

    def run_scheduled_tasks(self):
        """Ejecuta tareas programadas pendientes"""
        try:
            if not SCHEDULE_AVAILABLE:
                return {"error": "Schedule library no disponible"}

            schedule.run_pending()

            # Actualizar próximos tiempos de ejecución
            for task_key, task_info in self.scheduled_tasks.items():
                if datetime.datetime.now() >= task_info['next_run']:
                    task_info['next_run'] = datetime.datetime.now() + datetime.timedelta(minutes=task_info['interval'])

            return {"message": "Tareas programadas ejecutadas"}

        except Exception as e:
            return {"error": f"Error ejecutando tareas programadas: {str(e)}"}

    def validate_data_quality(self):
        """Valida la calidad de los datos"""
        try:
            df = self._get_dataframe('main')
            if df is None:
                return {"error": "No hay datos cargados"}

            quality_report = {
                'total_rows': len(df),
                'total_columns': len(df.columns),
                'missing_values': df.isnull().sum().to_dict(),
                'missing_percentage': (df.isnull().sum() / len(df) * 100).to_dict(),
                'duplicate_rows': df.duplicated().sum(),
                'data_types': df.dtypes.to_dict()
            }

            # Validaciones específicas
            issues = []

            # Valores faltantes
            for col, missing in quality_report['missing_values'].items():
                if missing > 0:
                    pct = quality_report['missing_percentage'][col]
                    if pct > 50:
                        issues.append(f"Columna '{col}': {pct:.1f}% valores faltantes (CRÍTICO)")
                    elif pct > 20:
                        issues.append(f"Columna '{col}': {pct:.1f}% valores faltantes (ALTO)")

            # Duplicados
            if quality_report['duplicate_rows'] > 0:
                dup_pct = quality_report['duplicate_rows'] / len(df) * 100
                issues.append(f"{quality_report['duplicate_rows']} filas duplicadas ({dup_pct:.1f}%)")

            # Tipos de datos inconsistentes
            for col, dtype in quality_report['data_types'].items():
                if dtype == 'object':
                    try:
                        pd.to_numeric(df[col])
                        issues.append(f"Columna '{col}' podría ser numérica")
                    except:
                        pass

            quality_report['issues'] = issues
            quality_report['quality_score'] = max(0, 100 - len(issues) * 10)

            self.data_quality_report = quality_report

            return {
                "result": quality_report,
                "message": f"Validación completada. Puntaje de calidad: {quality_report['quality_score']}/100"
            }

        except Exception as e:
            return {"error": f"Error en validación de calidad: {str(e)}"}

    def create_transformation_pipeline(self, steps):
        """Crea un pipeline de transformación automática"""
        try:
            df = self._get_dataframe('main')
            if df is None:
                return {"error": "No hay datos cargados"}

            transformed_df = df.copy()

            for step in steps:
                step_type = step.get('type')
                params = step.get('params', {})

                if step_type == 'filter':
                    condition = params.get('condition')
                    if condition:
                        transformed_df = transformed_df.query(condition)

                elif step_type == 'sort':
                    by = params.get('by')
                    ascending = params.get('ascending', True)
                    transformed_df = transformed_df.sort_values(by=by, ascending=ascending)

                elif step_type == 'calculate':
                    new_col = params.get('new_column')
                    expression = params.get('expression')
                    transformed_df[new_col] = transformed_df.eval(expression)

                elif step_type == 'groupby':
                    group_by = params.get('group_by', [])
                    agg_funcs = params.get('agg_funcs', {})
                    transformed_df = transformed_df.groupby(group_by).agg(agg_funcs).reset_index()

                elif step_type == 'fillna':
                    method = params.get('method', 'mean')
                    if method == 'mean':
                        numeric_cols = transformed_df.select_dtypes(include=[np.number]).columns
                        transformed_df[numeric_cols] = transformed_df[numeric_cols].fillna(transformed_df[numeric_cols].mean())
                    elif method == 'median':
                        numeric_cols = transformed_df.select_dtypes(include=[np.number]).columns
                        transformed_df[numeric_cols] = transformed_df[numeric_cols].fillna(transformed_df[numeric_cols].median())
                    elif method == 'mode':
                        for col in transformed_df.columns:
                            transformed_df[col] = transformed_df[col].fillna(transformed_df[col].mode().iloc[0] if not transformed_df[col].mode().empty else transformed_df[col])

                elif step_type == 'drop_duplicates':
                    transformed_df = transformed_df.drop_duplicates()

                elif step_type == 'normalize':
                    numeric_cols = transformed_df.select_dtypes(include=[np.number]).columns
                    scaler = StandardScaler()
                    transformed_df[numeric_cols] = scaler.fit_transform(transformed_df[numeric_cols])

            # Actualizar datos actuales
            self.current_data = transformed_df
            self.analyze_data_structure()

            return {
                "result": transformed_df,
                "message": f"Pipeline aplicado: {len(steps)} pasos ejecutados"
            }

        except Exception as e:
            return {"error": f"Error en pipeline: {str(e)}"}

    def generate_automated_report(self, report_type='comprehensive'):
        """Genera un reporte automatizado"""
        try:
            if not REPORTLAB_AVAILABLE:
                return {"error": "ReportLab no disponible"}

            df = self._get_dataframe('main')
            if df is None:
                return {"error": "No hay datos cargados"}

            timestamp = int(time.time())
            report_path = f"reporte_automatizado_{timestamp}.pdf"

            doc = SimpleDocTemplate(report_path, pagesize=letter)
            elements = []

            # Título
            title_style = ParagraphStyle(
                'Title',
                parent=getSampleStyleSheet()['Heading1'],
                fontSize=18,
                spaceAfter=30,
                alignment=1
            )
            elements.append(Paragraph("Reporte Automatizado de Análisis de Datos", title_style))
            elements.append(Spacer(1, 12))

            # Fecha de generación
            elements.append(Paragraph(f"Generado el: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}", getSampleStyleSheet()['Normal']))
            elements.append(Spacer(1, 20))

            # Resumen ejecutivo
            elements.append(Paragraph("Resumen Ejecutivo", getSampleStyleSheet()['Heading2']))
            elements.append(Spacer(1, 12))

            summary_data = [
                ["Métrica", "Valor"],
                ["Total de registros", str(len(df))],
                ["Total de columnas", str(len(df.columns))],
                ["Columnas numéricas", str(len(df.select_dtypes(include=[np.number]).columns))],
                ["Valores faltantes", str(df.isnull().sum().sum())]
            ]

            summary_table = Table(summary_data)
            summary_table.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.grey),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
                ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
                ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                ('FONTSIZE', (0, 0), (-1, 0), 14),
                ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
                ('BACKGROUND', (0, 1), (-1, -1), colors.beige),
                ('GRID', (0, 0), (-1, -1), 1, colors.black)
            ]))
            elements.append(summary_table)
            elements.append(Spacer(1, 20))

            # Estadísticas descriptivas
            if report_type in ['comprehensive', 'statistics']:
                elements.append(Paragraph("Estadísticas Descriptivas", getSampleStyleSheet()['Heading2']))
                elements.append(Spacer(1, 12))

                numeric_cols = df.select_dtypes(include=[np.number]).columns
                if len(numeric_cols) > 0:
                    stats = df[numeric_cols].describe()

                    # Convertir a lista para tabla
                    stats_data = [['Estadística'] + list(stats.columns)]
                    for stat in stats.index:
                        stats_data.append([stat] + [f"{val:.2f}" for val in stats.loc[stat]])

                    stats_table = Table(stats_data)
                    stats_table.setStyle(TableStyle([
                        ('BACKGROUND', (0, 0), (-1, 0), colors.grey),
                        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
                        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
                        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                        ('GRID', (0, 0), (-1, -1), 1, colors.black)
                    ]))
                    elements.append(stats_table)
                    elements.append(Spacer(1, 20))

            # Insights de calidad de datos
            if hasattr(self, 'data_quality_report') and self.data_quality_report:
                elements.append(Paragraph("Calidad de Datos", getSampleStyleSheet()['Heading2']))
                elements.append(Spacer(1, 12))

                quality_data = [
                    ["Aspecto", "Valor"],
                    ["Puntaje de calidad", f"{self.data_quality_report['quality_score']}/100"],
                    ["Valores faltantes", str(self.data_quality_report['missing_values'])],
                    ["Filas duplicadas", str(self.data_quality_report['duplicate_rows'])]
                ]

                quality_table = Table(quality_data)
                quality_table.setStyle(TableStyle([
                    ('BACKGROUND', (0, 0), (-1, 0), colors.grey),
                    ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
                    ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
                    ('GRID', (0, 0), (-1, -1), 1, colors.black)
                ]))
                elements.append(quality_table)
                elements.append(Spacer(1, 20))

                if self.data_quality_report['issues']:
                    elements.append(Paragraph("Problemas Detectados:", getSampleStyleSheet()['Heading3']))
                    for issue in self.data_quality_report['issues']:
                        elements.append(Paragraph(f"• {issue}", getSampleStyleSheet()['Normal']))
                    elements.append(Spacer(1, 12))

            # Generar PDF
            doc.build(elements)

            return {
                "result": report_path,
                "message": f"Reporte generado: {report_path}"
            }

        except Exception as e:
            return {"error": f"Error generando reporte: {str(e)}"}

    def backup_data(self, backup_path=None):
        """Crea backup de los datos actuales"""
        try:
            if backup_path is None:
                timestamp = int(time.time())
                backup_path = f"backup_datos_{timestamp}.pkl"

            import pickle
            with open(backup_path, 'wb') as f:
                pickle.dump({
                    'current_data': self.current_data,
                    'data_insights': self.data_insights,
                    'ml_models': self.ml_models,
                    'scheduled_tasks': self.scheduled_tasks,
                    'data_quality_report': self.data_quality_report
                }, f)

            self.logger.info(f"Backup creado: {backup_path}")
            return {
                "result": backup_path,
                "message": f"Backup guardado en: {backup_path}"
            }

        except Exception as e:
            return {"error": f"Error creando backup: {str(e)}"}

    def restore_backup(self, backup_path):
        """Restaura datos desde backup"""
        try:
            import pickle
            with open(backup_path, 'rb') as f:
                backup_data = pickle.load(f)

            self.current_data = backup_data.get('current_data')
            self.data_insights = backup_data.get('data_insights', {})
            self.ml_models = backup_data.get('ml_models', {})
            self.scheduled_tasks = backup_data.get('scheduled_tasks', {})
            self.data_quality_report = backup_data.get('data_quality_report', {})

            self.logger.info(f"Backup restaurado desde: {backup_path}")
            return {
                "message": f"Datos restaurados desde: {backup_path}"
            }


    def _export_data(self, params):
        """Exporta datos"""
        df = self._get_dataframe(params.get('sheet', 'main'))
        if df is None:
            return {"error": "Hoja no encontrada"}

        format_type = params.get('format', 'excel')
        output_path = params.get('path', f'export_{int(time.time())}')

        if format_type == 'excel':
            output_path += '.xlsx'
            df.to_excel(output_path, index=False)
        elif format_type == 'csv':
            output_path += '.csv'
            df.to_csv(output_path, index=False, encoding='utf-8')
        elif format_type == 'json':
            output_path += '.json'
            df.to_json(output_path, orient='records', date_format='iso')

        return {"result": output_path, "message": f"Datos exportados a {output_path}"}

    def _get_dataframe(self, sheet_name):
        """Obtiene DataFrame de la hoja especificada"""
        if isinstance(self.current_data, dict):
            return self.current_data.get(sheet_name)
        else:
            return self.current_data if sheet_name == 'main' else None

    def generate_insights_report(self):
        """Genera reporte de insights usando IA"""
        if not self.api_key:
            return "API key no configurada"

        insights_text = "Análisis de datos:\n\n"

        for sheet_name, insights in self.data_insights.items():
            insights_text += f"Hoja: {sheet_name}\n"
            insights_text += f"- Dimensiones: {insights['shape'][0]} filas x {insights['shape'][1]} columnas\n"
            insights_text += f"- Columnas numéricas: {insights['numeric_columns']}\n"
            insights_text += f"- Columnas categóricas: {insights['categorical_columns']}\n"
            insights_text += f"- Columnas de fecha: {insights['date_columns']}\n\n"

        prompt = f"""
Analiza estos datos y proporciona insights avanzados, recomendaciones y posibles acciones:

{insights_text}

Proporciona:
1. Resumen ejecutivo
2. Insights clave
3. Anomalías detectadas
4. Recomendaciones para análisis adicional
5. Sugerencias de visualizaciones
"""

        return self._query_ai(prompt)

    def _query_ai(self, prompt):
        """Consulta a la API de IA"""
        try:
            url = "https://openrouter.ai/api/v1/chat/completions"
            headers = {
                "Authorization": f"Bearer {self.api_key}",
                "Content-Type": "application/json"
            }
            data = {
                "model": "deepseek/deepseek-chat",
                "messages": [{"role": "user", "content": prompt}],
                "max_tokens": 2000
            }

            response = requests.post(url, headers=headers, json=data, timeout=30)
            if response.status_code == 200:
                result = response.json()
                return result['choices'][0]['message']['content']
            else:
                return f"Error en consulta IA: {response.status_code}"
        except Exception as e:
            return f"Error conectando con IA: {str(e)}"

class AdvancedDataAutomationGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("🚀 Automatización Avanzada de Datos para Power BI v4.0")
        self.root.geometry("1200x800")
        self.root.configure(bg="#1e1e2e")

        # Tema Nord
        self.colors = {
            'bg': '#1e1e2e',
            'fg': '#d8dee9',
            'accent': '#88c0d0',
            'secondary': '#5e81ac',
            'success': '#a3be8c',
            'warning': '#ebcb8b',
            'error': '#bf616a',
            'surface': '#2e3440',
            'surface_light': '#3b4252'
        }

        self.analyzer = DataAnalyzer('config_ai.json')
        self.current_file = None
        self.chart_images = []

        # Fuentes
        self.title_font = tkFont.Font(family="Segoe UI", size=16, weight="bold")
        self.header_font = tkFont.Font(family="Segoe UI", size=12, weight="bold")
        self.body_font = tkFont.Font(family="Segoe UI", size=10)

        self.setup_styles()
        self.create_widgets()
        self.update_status("Sistema listo para cargar datos", "success")

    def setup_styles(self):
        """Configura estilos de ttk"""
        style = ttk.Style()
        style.theme_use('clam')

        # Configurar colores
        style.configure('TFrame', background=self.colors['surface'])
        style.configure('TLabel', background=self.colors['surface'], foreground=self.colors['fg'])
        style.configure('TButton', background=self.colors['secondary'], foreground=self.colors['fg'],
                       font=('Segoe UI', 10, 'bold'))
        style.map('TButton', background=[('active', self.colors['accent'])])
        style.configure('TNotebook', background=self.colors['surface'])
        style.configure('TNotebook.Tab', background=self.colors['surface_light'],
                       foreground=self.colors['fg'], font=('Segoe UI', 10))
        style.map('TNotebook.Tab', background=[('selected', self.colors['secondary'])])

    def create_widgets(self):
        """Crea la interfaz de usuario"""
        # Frame principal
        main_frame = tk.Frame(self.root, bg=self.colors['bg'])
        main_frame.pack(fill="both", expand=True, padx=10, pady=10)

        # Título
        title_frame = tk.Frame(main_frame, bg=self.colors['bg'])
        title_frame.pack(fill="x", pady=(0, 20))

        title_label = tk.Label(title_frame, text="🚀 Automatización Inteligente de Datos",
                              font=self.title_font, bg=self.colors['bg'], fg=self.colors['accent'])
        title_label.pack()

        subtitle_label = tk.Label(title_frame, text="Análisis avanzado, IA integrada y operaciones Excel-like",
                                 font=('Segoe UI', 10), bg=self.colors['bg'], fg=self.colors['fg'])
        subtitle_label.pack()

        # Barra de herramientas
        toolbar_frame = tk.Frame(main_frame, bg=self.colors['surface'], relief="raised", bd=2)
        toolbar_frame.pack(fill="x", pady=(0, 10))

        self.create_toolbar(toolbar_frame)

        # Área principal con notebook
        self.notebook = ttk.Notebook(main_frame)
        self.notebook.pack(fill="both", expand=True)

        # Pestañas
        self.create_data_tab()
        self.create_analysis_tab()
        self.create_visualization_tab()
        self.create_ai_tab()
        self.create_export_tab()

        # Barra de estado
        self.status_frame = tk.Frame(main_frame, bg=self.colors['surface'], relief="sunken", bd=1)
        self.status_frame.pack(fill="x", pady=(10, 0))

        self.status_label = tk.Label(self.status_frame, text="Listo", bg=self.colors['surface'],
                                    fg=self.colors['success'], font=self.body_font)
        self.status_label.pack(side="left", padx=10, pady=5)

        self.progress = ttk.Progressbar(self.status_frame, orient="horizontal", length=300, mode="determinate")
        self.progress.pack(side="right", padx=10, pady=5)

    def create_toolbar(self, parent):
        """Crea la barra de herramientas"""
        buttons = [
            ("📁 Cargar Datos", self.load_data, "Cargar archivo de datos"),
            ("💾 Guardar", self.save_data, "Guardar cambios"),
            ("🔄 Actualizar", self.refresh_data, "Actualizar vista de datos"),
            ("🧹 Limpiar", self.clean_data, "Limpiar datos"),
            ("📊 Insights IA", self.generate_ai_insights, "Generar insights con IA"),
            ("📋 Ayuda", self.show_help, "Mostrar ayuda")
        ]

        for text, command, tooltip in buttons:
            btn = tk.Button(parent, text=text, command=command, bg=self.colors['secondary'],
                           fg=self.colors['fg'], font=self.body_font, relief="flat", bd=0,
                           activebackground=self.colors['accent'], padx=10, pady=5)
            btn.pack(side="left", padx=2)
            self.create_tooltip(btn, tooltip)

    def create_data_tab(self):
        """Crea la pestaña de datos"""
        frame = ttk.Frame(self.notebook)
        self.notebook.add(frame, text="📊 Datos")

        # Panel izquierdo - Estructura
        left_panel = tk.Frame(frame, bg=self.colors['surface'], width=300)
        left_panel.pack(side="left", fill="y", padx=(0, 10))

        tk.Label(left_panel, text="Estructura de Datos", font=self.header_font,
                bg=self.colors['surface'], fg=self.colors['accent']).pack(pady=10)

        self.structure_text = scrolledtext.ScrolledText(left_panel, width=35, height=20,
                                                       bg=self.colors['surface_light'],
                                                       fg=self.colors['fg'], font=('Consolas', 9))
        self.structure_text.pack(fill="both", expand=True, padx=5, pady=5)

        # Panel derecho - Vista de datos
        right_panel = tk.Frame(frame, bg=self.colors['surface'])
        right_panel.pack(side="right", fill="both", expand=True)

        tk.Label(right_panel, text="Vista de Datos", font=self.header_font,
                bg=self.colors['surface'], fg=self.colors['accent']).pack(pady=10)

        # Treeview para datos
        self.data_tree = ttk.Treeview(right_panel, show="headings")
        self.data_tree.pack(fill="both", expand=True, padx=5, pady=5)

        # Scrollbars
        v_scrollbar = ttk.Scrollbar(right_panel, orient="vertical", command=self.data_tree.yview)
        h_scrollbar = ttk.Scrollbar(right_panel, orient="horizontal", command=self.data_tree.xview)
        self.data_tree.configure(yscrollcommand=v_scrollbar.set, xscrollcommand=h_scrollbar.set)

        v_scrollbar.pack(side="right", fill="y")
        h_scrollbar.pack(side="bottom", fill="x")

    def create_analysis_tab(self):
        """Crea la pestaña de análisis"""
        frame = ttk.Frame(self.notebook)
        self.notebook.add(frame, text="🔍 Análisis")

        # Panel de operaciones
        ops_frame = tk.Frame(frame, bg=self.colors['surface'])
        ops_frame.pack(fill="x", pady=(0, 10))

        operations = [
            ("🔍 Filtrar", self.show_filter_dialog),
            ("🔀 Ordenar", self.show_sort_dialog),
            ("📊 Agrupar", self.show_group_dialog),
            ("📋 Pivote", self.show_pivot_dialog),
            ("➕ Calcular", self.show_calculate_dialog),
            ("🔗 Fusionar", self.show_merge_dialog)
        ]

        for text, command in operations:
            btn = tk.Button(ops_frame, text=text, command=command, bg=self.colors['secondary'],
                           fg=self.colors['fg'], font=self.body_font, padx=10, pady=5)
            btn.pack(side="left", padx=5)

        # Área de resultados
        self.analysis_text = scrolledtext.ScrolledText(frame, bg=self.colors['surface_light'],
                                                     fg=self.colors['fg'], font=('Consolas', 10))
        self.analysis_text.pack(fill="both", expand=True, padx=5, pady=5)

    def create_visualization_tab(self):
        """Crea la pestaña de visualización"""
        frame = ttk.Frame(self.notebook)
        self.notebook.add(frame, text="📈 Visualización")

        # Controles
        controls_frame = tk.Frame(frame, bg=self.colors['surface'])
        controls_frame.pack(fill="x", pady=(0, 10))

        tk.Label(controls_frame, text="Tipo:", bg=self.colors['surface'], fg=self.colors['fg']).pack(side="left", padx=5)
        self.chart_type_var = tk.StringVar(value="bar")
        chart_types = ["bar", "line", "scatter", "hist", "box"]
        chart_menu = tk.OptionMenu(controls_frame, self.chart_type_var, *chart_types)
        chart_menu.config(bg=self.colors['secondary'], fg=self.colors['fg'])
        chart_menu.pack(side="left", padx=5)

        tk.Label(controls_frame, text="X:", bg=self.colors['surface'], fg=self.colors['fg']).pack(side="left", padx=5)
        self.x_col_var = tk.StringVar()
        self.x_menu = tk.OptionMenu(controls_frame, self.x_col_var, "")
        self.x_menu.config(bg=self.colors['secondary'], fg=self.colors['fg'])
        self.x_menu.pack(side="left", padx=5)

        tk.Label(controls_frame, text="Y:", bg=self.colors['surface'], fg=self.colors['fg']).pack(side="left", padx=5)
        self.y_col_var = tk.StringVar()
        self.y_menu = tk.OptionMenu(controls_frame, self.y_col_var, "")
        self.y_menu.config(bg=self.colors['secondary'], fg=self.colors['fg'])
        self.y_menu.pack(side="left", padx=5)

        tk.Button(controls_frame, text="📊 Crear Gráfico", command=self.create_chart,
                 bg=self.colors['accent'], fg=self.colors['bg']).pack(side="left", padx=10)

        # Área de visualización
        self.viz_frame = tk.Frame(frame, bg=self.colors['surface'])
        self.viz_frame.pack(fill="both", expand=True)

    def create_ai_tab(self):
        """Crea la pestaña de IA"""
        frame = ttk.Frame(self.notebook)
        self.notebook.add(frame, text="🤖 IA")

        # Entrada de comandos
        input_frame = tk.Frame(frame, bg=self.colors['surface'])
        input_frame.pack(fill="x", pady=(0, 10))

        tk.Label(input_frame, text="Comando en lenguaje natural:", font=self.header_font,
                bg=self.colors['surface'], fg=self.colors['accent']).pack(anchor="w", padx=5, pady=5)

        self.ai_command_text = scrolledtext.ScrolledText(input_frame, height=5, bg=self.colors['surface_light'],
                                                       fg=self.colors['fg'], font=self.body_font)
        self.ai_command_text.pack(fill="x", padx=5, pady=5)

        tk.Button(input_frame, text="🚀 Ejecutar", command=self.execute_ai_command,
                 bg=self.colors['accent'], fg=self.colors['bg'], font=self.body_font).pack(pady=5)

        # Resultados
        tk.Label(frame, text="Resultados:", font=self.header_font,
                bg=self.colors['bg'], fg=self.colors['accent']).pack(anchor="w", padx=5)

        self.ai_results_text = scrolledtext.ScrolledText(frame, bg=self.colors['surface_light'],
                                                       fg=self.colors['fg'], font=self.body_font)
        self.ai_results_text.pack(fill="both", expand=True, padx=5, pady=5)

    def create_export_tab(self):
        """Crea la pestaña de exportación"""
        frame = ttk.Frame(self.notebook)
        self.notebook.add(frame, text="💾 Exportar")

        # Opciones de exportación
        export_frame = tk.Frame(frame, bg=self.colors['surface'])
        export_frame.pack(fill="x", pady=(0, 20))

        tk.Label(export_frame, text="Formato:", bg=self.colors['surface'], fg=self.colors['fg']).pack(side="left", padx=5)
        self.export_format_var = tk.StringVar(value="excel")
        formats = ["excel", "csv", "json", "pdf"]
        format_menu = tk.OptionMenu(export_frame, self.export_format_var, *formats)
        format_menu.config(bg=self.colors['secondary'], fg=self.colors['fg'])
        format_menu.pack(side="left", padx=5)

        tk.Button(export_frame, text="📤 Exportar", command=self.export_data,
                 bg=self.colors['success'], fg=self.colors['bg']).pack(side="left", padx=10)

        # Vista previa
        preview_frame = tk.Frame(frame, bg=self.colors['surface'])
        preview_frame.pack(fill="both", expand=True)

        tk.Label(preview_frame, text="Vista Previa de Exportación", font=self.header_font,
                bg=self.colors['surface'], fg=self.colors['accent']).pack(pady=10)

        self.export_preview = scrolledtext.ScrolledText(preview_frame, bg=self.colors['surface_light'],
                                                      fg=self.colors['fg'], font=('Consolas', 9))
        self.export_preview.pack(fill="both", expand=True, padx=5, pady=5)

    def create_tooltip(self, widget, text):
        """Crea tooltips para widgets"""
        def show_tooltip(event):
            if hasattr(self, 'tooltip'):
                self.tooltip.destroy()
            self.tooltip = tk.Toplevel()
            self.tooltip.wm_overrideredirect(True)
            self.tooltip.wm_geometry(f"+{event.x_root+10}+{event.y_root+10}")
            label = tk.Label(self.tooltip, text=text, bg=self.colors['surface'],
                           fg=self.colors['fg'], relief="solid", bd=1)
            label.pack()

        def hide_tooltip(event):
            if hasattr(self, 'tooltip'):
                self.tooltip.destroy()

        widget.bind("<Enter>", show_tooltip)
        widget.bind("<Leave>", hide_tooltip)

    def load_data(self):
        """Carga archivo de datos"""
        file_path = filedialog.askopenfilename(
            filetypes=[("Excel files", "*.xlsx"), ("CSV files", "*.csv"),
                      ("SQLite databases", "*.db"), ("All files", "*.*")]
        )
        if file_path:
            self.update_status("Cargando datos...", "warning")
            self.progress.start()
            success = self.analyzer.load_data_source(file_path)
            self.progress.stop()

            if success:
                self.current_file = file_path
                self.update_data_view()
                self.update_structure_view()
                self.update_column_menus()
                self.update_status(f"Datos cargados: {file_path}", "success")
            else:
                self.update_status("Error cargando datos", "error")

    def update_data_view(self):
        """Actualiza la vista de datos"""
        # Limpiar treeview
        for item in self.data_tree.get_children():
            self.data_tree.delete(item)

        df = self.analyzer._get_dataframe('main')
        if df is not None and not df.empty:
            # Configurar columnas
            self.data_tree["columns"] = list(df.columns)
            for col in df.columns:
                self.data_tree.heading(col, text=col)
                self.data_tree.column(col, width=100)

            # Agregar filas (máximo 1000 para rendimiento)
            for i, row in df.head(1000).iterrows():
                values = [str(val) for val in row]
                self.data_tree.insert("", "end", values=values)

    def update_structure_view(self):
        """Actualiza la vista de estructura"""
        self.structure_text.delete(1.0, tk.END)

        if self.analyzer.data_insights:
            for sheet_name, insights in self.analyzer.data_insights.items():
                self.structure_text.insert(tk.END, f"📋 Hoja: {sheet_name}\n")
                self.structure_text.insert(tk.END, f"   Dimensiones: {insights['shape'][0]} filas × {insights['shape'][1]} columnas\n")
                self.structure_text.insert(tk.END, f"   Columnas: {', '.join(insights['columns'])}\n")
                self.structure_text.insert(tk.END, f"   Numéricas: {insights['numeric_columns']}\n")
                self.structure_text.insert(tk.END, f"   Categóricas: {insights['categorical_columns']}\n")
                self.structure_text.insert(tk.END, f"   Fechas: {insights['date_columns']}\n\n")

    def update_column_menus(self):
        """Actualiza los menús de columnas"""
        df = self.analyzer._get_dataframe('main')
        if df is not None:
            columns = list(df.columns)

            # Actualizar menú X
            menu = self.x_menu["menu"]
            menu.delete(0, "end")
            for col in columns:
                menu.add_command(label=col, command=lambda c=col: self.x_col_var.set(c))

            # Actualizar menú Y
            menu = self.y_menu["menu"]
            menu.delete(0, "end")
            for col in columns:
                menu.add_command(label=c, command=lambda c=col: self.y_col_var.set(c))

    def save_data(self):
        """Guarda los datos"""
        if self.current_file:
            # Implementar guardado
            self.update_status("Datos guardados", "success")
        else:
            self.save_data_as()

    def save_data_as(self):
        """Guardar como"""
        file_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx"), ("CSV files", "*.csv")]
        )
        if file_path:
            # Implementar guardado
            self.update_status(f"Datos guardados como: {file_path}", "success")

    def refresh_data(self):
        """Actualiza la vista de datos"""
        self.update_data_view()
        self.update_structure_view()
        self.update_status("Vista actualizada", "success")

    def clean_data(self):
        """Limpia los datos"""
        # Implementar limpieza
        self.update_status("Datos limpiados", "success")

    def generate_ai_insights(self):
        """Genera insights con IA"""
        self.update_status("Generando insights con IA...", "warning")
        self.progress.start()

        def run_ai():
            insights = self.analyzer.generate_insights_report()
            self.root.after(0, lambda: self.show_ai_results(insights))

        thread = threading.Thread(target=run_ai, daemon=True)
        thread.start()

    def show_ai_results(self, results):
        """Muestra resultados de IA"""
        self.progress.stop()
        self.ai_results_text.delete(1.0, tk.END)
        self.ai_results_text.insert(tk.END, results)
        self.update_status("Insights generados", "success")

    def execute_ai_command(self):
        """Ejecuta comando de IA"""
        command = self.ai_command_text.get(1.0, tk.END).strip()
        if not command:
            return

        self.update_status("Procesando comando...", "warning")

        try:
            # Interpretar comando en lenguaje natural
            result = self._interpret_command(command)
            if result:
                self.ai_results_text.delete(1.0, tk.END)
                self.ai_results_text.insert(tk.END, result)
                self.update_status("Comando ejecutado", "success")
            else:
                self.update_status("Comando no reconocido", "error")
        except Exception as e:
            self.update_status(f"Error: {str(e)}", "error")

    def _interpret_command(self, command):
        """Interpreta comandos en lenguaje natural"""
        command_lower = command.lower()

        # Filtrar
        if "filtra" in command_lower or "filtrar" in command_lower:
            return self._parse_filter_command(command)

        # Ordenar
        elif "ordena" in command_lower or "ordenar" in command_lower:
            return self._parse_sort_command(command)

        # Agrupar
        elif "agrupa" in command_lower or "agrupar" in command_lower:
            return self._parse_group_command(command)

        # Pivote
        elif "pivote" in command_lower or "pivot" in command_lower:
            return self._parse_pivot_command(command)

        # Calcular
        elif "calcula" in command_lower or "calcular" in command_lower:
            return self._parse_calculate_command(command)

        # Fusionar
        elif "fusiona" in command_lower or "fusionar" in command_lower or "merge" in command_lower:
            return self._parse_merge_command(command)

        # Gráfico
        elif "gráfico" in command_lower or "grafico" in command_lower or "chart" in command_lower:
            return self._parse_chart_command(command)

        # Exportar
        elif "exporta" in command_lower or "exportar" in command_lower:
            return self._parse_export_command(command)

        # Limpiar
        elif "limpia" in command_lower or "limpiar" in command_lower or "clean" in command_lower:
            return self._parse_clean_command(command)

        else:
            return "Comando no reconocido. Comandos disponibles:\n- filtra [columna] [operador] [valor]\n- ordena por [columna] [ascendente/descendente]\n- agrupa por [columnas] y [funciones]\n- crea un gráfico [tipo] de [x] por [y]\n- exporta a [formato]"

    def _parse_filter_command(self, command):
        """Parsea comando de filtro"""
        # Ejemplo: "filtra ventas > 1000"
        import re
        match = re.search(r'filtra[r]?\s+(\w+)\s*([<>=!]+|contiene|contains)\s*(.+)', command, re.IGNORECASE)
        if match:
            column, operator, value = match.groups()
            op_map = {
                '>': '>',
                '<': '<',
                '>=': '>=',
                '<=': '<=',
                '==': '==',
                '!=': '!=',
                'contiene': 'contains',
                'contains': 'contains'
            }
            op = op_map.get(operator.strip(), '==')
            if value.isdigit():
                value = float(value)
            result = self.analyzer.perform_operation('filter', {
                'column': column,
                'operator': op,
                'value': value
            })
            if 'result' in result:
                return f"Filtro aplicado: {result['message']}\n\nDatos filtrados:\n{result['result'].head().to_string()}"
            else:
                return f"Error: {result['error']}"
        return "Formato incorrecto. Ejemplo: filtra ventas > 1000"

    def _parse_sort_command(self, command):
        """Parsea comando de ordenamiento"""
        # Ejemplo: "ordena por fecha descendente"
        import re
        match = re.search(r'ordena[r]?\s+por\s+(\w+)\s*(ascendente|descendente|asc|desc)?', command, re.IGNORECASE)
        if match:
            column, order = match.groups()
            ascending = order not in ['descendente', 'desc'] if order else True
            result = self.analyzer.perform_operation('sort', {
                'column': column,
                'ascending': ascending
            })
            if 'result' in result:
                return f"Ordenamiento aplicado: {result['message']}\n\nDatos ordenados:\n{result['result'].head().to_string()}"
            else:
                return f"Error: {result['error']}"
        return "Formato incorrecto. Ejemplo: ordena por fecha descendente"

    def _parse_group_command(self, command):
        """Parsea comando de agrupamiento"""
        # Ejemplo: "agrupa por producto y suma ventas"
        import re
        match = re.search(r'agrupa[r]?\s+por\s+(.+?)\s+y\s+(.+)', command, re.IGNORECASE)
        if match:
            group_cols_str, agg_str = match.groups()
            group_cols = [col.strip() for col in group_cols_str.split(',')]
            # Parsear funciones de agregación simples
            agg_funcs = {}
            for part in agg_str.split(','):
                if 'suma' in part.lower():
                    col = part.lower().replace('suma', '').strip()
                    agg_funcs[col] = 'sum'
                elif 'cuenta' in part.lower() or 'count' in part.lower():
                    col = part.lower().replace('cuenta', '').replace('count', '').strip()
                    agg_funcs[col] = 'count'
                elif 'promedio' in part.lower() or 'mean' in part.lower():
                    col = part.lower().replace('promedio', '').replace('mean', '').strip()
                    agg_funcs[col] = 'mean'
            result = self.analyzer.perform_operation('group', {
                'group_by': group_cols,
                'agg_funcs': agg_funcs
            })
            if 'result' in result:
                return f"Agrupamiento aplicado: {result['message']}\n\nDatos agrupados:\n{result['result'].to_string()}"
            else:
                return f"Error: {result['error']}"
        return "Formato incorrecto. Ejemplo: agrupa por producto y suma ventas"

    def _parse_pivot_command(self, command):
        """Parsea comando de pivote"""
        # Ejemplo: "crea pivote con índice producto, columnas región, valores ventas"
        import re
        match = re.search(r'pivote.*?índice\s+(\w+).*?columnas\s+(\w+).*?valores\s+(\w+)', command, re.IGNORECASE)
        if match:
            index, columns, values = match.groups()
            result = self.analyzer.perform_operation('pivot', {
                'index': index,
                'columns': columns,
                'values': values,
                'aggfunc': 'sum'
            })
            if 'result' in result:
                return f"Pivote creado: {result['message']}\n\nTabla pivote:\n{result['result'].to_string()}"
            else:
                return f"Error: {result['error']}"
        return "Formato incorrecto. Ejemplo: crea pivote con índice producto, columnas región, valores ventas"

    def _parse_calculate_command(self, command):
        """Parsea comando de cálculo"""
        # Ejemplo: "calcula ganancia como ventas - costos"
        import re
        match = re.search(r'calcula[r]?\s+(\w+)\s+como\s+(.+)', command, re.IGNORECASE)
        if match:
            new_col, expression = match.groups()
            result = self.analyzer.perform_operation('calculate', {
                'new_column': new_col,
                'expression': expression
            })
            if 'result' in result:
                return f"Cálculo aplicado: {result['message']}\n\nDatos con nueva columna:\n{result['result'].head().to_string()}"
            else:
                return f"Error: {result['error']}"
        return "Formato incorrecto. Ejemplo: calcula ganancia como ventas - costos"

    def _parse_merge_command(self, command):
        """Parsea comando de fusión"""
        # Ejemplo: "fusiona con hoja2 por id"
        import re
        match = re.search(r'fusiona[r]?\s+con\s+(\w+)\s+por\s+(\w+)', command, re.IGNORECASE)
        if match:
            sheet, column = match.groups()
            result = self.analyzer.perform_operation('merge', {
                'right_sheet': sheet,
                'left_on': column,
                'right_on': column,
                'how': 'inner'
            })
            if 'result' in result:
                return f"Fusión aplicada: {result['message']}\n\nDatos fusionados:\n{result['result'].head().to_string()}"
            else:
                return f"Error: {result['error']}"
        return "Formato incorrecto. Ejemplo: fusiona con hoja2 por id"

    def _parse_chart_command(self, command):
        """Parsea comando de gráfico"""
        # Ejemplo: "crea un gráfico de barras de producto por ventas"
        import re
        match = re.search(r'gráfico.*?(\w+).*?(\w+)\s+por\s+(\w+)', command, re.IGNORECASE)
        if match:
            chart_type, x_col, y_col = match.groups()
            type_map = {
                'barras': 'bar',
                'líneas': 'line',
                'lineas': 'line',
                'dispersión': 'scatter',
                'dispersion': 'scatter',
                'histograma': 'hist',
                'cajas': 'box'
            }
            chart_type = type_map.get(chart_type.lower(), 'bar')
            result = self.analyzer.perform_operation('visualize', {
                'type': chart_type,
                'x': x_col,
                'y': y_col,
                'title': f'Gráfico {chart_type}'
            })
            if 'result' in result:
                self.show_chart(result['result'])
                return f"Gráfico creado: {result['message']}"
            else:
                return f"Error: {result['error']}"
        return "Formato incorrecto. Ejemplo: crea un gráfico de barras de producto por ventas"

    def _parse_export_command(self, command):
        """Parsea comando de exportación"""
        # Ejemplo: "exporta a excel"
        import re
        match = re.search(r'exporta[r]?\s+a\s+(\w+)', command, re.IGNORECASE)
        if match:
            format_type = match.group(1).lower()
            if format_type in ['excel', 'csv', 'json', 'pdf']:
                file_path = f'export_{int(time.time())}.{format_type}'
                result = self.analyzer.perform_operation('export', {
                    'format': format_type,
                    'path': file_path
                })
                if 'result' in result:
                    return f"Exportación completada: {result['message']}"
                else:
                    return f"Error: {result['error']}"
        return "Formato incorrecto. Ejemplo: exporta a excel"

    def _parse_clean_command(self, command):
        """Parsea comando de limpieza"""
        # Ejemplo: "limpia duplicados"
        operations = []
        if "duplicados" in command.lower():
            operations.append('drop_duplicates')
        if "nulos" in command.lower() or "null" in command.lower():
            operations.append('drop_null')
        if "normaliza" in command.lower():
            operations.append('normalize')

        if operations:
            result = self.analyzer.perform_operation('clean', {
                'operations': operations
            })
            if 'result' in result:
                return f"Limpieza aplicada: {result['message']}\n\nDatos limpiados:\n{result['result'].head().to_string()}"
            else:
                return f"Error: {result['error']}"
        return "Formato incorrecto. Ejemplo: limpia duplicados"

    def show_filter_dialog(self):
        """Muestra diálogo de filtro"""
        dialog = FilterDialog(self.root, self.analyzer, self.colors)
        self.root.wait_window(dialog)

    def show_sort_dialog(self):
        """Muestra diálogo de ordenamiento"""
        dialog = SortDialog(self.root, self.analyzer, self.colors)
        self.root.wait_window(dialog)

    def show_group_dialog(self):
        """Muestra diálogo de agrupamiento"""
        dialog = GroupDialog(self.root, self.analyzer, self.colors)
        self.root.wait_window(dialog)

    def show_pivot_dialog(self):
        """Muestra diálogo de pivote"""
        dialog = PivotDialog(self.root, self.analyzer, self.colors)
        self.root.wait_window(dialog)

    def show_calculate_dialog(self):
        """Muestra diálogo de cálculo"""
        dialog = CalculateDialog(self.root, self.analyzer, self.colors)
        self.root.wait_window(dialog)

    def show_merge_dialog(self):
        """Muestra diálogo de fusión"""
        dialog = MergeDialog(self.root, self.analyzer, self.colors)
        self.root.wait_window(dialog)

    def create_chart(self):
        """Crea gráfico"""
        params = {
            'type': self.chart_type_var.get(),
            'x': self.x_col_var.get(),
            'y': self.y_col_var.get(),
            'title': f'Gráfico {self.chart_type_var.get()}'
        }

        result = self.analyzer.perform_operation('visualize', params)
        if 'result' in result:
            self.show_chart(result['result'])
            self.update_status(result['message'], "success")
        else:
            self.update_status(result['error'], "error")

    def show_chart(self, img_path):
        """Muestra gráfico"""
        # Limpiar frame anterior
        for widget in self.viz_frame.winfo_children():
            widget.destroy()

        # Cargar imagen
        try:
            img = Image.open(img_path)
            img = img.resize((800, 600), Image.Resampling.LANCZOS)
            photo = ImageTk.PhotoImage(img)

            label = tk.Label(self.viz_frame, image=photo, bg=self.colors['surface'])
            label.image = photo
            label.pack(expand=True)

            self.chart_images.append(img_path)
        except Exception as e:
            tk.Label(self.viz_frame, text=f"Error cargando gráfico: {str(e)}",
                    bg=self.colors['surface'], fg=self.colors['error']).pack()

    def export_data(self):
        """Exporta datos"""
        format_type = self.export_format_var.get()
        file_path = filedialog.asksaveasfilename(
            defaultextension=f".{format_type}",
            filetypes=[(f"{format_type.upper()} files", f"*.{format_type}")]
        )

        if file_path:
            params = {'format': format_type, 'path': file_path}
            result = self.analyzer.perform_operation('export', params)
            if 'result' in result:
                self.update_status(result['message'], "success")
            else:
                self.update_status(result['error'], "error")

    def show_help(self):
        """Muestra ayuda"""
        help_text = """
🚀 Automatización Avanzada de Datos para Power BI

Funcionalidades principales:

📊 CARGA DE DATOS
- Soporta Excel (.xlsx), CSV, SQLite
- Análisis automático de estructura
- Detección de tipos de datos

🔍 ANÁLISIS AVANZADO
- Filtrado inteligente
- Ordenamiento múltiple
- Agrupamiento y agregaciones
- Tablas pivote
- Cálculos de columnas
- Fusión de datos

📈 VISUALIZACIÓN
- Gráficos: barras, líneas, dispersión, histogramas, cajas
- Exportación de imágenes de alta calidad

🤖 INTELIGENCIA ARTIFICIAL
- Interpretación de comandos en lenguaje natural
- Generación automática de insights
- Recomendaciones de análisis

💾 EXPORTACIÓN
- Múltiples formatos: Excel, CSV, JSON, PDF
- Configuración personalizable

COMANDOS DE EJEMPLO:
- "filtra las ventas mayores a 1000"
- "ordena por fecha descendente"
- "agrupa por producto y suma ventas"
- "crea un gráfico de barras de ventas por mes"
- "exporta a PDF"

Atajos de teclado:
- Ctrl+O: Cargar datos
- Ctrl+S: Guardar
- F5: Actualizar vista
- F1: Ayuda
"""
        dialog = HelpDialog(self.root, help_text, self.colors)

    def update_status(self, message, color="fg"):
        """Actualiza el mensaje de estado"""
        self.status_label.config(text=message, fg=self.colors.get(color, self.colors['fg']))

# Diálogos especializados

class FilterDialog(tk.Toplevel):
    def __init__(self, parent, analyzer, colors):
        super().__init__(parent)
        self.analyzer = analyzer
        self.colors = colors
        self.title("Filtrar Datos")
        self.geometry("400x300")
        self.configure(bg=colors['surface'])
        self.create_widgets()

    def create_widgets(self):
        tk.Label(self, text="Filtrar Datos", font=("Segoe UI", 14, "bold"),
                bg=self.colors['surface'], fg=self.colors['accent']).pack(pady=10)

        # Columna
        tk.Label(self, text="Columna:", bg=self.colors['surface'], fg=self.colors['fg']).pack(anchor="w", padx=20)
        self.col_var = tk.StringVar()
        df = self.analyzer._get_dataframe('main')
        if df is not None:
            col_menu = tk.OptionMenu(self, self.col_var, *df.columns)
            col_menu.config(bg=self.colors['secondary'], fg=self.colors['fg'])
            col_menu.pack(pady=5)

        # Operador
        tk.Label(self, text="Operador:", bg=self.colors['surface'], fg=self.colors['fg']).pack(anchor="w", padx=20)
        self.op_var = tk.StringVar(value="==")
        ops = ["==", "!=", ">", "<", ">=", "<=", "contains"]
        op_menu = tk.OptionMenu(self, self.op_var, *ops)
        op_menu.config(bg=self.colors['secondary'], fg=self.colors['fg'])
        op_menu.pack(pady=5)

        # Valor
        tk.Label(self, text="Valor:", bg=self.colors['surface'], fg=self.colors['fg']).pack(anchor="w", padx=20)
        self.value_entry = tk.Entry(self, bg=self.colors['surface_light'], fg=self.colors['fg'])
        self.value_entry.pack(pady=5, padx=20, fill="x")

        # Botones
        btn_frame = tk.Frame(self, bg=self.colors['surface'])
        btn_frame.pack(pady=20)

        tk.Button(btn_frame, text="Aplicar", command=self.apply_filter,
                 bg=self.colors['success'], fg=self.colors['bg']).pack(side="left", padx=5)
        tk.Button(btn_frame, text="Cancelar", command=self.destroy,
                 bg=self.colors['error'], fg=self.colors['bg']).pack(side="left", padx=5)

    def apply_filter(self):
        params = {
            'column': self.col_var.get(),
            'operator': self.op_var.get(),
            'value': self.value_entry.get()
        }
        result = self.analyzer.perform_operation('filter', params)
        if 'result' in result:
            messagebox.showinfo("Éxito", result['message'])
        else:
            messagebox.showerror("Error", result['error'])
        self.destroy()

class SortDialog(tk.Toplevel):
    def __init__(self, parent, analyzer, colors):
        super().__init__(parent)
        self.analyzer = analyzer
        self.colors = colors
        self.title("Ordenar Datos")
        self.geometry("300x200")
        self.configure(bg=colors['surface'])
        self.create_widgets()

    def create_widgets(self):
        tk.Label(self, text="Ordenar Datos", font=("Segoe UI", 14, "bold"),
                bg=self.colors['surface'], fg=self.colors['accent']).pack(pady=10)

        tk.Label(self, text="Columna:", bg=self.colors['surface'], fg=self.colors['fg']).pack(anchor="w", padx=20)
        self.col_var = tk.StringVar()
        df = self.analyzer._get_dataframe('main')
        if df is not None:
            col_menu = tk.OptionMenu(self, self.col_var, *df.columns)
            col_menu.config(bg=self.colors['secondary'], fg=self.colors['fg'])
            col_menu.pack(pady=5)

        self.asc_var = tk.BooleanVar(value=True)
        tk.Checkbutton(self, text="Ascendente", variable=self.asc_var,
                      bg=self.colors['surface'], fg=self.colors['fg'],
                      selectcolor=self.colors['secondary']).pack(pady=5)

        btn_frame = tk.Frame(self, bg=self.colors['surface'])
        btn_frame.pack(pady=20)

        tk.Button(btn_frame, text="Ordenar", command=self.apply_sort,
                 bg=self.colors['success'], fg=self.colors['bg']).pack(side="left", padx=5)
        tk.Button(btn_frame, text="Cancelar", command=self.destroy,
                 bg=self.colors['error'], fg=self.colors['bg']).pack(side="left", padx=5)

    def apply_sort(self):
        params = {
            'column': self.col_var.get(),
            'ascending': self.asc_var.get()
        }
        result = self.analyzer.perform_operation('sort', params)
        if 'result' in result:
            messagebox.showinfo("Éxito", result['message'])
        else:
            messagebox.showerror("Error", result['error'])
        self.destroy()

class GroupDialog(tk.Toplevel):
    def __init__(self, parent, analyzer, colors):
        super().__init__(parent)
        self.analyzer = analyzer
        self.colors = colors
        self.title("Agrupar Datos")
        self.geometry("400x300")
        self.configure(bg=colors['surface'])
        self.create_widgets()

    def create_widgets(self):
        tk.Label(self, text="Agrupar Datos", font=("Segoe UI", 14, "bold"),
                bg=self.colors['surface'], fg=self.colors['accent']).pack(pady=10)

        tk.Label(self, text="Columnas para agrupar:", bg=self.colors['surface'], fg=self.colors['fg']).pack(anchor="w", padx=20)
        self.group_cols = tk.Listbox(self, selectmode="multiple", bg=self.colors['surface_light'], fg=self.colors['fg'])
        df = self.analyzer._get_dataframe('main')
        if df is not None:
            for col in df.columns:
                self.group_cols.insert(tk.END, col)
        self.group_cols.pack(pady=5, padx=20, fill="x")

        tk.Label(self, text="Funciones de agregación:", bg=self.colors['surface'], fg=self.colors['fg']).pack(anchor="w", padx=20)
        self.agg_text = scrolledtext.ScrolledText(self, height=5, bg=self.colors['surface_light'], fg=self.colors['fg'])
        self.agg_text.insert(tk.END, '{"columna": "sum"}')
        self.agg_text.pack(pady=5, padx=20, fill="x")

        btn_frame = tk.Frame(self, bg=self.colors['surface'])
        btn_frame.pack(pady=20)

        tk.Button(btn_frame, text="Agrupar", command=self.apply_group,
                 bg=self.colors['success'], fg=self.colors['bg']).pack(side="left", padx=5)
        tk.Button(btn_frame, text="Cancelar", command=self.destroy,
                 bg=self.colors['error'], fg=self.colors['bg']).pack(side="left", padx=5)

    def apply_group(self):
        selected = [self.group_cols.get(i) for i in self.group_cols.curselection()]
        try:
            agg_funcs = eval(self.agg_text.get(1.0, tk.END))
            params = {
                'group_by': selected,
                'agg_funcs': agg_funcs
            }
            result = self.analyzer.perform_operation('group', params)
            if 'result' in result:
                messagebox.showinfo("Éxito", result['message'])
            else:
                messagebox.showerror("Error", result['error'])
        except:
            messagebox.showerror("Error", "Formato de funciones de agregación inválido")
        self.destroy()

class PivotDialog(tk.Toplevel):
    def __init__(self, parent, analyzer, colors):
        super().__init__(parent)
        self.analyzer = analyzer
        self.colors = colors
        self.title("Tabla Pivote")
        self.geometry("400x350")
        self.configure(bg=colors['surface'])
        self.create_widgets()

    def create_widgets(self):
        tk.Label(self, text="Tabla Pivote", font=("Segoe UI", 14, "bold"),
                bg=self.colors['surface'], fg=self.colors['accent']).pack(pady=10)

        fields = [
            ("Índice:", "index"),
            ("Columnas:", "columns"),
            ("Valores:", "values")
        ]

        self.vars = {}
        df = self.analyzer._get_dataframe('main')
        if df is not None:
            for label, var_name in fields:
                tk.Label(self, text=label, bg=self.colors['surface'], fg=self.colors['fg']).pack(anchor="w", padx=20)
                var = tk.StringVar()
                menu = tk.OptionMenu(self, var, *df.columns)
                menu.config(bg=self.colors['secondary'], fg=self.colors['fg'])
                menu.pack(pady=5)
                self.vars[var_name] = var

        tk.Label(self, text="Función:", bg=self.colors['surface'], fg=self.colors['fg']).pack(anchor="w", padx=20)
        self.agg_var = tk.StringVar(value="sum")
        agg_menu = tk.OptionMenu(self, self.agg_var, "sum", "mean", "count", "min", "max")
        agg_menu.config(bg=self.colors['secondary'], fg=self.colors['fg'])
        agg_menu.pack(pady=5)

        btn_frame = tk.Frame(self, bg=self.colors['surface'])
        btn_frame.pack(pady=20)

        tk.Button(btn_frame, text="Crear Pivote", command=self.apply_pivot,
                 bg=self.colors['success'], fg=self.colors['bg']).pack(side="left", padx=5)
        tk.Button(btn_frame, text="Cancelar", command=self.destroy,
                 bg=self.colors['error'], fg=self.colors['bg']).pack(side="left", padx=5)

    def apply_pivot(self):
        params = {
            'index': self.vars['index'].get(),
            'columns': self.vars['columns'].get(),
            'values': self.vars['values'].get(),
            'aggfunc': self.agg_var.get()
        }
        result = self.analyzer.perform_operation('pivot', params)
        if 'result' in result:
            messagebox.showinfo("Éxito", result['message'])
        else:
            messagebox.showerror("Error", result['error'])
        self.destroy()

class CalculateDialog(tk.Toplevel):
    def __init__(self, parent, analyzer, colors):
        super().__init__(parent)
        self.analyzer = analyzer
        self.colors = colors
        self.title("Calcular Columna")
        self.geometry("400x250")
        self.configure(bg=colors['surface'])
        self.create_widgets()

    def create_widgets(self):
        tk.Label(self, text="Calcular Columna", font=("Segoe UI", 14, "bold"),
                bg=self.colors['surface'], fg=self.colors['accent']).pack(pady=10)

        tk.Label(self, text="Nueva columna:", bg=self.colors['surface'], fg=self.colors['fg']).pack(anchor="w", padx=20)
        self.new_col_entry = tk.Entry(self, bg=self.colors['surface_light'], fg=self.colors['fg'])
        self.new_col_entry.pack(pady=5, padx=20, fill="x")

        tk.Label(self, text="Expresión (ej: columna1 + columna2):", bg=self.colors['surface'], fg=self.colors['fg']).pack(anchor="w", padx=20)
        self.expr_entry = tk.Entry(self, bg=self.colors['surface_light'], fg=self.colors['fg'])
        self.expr_entry.pack(pady=5, padx=20, fill="x")

        btn_frame = tk.Frame(self, bg=self.colors['surface'])
        btn_frame.pack(pady=20)

        tk.Button(btn_frame, text="Calcular", command=self.apply_calculate,
                 bg=self.colors['success'], fg=self.colors['bg']).pack(side="left", padx=5)
        tk.Button(btn_frame, text="Cancelar", command=self.destroy,
                 bg=self.colors['error'], fg=self.colors['bg']).pack(side="left", padx=5)

    def apply_calculate(self):
        params = {
            'new_column': self.new_col_entry.get(),
            'expression': self.expr_entry.get()
        }
        result = self.analyzer.perform_operation('calculate', params)
        if 'result' in result:
            messagebox.showinfo("Éxito", result['message'])
        else:
            messagebox.showerror("Error", result['error'])
        self.destroy()

class MergeDialog(tk.Toplevel):
    def __init__(self, parent, analyzer, colors):
        super().__init__(parent)
        self.analyzer = analyzer
        self.colors = colors
        self.title("Fusionar Datos")
        self.geometry("400x300")
        self.configure(bg=colors['surface'])
        self.create_widgets()

    def create_widgets(self):
        tk.Label(self, text="Fusionar Datos", font=("Segoe UI", 14, "bold"),
                bg=self.colors['surface'], fg=self.colors['accent']).pack(pady=10)

        tk.Label(self, text="Hoja derecha:", bg=self.colors['surface'], fg=self.colors['fg']).pack(anchor="w", padx=20)
        self.right_sheet_var = tk.StringVar()
        if isinstance(self.analyzer.current_data, dict):
            sheets = list(self.analyzer.current_data.keys())
            right_menu = tk.OptionMenu(self, self.right_sheet_var, *sheets)
            right_menu.config(bg=self.colors['secondary'], fg=self.colors['fg'])
            right_menu.pack(pady=5)

        tk.Label(self, text="Columna izquierda:", bg=self.colors['surface'], fg=self.colors['fg']).pack(anchor="w", padx=20)
        self.left_on_var = tk.StringVar()
        df = self.analyzer._get_dataframe('main')
        if df is not None:
            left_menu = tk.OptionMenu(self, self.left_on_var, *df.columns)
            left_menu.config(bg=self.colors['secondary'], fg=self.colors['fg'])
            left_menu.pack(pady=5)

        tk.Label(self, text="Columna derecha:", bg=self.colors['surface'], fg=self.colors['fg']).pack(anchor="w", padx=20)
        self.right_on_var = tk.StringVar()
        right_menu = tk.OptionMenu(self, self.right_on_var, "")
        right_menu.config(bg=self.colors['secondary'], fg=self.colors['fg'])
        right_menu.pack(pady=5)

        tk.Label(self, text="Tipo de fusión:", bg=self.colors['surface'], fg=self.colors['fg']).pack(anchor="w", padx=20)
        self.how_var = tk.StringVar(value="inner")
        how_menu = tk.OptionMenu(self, self.how_var, "inner", "left", "right", "outer")
        how_menu.config(bg=self.colors['secondary'], fg=self.colors['fg'])
        how_menu.pack(pady=5)

        btn_frame = tk.Frame(self, bg=self.colors['surface'])
        btn_frame.pack(pady=20)

        tk.Button(btn_frame, text="Fusionar", command=self.apply_merge,
                 bg=self.colors['success'], fg=self.colors['bg']).pack(side="left", padx=5)
        tk.Button(btn_frame, text="Cancelar", command=self.destroy,
                 bg=self.colors['error'], fg=self.colors['bg']).pack(side="left", padx=5)

    def apply_merge(self):
        params = {
            'right_sheet': self.right_sheet_var.get(),
            'left_on': self.left_on_var.get(),
            'right_on': self.right_on_var.get(),
            'how': self.how_var.get()
        }
        result = self.analyzer.perform_operation('merge', params)
        if 'result' in result:
            messagebox.showinfo("Éxito", result['message'])
        else:
            messagebox.showerror("Error", result['error'])
        self.destroy()

class HelpDialog(tk.Toplevel):
    def __init__(self, parent, help_text, colors):
        super().__init__(parent)
        self.title("Ayuda - Automatización de Datos")
        self.geometry("700x500")
        self.configure(bg=colors['surface'])
        self.create_widgets(help_text, colors)

    def create_widgets(self, help_text, colors):
        text_widget = scrolledtext.ScrolledText(self, wrap=tk.WORD, bg=colors['surface_light'],
                                               fg=colors['fg'], font=('Consolas', 10))
        text_widget.pack(fill="both", expand=True, padx=10, pady=10)
        text_widget.insert(tk.END, help_text)
        text_widget.config(state=tk.DISABLED)

        tk.Button(self, text="Cerrar", command=self.destroy,
                 bg=colors['secondary'], fg=colors['fg']).pack(pady=10)

def main():
    root = tk.Tk()
    app = AdvancedDataAutomationGUI(root)
    root.mainloop()

if __name__ == "__main__":
    main()
