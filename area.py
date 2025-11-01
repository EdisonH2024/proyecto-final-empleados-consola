import openpyxl
from empleado import Empleado

class Area:
    def __init__(self, id_area, nombre_area, descripcion):
        try:
            self.__id_area = str(id_area).strip()
            self.__nombre_area = nombre_area.strip().title()
            self.__descripcion = descripcion.strip()
            self.__lista_empleados = []
        except Exception as e:
            raise ValueError(f"Error al crear área: {e}")

    def agregar_empleado(self, documento_empleado, archivo='empleados.xlsx'):
        try:
            documento_empleado = str(documento_empleado).strip()
            if documento_empleado == "":
                raise ValueError("Documento de empleado no puede estar vacío.")
            if not Empleado.buscar_empleado(documento_empleado, archivo):
                raise ValueError(f"Empleado con documento {documento_empleado} no existe.")
            self.__lista_empleados.append(documento_empleado)
            print(f"✅ Empleado {documento_empleado} agregado al área {self.__nombre_area}.")
        except Exception as e:
            print(f" Error al agregar empleado al área: {e}")

    def guardar_en_excel(self, archivo='empleados.xlsx'):
        try:
            wb = openpyxl.load_workbook(archivo)
            if 'Areas' not in wb.sheetnames:
                hoja = wb.create_sheet('Areas')
                hoja.append(["IDArea", "NombreArea", "Descripcion", "Empleados"])

            hoja = wb['Areas']

            # Validar si el área ya existe por ID o nombre
            for fila in hoja.iter_rows(min_row=2, values_only=True):
                if str(fila[0]).strip() == self.__id_area or str(fila[1]).strip().title() == self.__nombre_area:
                    print(f" El área '{self.__nombre_area}' o ID '{self.__id_area}' ya existe. No se guardó.")
                    return

            hoja.append([
                self.__id_area,
                self.__nombre_area,
                self.__descripcion,
                ','.join(self.__lista_empleados)
            ])
            wb.save(archivo)
            print("📁 Área guardada exitosamente.")
        except Exception as e:
            print(f" Error al guardar área en Excel: {e}")

    @staticmethod
    def consultar_empleados_por_id(id_area, archivo='empleados.xlsx'):
        try:
            wb = openpyxl.load_workbook(archivo)
            if 'Areas' not in wb.sheetnames:
                print(" La hoja 'Areas' no existe.")
                return

            hoja = wb['Areas']
            id_area_normalizado = str(id_area).strip()
            empleados_encontrados = None

            for fila in hoja.iter_rows(min_row=2, values_only=True):
                id_en_excel = str(fila[0]).strip() if fila[0] is not None else ""
                if id_en_excel == id_area_normalizado:
                    empleados_encontrados = fila[3]
                    break

            if empleados_encontrados:
                empleados = empleados_encontrados.split(',') if empleados_encontrados else []
                print(f" Empleados en el área con ID '{id_area}':")
                for emp in empleados:
                    print(f"- {emp.strip()}")
            else:
                print(f"⚠️ Área con ID '{id_area}' no encontrada o sin empleados asignados.")
        except Exception as e:
            print(f" Error al consultar empleados por ID de área: {e}")

    @staticmethod
    def consultar_empleados_por_area(nombre_area, archivo='empleados.xlsx'):
        try:
            wb = openpyxl.load_workbook(archivo)
            if 'Areas' not in wb.sheetnames:
                print(" La hoja 'Areas' no existe.")
                return

            hoja = wb['Areas']
            nombre_normalizado = nombre_area.strip().title()
            empleados_encontrados = None

            for fila in hoja.iter_rows(min_row=2, values_only=True):
                nombre_en_excel = str(fila[1]).strip().title() if fila[1] is not None else ""
                if nombre_en_excel == nombre_normalizado:
                    empleados_encontrados = fila[3]
                    break

            if empleados_encontrados:
                empleados = empleados_encontrados.split(',') if empleados_encontrados else []
                print(f"📋 Empleados en el área '{nombre_area}':")
                for emp in empleados:
                    print(f"- {emp.strip()}")
            else:
                print(f" Área '{nombre_area}' no encontrada o sin empleados asignados.")
        except Exception as e:
            print(f" Error al consultar empleados por nombre de área: {e}")