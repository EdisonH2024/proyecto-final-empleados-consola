from empleado import Empleado
import openpyxl
from datetime import datetime

class Jefe(Empleado):
    def __init__(self, documento, apellidos, nombres, fecha_nacimiento, salario, fecha_vinculacion):
        try:
            super().__init__(documento, apellidos, nombres, fecha_nacimiento, salario, fecha_vinculacion)
            self.__empleados_a_cargo = []
        except Exception as e:
            raise ValueError(f"Error al crear jefe: {e}")

    def agregar_empleado_a_cargo(self, documento_empleado):
        try:
            documento_empleado = str(documento_empleado).strip()
            if documento_empleado == "":
                raise ValueError("Documento de empleado no puede estar vacío.")
            self.__empleados_a_cargo.append(documento_empleado)
            print(f"✅ Empleado {documento_empleado} agregado a cargo del jefe.")
        except Exception as e:
            print(f"❌ Error al agregar empleado a cargo: {e}")

    def guardar_empleados_a_cargo(self, archivo='empleados.xlsx'):
        try:
            wb = openpyxl.load_workbook(archivo)
            if 'Jefes' not in wb.sheetnames:
                hoja_jefes = wb.create_sheet('Jefes')
                hoja_jefes.append(["DocumentoJefe", "EmpleadosACargo"])
            hoja = wb['Jefes']

            # Eliminar registros anteriores del mismo jefe
            filas = list(hoja.iter_rows(values_only=True))
            hoja.delete_rows(2, hoja.max_row)
            for fila in filas[1:]:
                if str(fila[0]) != str(self._Empleado__documento):
                    hoja.append(fila)

            hoja.append([
                self._Empleado__documento,
                ','.join(self.__empleados_a_cargo)
            ])
            wb.save(archivo)
            print("📁 Empleados a cargo guardados en hoja 'Jefes'.")
        except Exception as e:
            print(f"❌ Error al guardar empleados a cargo: {e}")

    @staticmethod
    def consultar_empleados_a_cargo(documento_jefe, archivo='empleados.xlsx'):
        try:
            wb = openpyxl.load_workbook(archivo)
            if 'Jefes' not in wb.sheetnames:
                print("⚠️ No existe hoja 'Jefes' en el archivo.")
                return []
            hoja = wb['Jefes']
            for fila in hoja.iter_rows(min_row=2, values_only=True):
                if str(fila[0]) == str(documento_jefe):
                    empleados = fila[1].split(',') if fila[1] else []
                    print(f"👥 Empleados a cargo del jefe {documento_jefe}: {empleados}")
                    return empleados
            print(f"⚠️ No se encontró jefe con documento {documento_jefe}.")
            return []
        except Exception as e:
            print(f"❌ Error al consultar empleados a cargo: {e}")
            return []