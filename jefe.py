from empleado import Empleado
import openpyxl

class Jefe(Empleado):
    def __init__(self, documento, apellidos, nombres, fecha_nacimiento, salario, fecha_vinculacion):
        super().__init__(documento, apellidos, nombres, fecha_nacimiento, salario, fecha_vinculacion)
        self.__empleados_a_cargo = []

    def agregar_empleado_a_cargo(self, documento_empleado, archivo='empleados.xlsx'):
        try:
            if not Empleado.buscar_empleado(documento_empleado, archivo):
                print(f"⚠️ El empleado con documento {documento_empleado} no existe. No se puede asignar.")
                return
            self.__empleados_a_cargo.append(documento_empleado)
            print(f"✅ Empleado {documento_empleado} asignado al jefe {self._Empleado__documento}.")
        except Exception as e:
            print(f"❌ Error al asignar empleado: {e}")

    def guardar_empleados_a_cargo(self, archivo='empleados.xlsx'):
        try:
            wb = openpyxl.load_workbook(archivo)
            if 'Jefes' not in wb.sheetnames:
                hoja = wb.create_sheet('Jefes')
                hoja.append(["DocumentoJefe", "DocumentoEmpleado"])
            else:
                hoja = wb['Jefes']

            # Eliminar filas anteriores del mismo jefe
            filas = list(hoja.iter_rows(values_only=True))
            hoja.delete_rows(2, hoja.max_row)
            for fila in filas[1:]:
                if str(fila[0]) != str(self._Empleado__documento):
                    hoja.append(fila)

            # Agregar nuevas filas por cada empleado
            for emp_doc in self.__empleados_a_cargo:
                hoja.append([self._Empleado__documento, emp_doc])

            wb.save(archivo)
            print("📁 Empleados a cargo guardados correctamente.")
        except Exception as e:
            print(f"❌ Error al guardar empleados a cargo: {e}")

    @staticmethod
    def consultar_empleados_a_cargo(documento_jefe, archivo='empleados.xlsx'):
        try:
            wb = openpyxl.load_workbook(archivo)
            if 'Jefes' not in wb.sheetnames:
                print("⚠️ La hoja 'Jefes' no existe.")
                return

            hoja = wb['Jefes']
            empleados = []
            for fila in hoja.iter_rows(min_row=2, values_only=True):
                if str(fila[0]).strip() == str(documento_jefe).strip():
                    empleados.append(fila[1])

            if empleados:
                print(f"📋 Empleados a cargo del jefe {documento_jefe}:")
                for emp in empleados:
                    print(f"- {emp}")
            else:
                print(f"⚠️ No se encontraron empleados a cargo para el jefe {documento_jefe}.")
        except Exception as e:
            print(f"❌ Error al consultar empleados a cargo: {e}")