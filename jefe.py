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
                hoja.append(["DocumentoJefe", "EmpleadosACargo"])
            else:
                hoja = wb['Jefes']

            actualizado = False
            for fila in hoja.iter_rows(min_row=2):
                if str(fila[0].value).strip() == str(self._Empleado__documento).strip():
                    fila[1].value = ','.join(self.__empleados_a_cargo)
                    actualizado = True
                    break

            if not actualizado:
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
                print("⚠️ La hoja 'Jefes' no existe.")
                return

            hoja = wb['Jefes']
            for fila in hoja.iter_rows(min_row=2, values_only=True):
                if str(fila[0]).strip() == str(documento_jefe).strip():
                    empleados = fila[1].split(',') if fila[1] else []
                    print(f"📋 Empleados a cargo del jefe {documento_jefe}:")
                    for emp in empleados:
                        print(f"- {emp}")
                    return
            print(f"⚠️ No se encontró información de empleados a cargo para el jefe {documento_jefe}.")
        except Exception as e:
            print(f"❌ Error al consultar empleados a cargo: {e}")