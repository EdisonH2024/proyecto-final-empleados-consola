import openpyxl
from datetime import datetime

class Empleado:
    def __init__(self, documento, apellidos, nombres, fecha_nacimiento, salario, fecha_vinculacion):
        try:
            self.__documento = str(documento).strip()
            self.__apellidos = apellidos.strip().title()
            self.__nombres = nombres.strip().title()
            self.__fecha_nacimiento = self.validar_fecha(fecha_nacimiento)
            self.__salario = self.validar_salario(salario)
            self.__fecha_vinculacion = self.validar_fecha(fecha_vinculacion)
        except Exception as e:
            raise ValueError(f"Error al crear empleado: {e}")

    def validar_fecha(self, fecha_texto):
        try:
            return datetime.strptime(fecha_texto, "%Y-%m-%d").date()
        except ValueError:
            raise ValueError(f"Formato de fecha inválido: {fecha_texto}. Use YYYY-MM-DD.")

    def validar_salario(self, salario):
        try:
            salario_float = float(salario)
            if salario_float < 0:
                raise ValueError("El salario no puede ser negativo.")
            return salario_float
        except ValueError:
            raise ValueError(f"Salario inválido: {salario}. Debe ser un número positivo.")

    def guardar_en_excel(self, archivo='empleados.xlsx'):
        try:
            try:
                wb = openpyxl.load_workbook(archivo)
            except FileNotFoundError:
                wb = openpyxl.Workbook()
                wb.active.title = 'Empleados'
                wb['Empleados'].append([
                    "Documento", "Apellidos", "Nombres", "FechaNacimiento", "Salario", "FechaVinculacion"
                ])

            hoja = wb['Empleados']

            # Validar si el documento ya existe
            for fila in hoja.iter_rows(min_row=2, values_only=True):
                if str(fila[0]) == str(self.__documento):
                    print(f"⚠️ Ya existe un empleado con documento {self.__documento}.")
                    return

            hoja.append([
                self.__documento,
                self.__apellidos,
                self.__nombres,
                self.__fecha_nacimiento.strftime("%Y-%m-%d"),
                self.__salario,
                self.__fecha_vinculacion.strftime("%Y-%m-%d")
            ])
            wb.save(archivo)
            print("✅ Empleado guardado exitosamente.")
        except Exception as e:
            print(f"❌ Error al guardar en Excel: {e}")

    @staticmethod
    def listar_empleados(archivo='empleados.xlsx'):
        try:
            wb = openpyxl.load_workbook(archivo)
            hoja = wb['Empleados']
            print("📋 Lista de empleados:")
            for fila in hoja.iter_rows(min_row=2, values_only=True):
                print(fila)
        except Exception as e:
            print(f"❌ Error al listar empleados: {e}")

    @staticmethod
    def buscar_empleado(documento, archivo='empleados.xlsx'):
        try:
            wb = openpyxl.load_workbook(archivo)
            hoja = wb['Empleados']
            for fila in hoja.iter_rows(min_row=2, values_only=True):
                if str(fila[0]) == str(documento):
                    return fila
            return None
        except Exception as e:
            print(f"❌ Error al buscar empleado: {e}")
            return None

    @staticmethod
    def eliminar_empleado(documento, archivo='empleados.xlsx'):
        try:
            wb = openpyxl.load_workbook(archivo)
            hoja = wb['Empleados']
            filas = list(hoja.iter_rows(values_only=True))
            hoja.delete_rows(2, hoja.max_row)
            eliminados = 0
            for fila in filas[1:]:
                if str(fila[0]) != str(documento):
                    hoja.append(fila)
                else:
                    eliminados += 1
            wb.save(archivo)
            if eliminados:
                print(f"🗑️ Empleado con documento {documento} eliminado.")
            else:
                print(f"⚠️ No se encontró el empleado con documento {documento}.")
        except Exception as e:
            print(f"❌ Error al eliminar empleado: {e}")

    @staticmethod
    def calcular_edad(documento, archivo='empleados.xlsx'):
        try:
            empleado = Empleado.buscar_empleado(documento, archivo)
            if empleado:
                fecha_nac = datetime.strptime(empleado[3], "%Y-%m-%d").date()
                hoy = datetime.today().date()
                edad = hoy.year - fecha_nac.year - ((hoy.month, hoy.day) < (fecha_nac.month, fecha_nac.day))
                print(f"🎂 Edad del empleado: {edad} años")
                return edad
            else:
                print("⚠️ Empleado no encontrado.")
                return None
        except Exception as e:
            print(f"❌ Error al calcular edad: {e}")
            return None