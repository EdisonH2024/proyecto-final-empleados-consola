import openpyxl
from datetime import datetime
import re

class Empleado:
    def __init__(self, documento, apellidos, nombres, fecha_nacimiento, salario, fecha_vinculacion):
        try:
            self.__documento = self.validar_documento(documento)
            self.__apellidos = self.validar_texto(apellidos, "Apellidos")
            self.__nombres = self.validar_texto(nombres, "Nombres")
            self.__fecha_nacimiento = self.validar_fecha(fecha_nacimiento, "Fecha de nacimiento")
            self.validar_mayoria_edad(self.__fecha_nacimiento)
            self.__salario = self.validar_salario(salario)
            self.__fecha_vinculacion = self.validar_fecha(fecha_vinculacion, "Fecha de vinculación")
        except Exception as e:
            raise ValueError(f"Error al crear empleado: {e}")

    def validar_documento(self, documento):
        documento = str(documento).strip()
        if not documento.isdigit():
            raise ValueError("El documento debe contener solo números.")
        return documento

    def validar_texto(self, texto, campo):
        texto = texto.strip().title()
        if not re.fullmatch(r"[A-Za-zÁÉÍÓÚÑáéíóúñ\s]+", texto):
            raise ValueError(f"{campo} debe contener solo letras y espacios.")
        return texto

    def validar_fecha(self, fecha_texto, campo):
        try:
            return datetime.strptime(fecha_texto, "%Y-%m-%d").date()
        except ValueError:
            raise ValueError(f"{campo} inválida: {fecha_texto}. Use el formato YYYY-MM-DD.")

    def validar_mayoria_edad(self, fecha_nacimiento):
        hoy = datetime.today().date()
        edad = hoy.year - fecha_nacimiento.year - ((hoy.month, hoy.day) < (fecha_nacimiento.month, fecha_nacimiento.day))
        if edad < 18:
            raise ValueError("La empresa solo admite empleados mayores o iguales a 18 años.")

    def validar_salario(self, salario):
        try:
            salario_float = float(salario)
            if salario_float < 0:
                raise ValueError("El salario no puede ser negativo.")
            return salario_float
        except ValueError:
            raise ValueError("El salario debe ser un número positivo.")

    def guardar_en_excel(self, archivo='empleados.xlsx'):
        try:
            try:
                wb = openpyxl.load_workbook(archivo)
                if 'Empleados' not in wb.sheetnames:
                    hoja = wb.create_sheet('Empleados')
                    hoja.append([
                        "Documento", "Apellidos", "Nombres", "FechaNacimiento", "Salario", "FechaVinculacion"
                    ])
                else:
                    hoja = wb['Empleados']
            except FileNotFoundError:
                wb = openpyxl.Workbook()
                hoja = wb.active
                hoja.title = 'Empleados'
                hoja.append([
                    "Documento", "Apellidos", "Nombres", "FechaNacimiento", "Salario", "FechaVinculacion"
                ])

            documentos_existentes = set()
            for fila in hoja.iter_rows(min_row=2, values_only=True):
                if fila[0] is not None:
                    documentos_existentes.add(str(fila[0]).strip())

            if str(self.__documento).strip() in documentos_existentes:
                print(f" Ya existe un empleado con documento {self.__documento}. No se guardó.")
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
            print(f" Error al guardar en Excel: {e}")

    @staticmethod
    def listar_empleados(archivo='empleados.xlsx'):
        try:
            wb = openpyxl.load_workbook(archivo)
            hoja = wb['Empleados']
            print("📋 Lista de empleados:")
            for fila in hoja.iter_rows(min_row=2, values_only=True):
                print(fila)
        except Exception as e:
            print(f" Error al listar empleados: {e}")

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
            print(f" Error al buscar empleado: {e}")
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
            print(f" Error al eliminar empleado: {e}")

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
            print(f" Error al calcular edad: {e}")
            return None

    @staticmethod
    def editar_empleado(documento, nuevos_datos, archivo='empleados.xlsx'):
        try:
            wb = openpyxl.load_workbook(archivo)
            hoja = wb['Empleados']
            filas = list(hoja.iter_rows(values_only=True))
            hoja.delete_rows(2, hoja.max_row)
            actualizado = False

            for fila in filas[1:]:
                if str(fila[0]) == str(documento):
                    hoja.append([
                        documento,
                        nuevos_datos['apellidos'],
                        nuevos_datos['nombres'],
                        nuevos_datos['fecha_nacimiento'],
                        nuevos_datos['salario'],
                        nuevos_datos['fecha_vinculacion']
                    ])
                    actualizado = True
                else:
                    hoja.append(fila)

            wb.save(archivo)
            if actualizado:
                print(f"✏️ Empleado {documento} actualizado correctamente.")
            else:
                print(f"⚠️ No se encontró el empleado con documento {documento}.")
        except Exception as e:
            print(f"❌ Error al editar empleado: {e}")