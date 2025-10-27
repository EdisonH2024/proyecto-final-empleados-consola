import openpyxl

class Area:
    def __init__(self, nombre_area, descripcion):
        try:
            self.__nombre_area = nombre_area.strip().title()
            self.__descripcion = descripcion.strip()
            self.__lista_empleados = []
        except Exception as e:
            raise ValueError(f"Error al crear área: {e}")

    def agregar_empleado(self, documento_empleado):
        try:
            documento_empleado = str(documento_empleado).strip()
            if documento_empleado == "":
                raise ValueError("Documento de empleado no puede estar vacío.")
            self.__lista_empleados.append(documento_empleado)
            print(f"✅ Empleado {documento_empleado} agregado al área {self.__nombre_area}.")
        except Exception as e:
            print(f"❌ Error al agregar empleado al área: {e}")

    def guardar_en_excel(self, archivo='empleados.xlsx'):
        try:
            wb = openpyxl.load_workbook(archivo)
            if 'Areas' not in wb.sheetnames:
                hoja_areas = wb.create_sheet('Areas')
                hoja_areas.append(["NombreArea", "Descripcion", "Empleados"])
            hoja = wb['Areas']

            # Eliminar registros anteriores del mismo área
            filas = list(hoja.iter_rows(values_only=True))
            hoja.delete_rows(2, hoja.max_row)
            for fila in filas[1:]:
                if str(fila[0]) != str(self.__nombre_area):
                    hoja.append(fila)

            hoja.append([
                self.__nombre_area,
                self.__descripcion,
                ','.join(self.__lista_empleados)
            ])
            wb.save(archivo)
            print("📁 Área guardada en hoja 'Areas'.")
        except Exception as e:
            print(f"❌ Error al guardar área en Excel: {e}")