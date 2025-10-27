from empleado import Empleado
from jefe import Jefe
from area import Area

def menu_empleados():
    while True:
        print("\n👤 MENÚ EMPLEADOS")
        print("1. Crear empleado")
        print("2. Listar empleados")
        print("3. Buscar empleado")
        print("4. Eliminar empleado")
        print("5. Calcular edad")
        print("6. Crear jefe y asignar empleados")
        print("7. Consultar empleados a cargo de un jefe")
        print("8. Editar empleado")
        print("9. Volver al menú principal")
        opcion = input("Seleccione una opción: ")

        match opcion:
            case "1":
                try:
                    doc = input("Documento: ")
                    ape = input("Apellidos: ")
                    nom = input("Nombres: ")
                    fnac = input("Fecha nacimiento (YYYY-MM-DD): ")
                    fvinc = input("Fecha vinculación (YYYY-MM-DD): ")
                    sal = float(input("Salario: "))
                    emp = Empleado(doc, ape, nom, fnac, sal, fvinc)
                    emp.guardar_en_excel()
                except Exception as e:
                    print(f"❌ Error: {e}")
            case "2":
                Empleado.listar_empleados()
            case "3":
                doc = input("Documento a buscar: ")
                emp = Empleado.buscar_empleado(doc)
                print(emp if emp else "⚠️ Empleado no encontrado.")
            case "4":
                doc = input("Documento a eliminar: ")
                Empleado.eliminar_empleado(doc)
            case "5":
                doc = input("Documento: ")
                Empleado.calcular_edad(doc)
            case "6":
                try:
                    doc = input("Documento jefe: ")
                    ape = input("Apellidos: ")
                    nom = input("Nombres: ")
                    fnac = input("Fecha nacimiento (YYYY-MM-DD): ")
                    fvinc = input("Fecha vinculación (YYYY-MM-DD): ")
                    sal = float(input("Salario: "))
                    jefe = Jefe(doc, ape, nom, fnac, sal, fvinc)
                    while True:
                        emp_doc = input("Documento de empleado a cargo (Enter para terminar): ")
                        if emp_doc == "":
                            break
                        jefe.agregar_empleado_a_cargo(emp_doc)
                    jefe.guardar_empleados_a_cargo()
                except Exception as e:
                    print(f"❌ Error: {e}")
            case "7":
                doc = input("Documento del jefe: ")
                Jefe.consultar_empleados_a_cargo(doc)
            case "8":
                doc = input("Documento del empleado a editar: ")
                if Empleado.buscar_empleado(doc):
                    try:
                        ape = input("Nuevo apellidos: ")
                        nom = input("Nuevo nombres: ")
                        fnac = input("Nueva fecha nacimiento (YYYY-MM-DD): ")
                        fvinc = input("Nueva fecha vinculación (YYYY-MM-DD): ")
                        sal = float(input("Nuevo salario: "))
                        nuevos = {
                            "apellidos": ape.strip().title(),
                            "nombres": nom.strip().title(),
                            "fecha_nacimiento": fnac,
                            "salario": sal,
                            "fecha_vinculacion": fvinc
                        }
                        Empleado.editar_empleado(doc, nuevos)
                    except Exception as e:
                        print(f"❌ Error al editar: {e}")
                else:
                    print("⚠️ Empleado no encontrado.")
            case "9":
                break
            case _:
                print("⚠️ Opción inválida.")

def menu_areas():
    while True:
        print("\n🏢 MENÚ ÁREAS")
        print("1. Crear área y asignar empleados")
        print("2. Consultar empleados por nombre de área")
        print("3. Consultar empleados por ID de área")
        print("4. Volver al menú principal")
        opcion = input("Seleccione una opción: ")

        match opcion:
            case "1":
                try:
                    id_area = input("ID del área: ")
                    nombre = input("Nombre del área: ")
                    descripcion = input("Descripción del área: ")
                    area = Area(id_area, nombre, descripcion)
                    while True:
                        doc_emp = input("Documento de empleado a agregar (Enter para terminar): ")
                        if doc_emp == "":
                            break
                        area.agregar_empleado(doc_emp)
                    area.guardar_en_excel()
                except Exception as e:
                    print(f"❌ Error: {e}")
            case "2":
                nombre = input("Nombre del área a consultar: ")
                Area.consultar_empleados_por_area(nombre)
            case "3":
                id_area = input("ID del área a consultar: ")
                Area.consultar_empleados_por_id(id_area)
            case "4":
                break
            case _:
                print("⚠️ Opción inválida.")

def menu_principal():
    while True:
        print("\n📂 MENÚ PRINCIPAL")
        print("1. Ingresar a Empleados")
        print("2. Ingresar a Áreas")
        print("3. Salir")
        opcion = input("Seleccione una opción: ")

        match opcion:
            case "1":
                menu_empleados()
            case "2":
                menu_areas()
            case "3":
                print("👋 Saliendo del sistema.")
                break
            case _:
                print("⚠️ Opción inválida.")

if __name__ == "__main__":
    menu_principal()