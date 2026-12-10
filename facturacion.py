"""
Evaluación Final - Programación Aplicada
Instituto Profesional San Sebastián

Autor: José Brett

Sistema de registro de facturas con persistencia en SQLite y exportación
a Microsoft Excel (.xlsx) por rango de fechas.

La solución implementa:
- Creación automática de base de datos y tablas.
- Modelo de factura y detalle de factura.
- Registro transaccional de cabecera y detalles.
- Validación de entradas y manejo de errores.
- Exportación de facturas a Excel por rango de fechas.
- Interfaz de consola clara y mantenible.

Dependencia externa:
    pip install openpyxl
"""

from __future__ import annotations

import sqlite3
from dataclasses import dataclass, field
from datetime import datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any

try:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    from openpyxl.utils import get_column_letter
except ImportError as exc:
    raise SystemExit(
        "Falta la dependencia 'openpyxl'. Instálela ejecutando: "
        "pip install openpyxl"
    ) from exc


DB_NAME = "evaluacion_final.db"
IVA_PORCENTAJE = Decimal("0.19")
FORMATO_FECHA = "%Y-%m-%d"

FORMAS_PAGO = {
    1: "Efectivo",
    2: "Débito",
    3: "Crédito",
    4: "Transferencia",
}


class FacturaError(Exception):
    """Excepción base para errores funcionales del sistema de facturación."""


class RegistroDuplicadoError(FacturaError):
    """Se utiliza cuando se intenta registrar una factura ya existente."""


class DatosInvalidosError(FacturaError):
    """
    Se utiliza cuando los datos entregados no cumplen las reglas del sistema.
    """


@dataclass
class DetalleFactura:
    """Representa una línea de producto asociada a una factura."""

    nombre_producto: str
    cantidad: int
    precio_unitario: int

    @property
    def total_item(self) -> int:
        """Calcula el total de la línea: cantidad por precio unitario."""
        return self.cantidad * self.precio_unitario


@dataclass
class Factura:
    """
    Representa la cabecera de una factura y sus líneas de detalle.

    Los campos de la cabecera corresponden al modelo solicitado en la
    evaluación: número de factura, cliente, RUT, fecha de emisión, forma de
    pago, IVA, total bruto y total de compra.
    """

    numero_factura: int
    nombre_cliente: str
    rut_cliente: str
    fecha_emision: str
    forma_pago: int
    iva: Decimal = Decimal("0")
    total_bruto: Decimal = Decimal("0")
    total_compra: Decimal = Decimal("0")
    detalles: list[DetalleFactura] = field(default_factory=list)

    def agregar_detalle(self, detalle: DetalleFactura) -> None:
        """Agrega un detalle y recalcula los totales de la factura."""
        self.detalles.append(detalle)
        self.calcular_totales()

    def calcular_totales(self) -> None:
        """
        Calcula subtotal, IVA y total final.

        Supuesto documentado:
        - totalBruto: suma de los ítems antes de IVA.
        - iva: 19 % del totalBruto.
        - totalCompra: totalBruto + IVA.
        """
        subtotal = sum(
            (Decimal(detalle.total_item) for detalle in self.detalles),
            start=Decimal("0"),
        )
        iva = (subtotal * IVA_PORCENTAJE).quantize(
            Decimal("1"),
            rounding=ROUND_HALF_UP,
        )

        self.total_bruto = subtotal
        self.iva = iva
        self.total_compra = subtotal + iva


class DatabaseManager:
    """
    Gestiona la persistencia SQLite.

    Centraliza creación de tablas, inserciones y consultas para evitar que la
    lógica SQL quede distribuida por toda la aplicación.
    """

    def __init__(self, db_path: str = DB_NAME) -> None:
        self.db_path = db_path
        self.crear_tablas()

    def _conectar(self) -> sqlite3.Connection:
        """Crea una conexión con integridad referencial habilitada."""
        conexion = sqlite3.connect(self.db_path)
        conexion.row_factory = sqlite3.Row
        conexion.execute("PRAGMA foreign_keys = ON")
        return conexion

    def crear_tablas(self) -> None:
        """Crea las tablas CabeceraFactura y DetalleFactura si no existen."""
        sql_cabecera = """
            CREATE TABLE IF NOT EXISTS CabeceraFactura (
                numeroFactura INTEGER PRIMARY KEY,
                nombreCliente VARCHAR(100) NOT NULL,
                rutCliente VARCHAR(20) NOT NULL,
                fechaEmision DATE NOT NULL,
                formaPago INTEGER NOT NULL,
                iva NUMERIC NOT NULL,
                totalBruto NUMERIC NOT NULL,
                totalCompra NUMERIC NOT NULL
            )
        """

        sql_detalle = """
            CREATE TABLE IF NOT EXISTS DetalleFactura (
                idDetalle INTEGER PRIMARY KEY AUTOINCREMENT,
                numeroFactura INTEGER NOT NULL,
                nombreProducto TEXT NOT NULL,
                cantidad INTEGER NOT NULL CHECK (cantidad > 0),
                precioUnitario INTEGER NOT NULL CHECK (precioUnitario >= 0),
                totalItem INTEGER NOT NULL CHECK (totalItem >= 0),
                FOREIGN KEY (numeroFactura)
                    REFERENCES CabeceraFactura(numeroFactura)
                    ON UPDATE CASCADE
                    ON DELETE CASCADE
            )
        """

        try:
            with self._conectar() as conexion:
                conexion.execute(sql_cabecera)
                conexion.execute(sql_detalle)
        except sqlite3.Error as exc:
            raise FacturaError(
                "No fue posible crear la estructura de la base de datos: "
                f"{exc}"
            ) from exc

    def existe_factura(self, numero_factura: int) -> bool:
        """Indica si ya existe una factura con el número informado."""
        sql = """
            SELECT 1
            FROM CabeceraFactura
            WHERE numeroFactura = ?
            LIMIT 1
        """
        try:
            with self._conectar() as conexion:
                resultado = conexion.execute(sql, (numero_factura,)).fetchone()
                return resultado is not None
        except sqlite3.Error as exc:
            raise FacturaError(
                f"No fue posible verificar la factura: {exc}"
            ) from exc

    def guardar_factura(self, factura: Factura) -> None:
        """
        Guarda cabecera y detalles en una única transacción.

        Si ocurre cualquier error, SQLite revierte la operación completa,
        evitando dejar una factura registrada parcialmente.
        """
        if not factura.detalles:
            raise DatosInvalidosError(
                "La factura debe contener al menos un producto."
            )

        sql_cabecera = """
            INSERT INTO CabeceraFactura (
                numeroFactura,
                nombreCliente,
                rutCliente,
                fechaEmision,
                formaPago,
                iva,
                totalBruto,
                totalCompra
            )
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        """

        sql_detalle = """
            INSERT INTO DetalleFactura (
                numeroFactura,
                nombreProducto,
                cantidad,
                precioUnitario,
                totalItem
            )
            VALUES (?, ?, ?, ?, ?)
        """

        conexion: sqlite3.Connection | None = None

        try:
            conexion = self._conectar()
            conexion.execute("BEGIN")

            conexion.execute(
                sql_cabecera,
                (
                    factura.numero_factura,
                    factura.nombre_cliente,
                    factura.rut_cliente,
                    factura.fecha_emision,
                    factura.forma_pago,
                    float(factura.iva),
                    float(factura.total_bruto),
                    float(factura.total_compra),
                ),
            )

            for detalle in factura.detalles:
                conexion.execute(
                    sql_detalle,
                    (
                        factura.numero_factura,
                        detalle.nombre_producto,
                        detalle.cantidad,
                        detalle.precio_unitario,
                        detalle.total_item,
                    ),
                )

            conexion.commit()

        except sqlite3.IntegrityError as exc:
            if conexion is not None:
                conexion.rollback()
            if "UNIQUE" in str(exc).upper():
                raise RegistroDuplicadoError(
                    f"La factura N.º {factura.numero_factura} ya existe."
                ) from exc
            raise FacturaError(
                f"No fue posible guardar la factura por una restricción "
                f"de integridad: {exc}"
            ) from exc

        except sqlite3.Error as exc:
            if conexion is not None:
                conexion.rollback()
            raise FacturaError(
                f"No fue posible guardar la factura: {exc}"
            ) from exc

        finally:
            if conexion is not None:
                conexion.close()

    def obtener_facturas_por_fecha(
        self,
        fecha_desde: str,
        fecha_hasta: str,
    ) -> list[sqlite3.Row]:
        """
        Obtiene cabeceras y detalles dentro del rango de fechas informado.
        """
        sql = """
            SELECT
                c.numeroFactura,
                c.nombreCliente,
                c.rutCliente,
                c.fechaEmision,
                c.formaPago,
                c.iva,
                c.totalBruto,
                c.totalCompra,
                d.idDetalle,
                d.nombreProducto,
                d.cantidad,
                d.precioUnitario,
                d.totalItem
            FROM CabeceraFactura AS c
            INNER JOIN DetalleFactura AS d
                ON c.numeroFactura = d.numeroFactura
            WHERE DATE(c.fechaEmision) BETWEEN DATE(?) AND DATE(?)
            ORDER BY c.fechaEmision, c.numeroFactura, d.idDetalle
        """

        try:
            with self._conectar() as conexion:
                return conexion.execute(
                    sql,
                    (fecha_desde, fecha_hasta),
                ).fetchall()
        except sqlite3.Error as exc:
            raise FacturaError(
                f"No fue posible consultar las facturas: {exc}"
            ) from exc


class FacturaService:
    """Contiene las reglas de negocio principales del sistema."""

    def __init__(self, db: DatabaseManager) -> None:
        self.db = db

    def registrar_factura(self, factura: Factura) -> None:
        """Valida reglas de negocio y solicita a la capa de datos guardar."""
        if self.db.existe_factura(factura.numero_factura):
            raise RegistroDuplicadoError(
                f"La factura N.º {factura.numero_factura} ya se encuentra "
                "registrada."
            )

        if not factura.detalles:
            raise DatosInvalidosError(
                "Debe agregar al menos un detalle a la factura."
            )

        factura.calcular_totales()
        self.db.guardar_factura(factura)

    def exportar_facturas_excel(
        self,
        fecha_desde: str,
        fecha_hasta: str,
    ) -> Path | None:
        """
        Exporta las facturas del rango solicitado a un archivo XLSX.

        Retorna la ruta del archivo creado o None si no existen registros.
        """
        desde = datetime.strptime(fecha_desde, FORMATO_FECHA)
        hasta = datetime.strptime(fecha_hasta, FORMATO_FECHA)

        if desde > hasta:
            raise DatosInvalidosError(
                "La fecha inicial no puede ser posterior a la fecha final."
            )

        filas = self.db.obtener_facturas_por_fecha(
            fecha_desde,
            fecha_hasta,
        )

        if not filas:
            return None

        workbook = Workbook()
        hoja = workbook.active
        hoja.title = "Facturas"

        encabezados = [
            "N.º Factura",
            "Cliente",
            "RUT Cliente",
            "Fecha Emisión",
            "Forma de Pago",
            "IVA",
            "Total Bruto",
            "Total Compra",
            "ID Detalle",
            "Producto",
            "Cantidad",
            "Precio Unitario",
            "Total Ítem",
        ]
        hoja.append(encabezados)

        for celda in hoja[1]:
            celda.font = Font(bold=True)
            celda.alignment = Alignment(
                horizontal="center",
                vertical="center",
            )

        for fila in filas:
            hoja.append(
                [
                    fila["numeroFactura"],
                    fila["nombreCliente"],
                    fila["rutCliente"],
                    fila["fechaEmision"],
                    FORMAS_PAGO.get(
                        fila["formaPago"],
                        f"Código {fila['formaPago']}",
                    ),
                    fila["iva"],
                    fila["totalBruto"],
                    fila["totalCompra"],
                    fila["idDetalle"],
                    fila["nombreProducto"],
                    fila["cantidad"],
                    fila["precioUnitario"],
                    fila["totalItem"],
                ]
            )

        hoja.freeze_panes = "A2"
        hoja.auto_filter.ref = hoja.dimensions

        columnas_moneda = ("F", "G", "H", "L", "M")
        for columna in columnas_moneda:
            for celda in hoja[columna][1:]:
                celda.number_format = '$#,##0'

        self._ajustar_anchos(hoja)

        nombre_archivo = (
            f"facturas_{fecha_desde}_a_{fecha_hasta}_"
            f"{datetime.now():%Y%m%d_%H%M%S}.xlsx"
        )
        ruta = Path(nombre_archivo)

        try:
            workbook.save(ruta)
        except OSError as exc:
            raise FacturaError(
                f"No fue posible guardar el archivo Excel: {exc}"
            ) from exc

        return ruta

    @staticmethod
    def _ajustar_anchos(hoja: Any) -> None:
        """Ajusta el ancho de las columnas al contenido de la hoja."""
        for columna in hoja.columns:
            ancho_maximo = 0
            letra = get_column_letter(columna[0].column)

            for celda in columna:
                valor = "" if celda.value is None else str(celda.value)
                ancho_maximo = max(ancho_maximo, len(valor))

            hoja.column_dimensions[letra].width = min(
                ancho_maximo + 2,
                40,
            )


class Validador:
    """Agrupa validaciones reutilizables de la interfaz de consola."""

    @staticmethod
    def leer_texto(mensaje: str, minimo: int = 2) -> str:
        """Solicita texto no vacío con una longitud mínima."""
        while True:
            valor = input(mensaje).strip()
            if len(valor) >= minimo:
                return valor
            print(
                f"Entrada inválida. Ingrese al menos {minimo} caracteres."
            )

    @staticmethod
    def leer_entero(
        mensaje: str,
        minimo: int | None = None,
    ) -> int:
        """Solicita un número entero y aplica límite mínimo opcional."""
        while True:
            try:
                valor = int(input(mensaje).strip())
                if minimo is not None and valor < minimo:
                    print(
                        f"El valor debe ser mayor o igual a {minimo}."
                    )
                    continue
                return valor
            except ValueError:
                print("Entrada inválida. Debe ingresar un número entero.")

    @staticmethod
    def leer_decimal(
        mensaje: str,
        minimo: Decimal | None = None,
    ) -> Decimal:
        """Solicita un valor decimal válido."""
        while True:
            entrada = input(mensaje).strip().replace(",", ".")
            try:
                valor = Decimal(entrada)
                if minimo is not None and valor < minimo:
                    print(
                        f"El valor debe ser mayor o igual a {minimo}."
                    )
                    continue
                return valor
            except InvalidOperation:
                print("Entrada inválida. Debe ingresar un número válido.")

    @staticmethod
    def leer_fecha(mensaje: str) -> str:
        """Solicita una fecha en formato AAAA-MM-DD y valida su existencia."""
        while True:
            valor = input(mensaje).strip()
            try:
                datetime.strptime(valor, FORMATO_FECHA)
                return valor
            except ValueError:
                print(
                    "Fecha inválida. Utilice el formato AAAA-MM-DD "
                    "(ejemplo: 2026-09-11)."
                )

    @staticmethod
    def normalizar_rut(rut: str) -> str:
        """Elimina puntos y guion para facilitar la validación del RUT."""
        return rut.replace(".", "").replace("-", "").upper().strip()

    @classmethod
    def validar_rut(cls, rut: str) -> bool:
        """Valida un RUT chileno mediante módulo 11."""
        limpio = cls.normalizar_rut(rut)

        if len(limpio) < 2:
            return False

        cuerpo = limpio[:-1]
        digito = limpio[-1]

        if not cuerpo.isdigit() or digito not in "0123456789K":
            return False

        suma = 0
        multiplicador = 2

        for numero in reversed(cuerpo):
            suma += int(numero) * multiplicador
            multiplicador += 1
            if multiplicador > 7:
                multiplicador = 2

        resto = 11 - (suma % 11)

        if resto == 11:
            esperado = "0"
        elif resto == 10:
            esperado = "K"
        else:
            esperado = str(resto)

        return digito == esperado

    @classmethod
    def leer_rut(cls, mensaje: str) -> str:
        """Solicita un RUT válido y lo retorna con formato normalizado."""
        while True:
            rut = input(mensaje).strip().upper()
            if cls.validar_rut(rut):
                limpio = cls.normalizar_rut(rut)
                return f"{limpio[:-1]}-{limpio[-1]}"
            print(
                "RUT inválido. Revise el número y el dígito verificador."
            )


class Consola:
    """
    Interfaz principal del sistema.

    Mantiene el flujo de interacción separado de la lógica de negocio, lo que
    mejora usabilidad, mantenibilidad y claridad del software.
    """

    def __init__(self, servicio: FacturaService) -> None:
        self.servicio = servicio

    def ejecutar(self) -> None:
        """Muestra el menú principal hasta que el usuario decida salir."""
        while True:
            self._mostrar_menu()
            opcion = input("Seleccione una opción: ").strip()

            if opcion == "1":
                self._registrar_factura()
            elif opcion == "2":
                self._exportar_facturas()
            elif opcion == "3":
                print("\nSistema finalizado correctamente.")
                break
            else:
                print(
                    "\nOpción inválida. Seleccione 1, 2 o 3."
                )

    @staticmethod
    def _mostrar_menu() -> None:
        """Presenta el menú principal de forma simple y legible."""
        print("\n" + "=" * 58)
        print(" SISTEMA DE FACTURACIÓN - EVALUACIÓN FINAL ".center(58, "="))
        print("=" * 58)
        print("1. Registrar nueva factura")
        print("2. Exportar facturas a Excel por rango de fechas")
        print("3. Salir")
        print("=" * 58)

    def _registrar_factura(self) -> None:
        """Solicita los datos necesarios y registra una factura completa."""
        print("\n--- REGISTRO DE NUEVA FACTURA ---")

        try:
            numero = Validador.leer_entero(
                "Número de factura: ",
                minimo=1,
            )

            if self.servicio.db.existe_factura(numero):
                print(
                    f"\nLa factura N.º {numero} ya existe. "
                    "No se realizó ningún cambio."
                )
                return

            cliente = Validador.leer_texto(
                "Nombre del cliente: ",
                minimo=2,
            )
            rut = Validador.leer_rut("RUT del cliente: ")
            fecha = Validador.leer_fecha(
                "Fecha de emisión (AAAA-MM-DD): "
            )
            forma_pago = self._leer_forma_pago()

            factura = Factura(
                numero_factura=numero,
                nombre_cliente=cliente,
                rut_cliente=rut,
                fecha_emision=fecha,
                forma_pago=forma_pago,
            )

            self._cargar_detalles(factura)
            self._mostrar_resumen(factura)

            confirmacion = input(
                "\n¿Confirma el registro de esta factura? (S/N): "
            ).strip().upper()

            if confirmacion != "S":
                print("Registro cancelado. No se guardaron datos.")
                return

            self.servicio.registrar_factura(factura)
            print(
                f"\nFactura N.º {numero} registrada correctamente."
            )

        except FacturaError as exc:
            print(f"\nNo fue posible completar el registro: {exc}")
        except KeyboardInterrupt:
            print("\nOperación cancelada por el usuario.")

    @staticmethod
    def _leer_forma_pago() -> int:
        """Solicita una forma de pago válida según el catálogo definido."""
        print("\nFormas de pago disponibles:")
        for codigo, descripcion in FORMAS_PAGO.items():
            print(f"{codigo}. {descripcion}")

        while True:
            opcion = Validador.leer_entero(
                "Seleccione forma de pago: ",
                minimo=1,
            )
            if opcion in FORMAS_PAGO:
                return opcion
            print(
                "Opción inválida. Seleccione una forma de pago disponible."
            )

    @staticmethod
    def _cargar_detalles(factura: Factura) -> None:
        """Solicita uno o más productos y los agrega a la factura."""
        print("\n--- DETALLE DE PRODUCTOS ---")

        while True:
            producto = Validador.leer_texto(
                "Nombre del producto: ",
                minimo=2,
            )
            cantidad = Validador.leer_entero(
                "Cantidad: ",
                minimo=1,
            )
            precio = Validador.leer_entero(
                "Precio unitario: $",
                minimo=0,
            )

            detalle = DetalleFactura(
                nombre_producto=producto,
                cantidad=cantidad,
                precio_unitario=precio,
            )
            factura.agregar_detalle(detalle)

            print(
                f"Producto agregado. Total del ítem: "
                f"${detalle.total_item:,.0f}"
            )

            continuar = input(
                "¿Desea agregar otro producto? (S/N): "
            ).strip().upper()

            if continuar != "S":
                break

    @staticmethod
    def _mostrar_resumen(factura: Factura) -> None:
        """Muestra al usuario la información antes de confirmar el registro."""
        print("\n--- RESUMEN DE FACTURA ---")
        print(f"N.º factura : {factura.numero_factura}")
        print(f"Cliente     : {factura.nombre_cliente}")
        print(f"RUT         : {factura.rut_cliente}")
        print(f"Fecha       : {factura.fecha_emision}")
        print(
            f"Forma pago  : "
            f"{FORMAS_PAGO.get(factura.forma_pago, factura.forma_pago)}"
        )
        print(f"Productos   : {len(factura.detalles)}")
        print(f"Total bruto : ${factura.total_bruto:,.0f}")
        print(f"IVA 19 %    : ${factura.iva:,.0f}")
        print(f"Total compra: ${factura.total_compra:,.0f}")

    def _exportar_facturas(self) -> None:
        """Solicita un rango de fechas y genera el reporte XLSX."""
        print("\n--- EXPORTACIÓN A EXCEL ---")

        try:
            fecha_desde = Validador.leer_fecha(
                "Fecha inicial (AAAA-MM-DD): "
            )
            fecha_hasta = Validador.leer_fecha(
                "Fecha final   (AAAA-MM-DD): "
            )

            ruta = self.servicio.exportar_facturas_excel(
                fecha_desde,
                fecha_hasta,
            )

            if ruta is None:
                print(
                    "\nNo existen facturas dentro del rango indicado."
                )
                return

            print(
                "\nExportación completada correctamente."
                f"\nArchivo generado: {ruta.resolve()}"
            )

        except DatosInvalidosError as exc:
            print(f"\nNo fue posible exportar: {exc}")
        except FacturaError as exc:
            print(f"\nError durante la exportación: {exc}")
        except KeyboardInterrupt:
            print("\nOperación cancelada por el usuario.")


def main() -> None:
    """
    Punto de entrada del sistema.

    Inicializa la capa de datos, la lógica de negocio y la interfaz de
    consola. Si la base de datos no existe, se crea automáticamente.
    """
    try:
        db = DatabaseManager()
        servicio = FacturaService(db)
        consola = Consola(servicio)
        consola.ejecutar()
    except FacturaError as exc:
        print(
            "\nNo fue posible iniciar el sistema."
            f"\nDetalle técnico: {exc}"
        )
    except KeyboardInterrupt:
        print("\n\nPrograma finalizado por el usuario.")


if __name__ == "__main__":
    main()
