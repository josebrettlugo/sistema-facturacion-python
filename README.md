# Evaluación Final – Programación Aplicada

## Estudiante

**Nombre:** José Brett  
**Asignatura:** Programación Aplicada  
**Tipo de evaluación:** Examen Transversal / Evaluación Final

---

## 1. Descripción del proyecto

Este proyecto implementa un **sistema de facturación en Python** que permite registrar facturas con su cabecera y detalles, almacenar la información en una base de datos **SQLite** y exportar facturas a un archivo **Excel (.xlsx)** filtrando por un rango de fechas de emisión.

La solución fue estructurada con separación de responsabilidades para favorecer la legibilidad, mantenibilidad y escalabilidad del software.

---

## 2. Requisitos funcionales implementados

### REQ01 – Base de datos y tablas

El sistema crea automáticamente la base de datos:

`evaluacion_final.db`

La base contiene las siguientes tablas:

### Tabla `CabeceraFactura`

| Campo | Tipo | Restricción |
|---|---|---|
| numeroFactura | INTEGER | PRIMARY KEY |
| nombreCliente | VARCHAR(100) | NOT NULL |
| rutCliente | VARCHAR(20) | NOT NULL |
| fechaEmision | DATE | NOT NULL |
| formaPago | INTEGER | NOT NULL |
| iva | NUMERIC | NOT NULL |
| totalBruto | NUMERIC | NOT NULL |
| totalCompra | NUMERIC | NOT NULL |

### Tabla `DetalleFactura`

| Campo | Tipo | Restricción |
|---|---|---|
| idDetalle | INTEGER | PRIMARY KEY AUTOINCREMENT |
| numeroFactura | INTEGER | FOREIGN KEY |
| nombreProducto | TEXT | NOT NULL |
| cantidad | INTEGER | Mayor que 0 |
| precioUnitario | INTEGER | Mayor o igual a 0 |
| totalItem | INTEGER | Mayor o igual a 0 |

`DetalleFactura.numeroFactura` se relaciona con `CabeceraFactura.numeroFactura`.

Además, se habilita la integridad referencial mediante:

```sql
PRAGMA foreign_keys = ON
```

---

## 3. REQ02 – Clase `Factura`

La clase `Factura` contiene los datos solicitados para la cabecera:

- Número de factura.
- Nombre del cliente.
- RUT del cliente.
- Fecha de emisión.
- Forma de pago.
- IVA.
- Total bruto.
- Total de compra.

También mantiene una colección de objetos `DetalleFactura`.

---

## 4. REQ03 – Registro de cabecera y detalles

El sistema permite registrar:

1. La cabecera de la factura.
2. Uno o más detalles de productos.

La operación se ejecuta dentro de una **transacción SQLite**.

Si ocurre un error al guardar la cabecera o algún detalle, se ejecuta `rollback`, evitando que la base de datos quede con una factura almacenada parcialmente.

---

## 5. REQ04 – Menú del sistema

El menú principal contiene las tres opciones solicitadas:

1. **Registrar nueva factura**
2. **Exportar facturas a Excel por rango de fechas**
3. **Salir**

La interfaz incluye mensajes claros, validaciones y confirmaciones para reducir errores durante la interacción.

---

## 6. Estructura lógica de la solución

La solución se mantiene en un único fichero Python, respetando el formato de entrega solicitado, pero internamente aplica separación de responsabilidades.

### `DetalleFactura`

Representa una línea de detalle de una factura.

Calcula automáticamente:

`totalItem = cantidad × precioUnitario`

### `Factura`

Representa la cabecera y los productos de una factura.

Responsabilidades principales:

- Mantener los datos de la factura.
- Agregar detalles.
- Calcular automáticamente sus totales.

### `DatabaseManager`

Centraliza la interacción con SQLite.

Responsabilidades:

- Crear la base de datos y las tablas.
- Habilitar claves foráneas.
- Verificar facturas duplicadas.
- Guardar cabecera y detalles.
- Consultar facturas por rango de fechas.

### `FacturaService`

Representa la capa de lógica de negocio.

Responsabilidades:

- Validar reglas antes de guardar.
- Registrar facturas.
- Consultar información.
- Generar reportes Excel.

### `Validador`

Contiene validaciones reutilizables para:

- Números enteros.
- Fechas.
- Textos.
- RUT chileno.
- Valores numéricos.

### `Consola`

Gestiona la interfaz con el usuario.

Esta clase separa la interacción por consola de la lógica de negocio y de la persistencia.

---

## 7. Cálculo de los totales

Debido a que el enunciado entrega los campos `iva`, `totalBruto` y `totalCompra`, pero no especifica una fórmula concreta, el proyecto documenta y utiliza el siguiente criterio:

```text
totalBruto = suma de todos los productos antes de IVA
iva = totalBruto × 19 %
totalCompra = totalBruto + iva
```

El porcentaje utilizado se encuentra definido como una constante:

```python
IVA_PORCENTAJE = Decimal("0.19")
```

De esta forma, la regla puede modificarse fácilmente si cambian los requerimientos de la organización.

---

## 8. Validaciones implementadas

El sistema controla, entre otros casos:

- Número de factura mayor que cero.
- Factura duplicada.
- Nombre de cliente vacío.
- RUT chileno y dígito verificador.
- Fecha inexistente o con formato incorrecto.
- Forma de pago fuera del catálogo.
- Cantidades menores o iguales a cero.
- Precios negativos.
- Facturas sin productos.
- Fecha inicial posterior a la fecha final.
- Rango sin facturas disponibles.
- Errores de base de datos.
- Errores al guardar el archivo Excel.

---

## 9. Manejo de errores

Se utilizan excepciones específicas del dominio:

- `FacturaError`
- `RegistroDuplicadoError`
- `DatosInvalidosError`

También se capturan errores de SQLite y del sistema de archivos.

La inserción de una factura utiliza una transacción para mantener la consistencia de los datos.

---

## 10. Generación del archivo Excel

La exportación utiliza la biblioteca:

`openpyxl`

El archivo incluye:

- Número de factura.
- Datos del cliente.
- Fecha de emisión.
- Forma de pago.
- Totales.
- Datos de cada producto.

Adicionalmente incorpora:

- Encabezados destacados.
- Auto filtro.
- Primera fila inmovilizada.
- Formato de moneda.
- Ajuste del ancho de columnas.
- Nombre de archivo con rango de fechas y fecha/hora de generación.

Ejemplo:

```text
facturas_2026-09-01_a_2026-09-30_20260911_194500.xlsx
```

---

## 11. Requisitos técnicos

- Python 3.10 o superior.
- SQLite, incluido con Python.
- `openpyxl`.

Instalar la dependencia externa con:

```bash
pip install openpyxl
```

---

## 12. Ejecución

Desde una terminal ubicada en la carpeta del proyecto:

```bash
python facturacion.py
```

En algunos equipos Windows puede utilizarse:

```bash
py facturacion.py
```

---

## 13. Flujo recomendado de prueba

1. Ejecutar el programa.
2. Seleccionar `1. Registrar nueva factura`.
3. Ingresar los datos de la cabecera.
4. Agregar uno o más productos.
5. Revisar el resumen.
6. Confirmar el registro.
7. Registrar una segunda factura con otra fecha.
8. Seleccionar `2. Exportar facturas`.
9. Informar un rango que incluya ambas facturas.
10. Verificar el archivo `.xlsx` generado.

---

## 14. Archivos generados

Durante la ejecución pueden generarse:

```text
evaluacion_final.db
facturas_AAAA-MM-DD_a_AAAA-MM-DD_AAAAMMDD_HHMMSS.xlsx
```

Estos archivos se crean automáticamente.

---

## 15. Buenas prácticas aplicadas

El código incorpora:

- Convenciones PEP 8.
- Nombres semánticos.
- Clases con responsabilidades definidas.
- Métodos pequeños y reutilizables.
- Docstrings.
- Type hints.
- Constantes.
- Consultas SQL parametrizadas.
- Manejo de excepciones.
- Transacciones.
- Integridad referencial.
- Validación de datos.
- Separación entre datos, lógica de negocio e interfaz.
- Punto de entrada mediante:

```python
if __name__ == "__main__":
    main()
```

---

## 16. Consideraciones de mantenibilidad

La solución fue organizada para que las reglas puedan cambiar sin reescribir todo el sistema.

Por ejemplo:

- Las formas de pago se mantienen en `FORMAS_PAGO`.
- El porcentaje de IVA se encuentra en `IVA_PORCENTAJE`.
- La persistencia está centralizada en `DatabaseManager`.
- La exportación está encapsulada en `FacturaService`.
- Las validaciones están concentradas en `Validador`.

Esto facilita el mantenimiento y la ampliación futura del sistema.

---
**Autor:** José Brett Lugo · Instituto Profesional San Sebastián
