# Consultas financieras

## Instalación

1. Conectar con la configuración de la instalación y verificar `SELECT DB_NAME()`. El resultado debe ser `BDSISGestion`.
2. Antes de actualizar, guardar fuera del repositorio la definición y los permisos de cualquier objeto con los nombres `dbo.v_Cheques_EstadoActual`, `dbo.sp_Cheques_Consultar`, `dbo.sp_Cheques_Historial` y `dbo.sp_Bancos_Extracto`. Inventariar también los índices de `dbo.Cheq_Mov` y registrar si `IX_Cheq_Mov_Ultimo` ya existe.
3. Ejecutar [08_Cheques_Consultas.sql](08_Cheques_Consultas.sql), [10_Cheques_Acreditacion.sql](10_Cheques_Acreditacion.sql), [11_Gastos_Bancarios.sql](11_Gastos_Bancarios.sql) y [09_Bancos_Extracto.sql](09_Bancos_Extracto.sql), en ese orden. En `sqlcmd`, usar `-b -f 65001` y la autenticación de la instalación. Los scripts requieren SQL Server 2016 SP1 o posterior por `CREATE OR ALTER`.
4. Con el usuario normal de la aplicación, verificar permiso de ejecución sobre los procedimientos y de lectura sobre `Cheq_Estados`, el maestro de bancos y cuentas, y sobre los comprobantes de `Ctacte` y `altas_de_datos`. Mantener los permisos del sistema y aplicar solo los permisos faltantes según el rol instalado.
5. Distribuir el ejecutable VB6 después de instalar los objetos SQL. Conservar el INI de la instalación.

## Registro e historial de cheques

- `v_Cheques_EstadoActual` devuelve un registro por cheque. El mayor `Cheq_Mov.Id` determina el último movimiento independientemente de su fecha. La vista distingue la ausencia de movimientos de un estado desconocido.
- `sp_Cheques_Consultar` filtra por `flato` y admite fechas inclusivas por día, patrones de texto, tipo y estado. El estado `-1` selecciona cheques sin historial. La consulta desde VB6 permite filtrar cliente por nombre o patrón SQL, por ejemplo `%AGRONIX%`. El procedimiento también admite límites por fecha de ingreso.
- El Registro suma físicos, ECHEQ y el total de la consulta. Para disponibilidad exige el último estado 1 y usa `Utilizado` y `Rechazado` como control de coherencia con las pantallas que todavía los mantienen. Las discrepancias se muestran en la consulta general. El selector de terceros aplica la misma verificación.
- `sp_Cheques_Historial` recibe el ID interno del cheque y su `flato`. Ordena por ID y solo identifica un ingreso por recibo cuando el movimiento coincide con el recibo de origen y se confirma su tipo y circuito en `Ctacte`. La ficha de comprobante se abre por clave y es de solo lectura.
- El identificador `ChequexreciProv.Idcheque` existe y lo escribe la orden de pago. Esta relación prueba el vínculo con el cheque, pero no identifica por sí sola el comprobante de un movimiento histórico particular. Por eso se eliminó del listado la unión anterior por banco y número de cheque.

## Extracto bancario

- `sp_Bancos_Extracto` devuelve un registro resumen y luego los movimientos del período. Calcula el saldo desde el primer movimiento registrado de la cuenta, ordenando por `FechaOperacion, id`. El filtro visual de ingresos o egresos se aplica después de calcular saldos y totales.
- `flato = 1` identifica operaciones informales. El extracto conserva esta separación. Para un movimiento con `flato` nulo solo deriva el valor de un recibo u orden de pago identificados por tipo y por clave. Los movimientos de la cuenta que siguen sin imputación, fecha o código clasificable se informan como inconsistencias y dejan indeterminado el saldo afectado.
- `RC`, el efectivo de `DE` y las acreditaciones `AC` se clasifican como ingresos. `Ex`, `G` y `OP` son egresos. Los recibos mixtos aportan exclusivamente los importes de la fila bancaria. El importe en cheques de un depósito queda fuera del saldo acreditado hasta confirmarse en una operación `AC`. El saldo proyectado suma los pendientes al cierre y se identifica como estimación.
- La cuenta y el banco se seleccionan por sus claves. No se identificó un campo de saldo de apertura ni de moneda en el maestro de cuentas consultado. El saldo informado parte de los movimientos registrados, incluidos los de períodos anteriores. Si una instalación maneja una apertura externa, debe definirse cómo integrarla antes de usar el saldo como conciliación.

## Pruebas

Las consultas SQL se probaron en la base de desarrollo con una transacción revertida al terminar. La muestra inicial arrojó 3 físicos por 9,00 y 5 ECHEQ por 49,00. La cartera registró 3 cheques por 43,00 y quedaron visibles 5 sin historial. Para el banco 21 y la cuenta 2, los dos recibos del 24/11/2026 aportaron 30,00 cada uno. El 25/11/2026 el saldo anterior y final fue 60,00 sin movimientos de ese día. La consulta informal de la misma cuenta y fecha devolvió cero ingresos.

La prueba ADO con SQLOLEDB confirmó los parámetros tipados y los dos conjuntos de resultados del extracto. La compilación completa con VB6 en una copia temporal agotó el tiempo de espera. Quedan pendientes la compilación y las pruebas visuales de los formularios.

| Área | Prueba de aceptación en una base de pruebas | Resultado esperado |
|---|---|---|
| Registro | Todos, Tercero, ECHEQ, cartera, depositado, acreditado, endosado, rechazado, sin movimiento, carga inicial | El cheque aparece una sola vez. La suma de la grilla coincide con los importes de cada grupo. La carga inicial sin recibo tiene su propia descripción. |
| Registro | Combinar cliente, tipo, fechas, importe con coma decimal y circuito. Probar consulta sin filas | Solo aparecen coincidencias. La fecha hasta incluye el día completo y los totales de una consulta vacía son cero. |
| Registro | Último movimiento en cartera con marca de utilizado o rechazado | La consulta general señala la inconsistencia. El filtro de disponibles y el total de cartera lo excluyen. |
| Historial | Un movimiento, varios movimientos con fecha retroactiva, ningún movimiento y referencia desconocida | La secuencia sigue los IDs. La ficha se abre únicamente con un recibo verificable. |
| Extracto | Período vacío, saldo anterior cero y distinto de cero, dos operaciones a la misma hora y última operación a las 23:59 | Saldo anterior y final correctos. El orden por ID desempata y la fecha hasta es inclusiva. |
| Extracto | Recibo mixto, depósito en efectivo, cheque físico, ECHEQ, extracción, gasto, orden bancaria y cheque propio | Cada fila aporta su propio importe una sola vez. Los cheques depositados afectan el saldo al acreditarse. |
| Extracto | Ingresos, egresos, código desconocido, dos cuentas del mismo banco y circuitos formal e informal | El filtro visual conserva el saldo calculado. Las inconsistencias invalidan el saldo afectado. No se cruzan cuentas ni circuitos confirmados. |
| Circuito | Intentos concurrentes sobre un cheque, fallo y reintento, anulación y devolución de fondos | Pendiente de definir transiciones SQL y verificar el comportamiento de las escrituras existentes. |

## Acreditación de cheques

El filtro de estado del Registro separa Cartera y Depositado. En **Tesorería → Bancos → Acreditación de Cheques y ECHEQ**, seleccionar cuenta, consultar los pendientes y marcar las filas confirmadas por el banco. Pueden seleccionarse cheques de una misma boleta o de varias, siempre que correspondan a la misma cuenta y fecha efectiva.

Cada depósito nuevo de un cheque disponible registra el estado 2 con la clave de la fila bancaria `DE`. La acreditación vuelve a verificar ese estado bajo bloqueo y registra una fila `AC` por cheque, con su depósito de origen, referencia y observación opcionales, usuario y fecha de registración. Registra también el estado 3 en la misma transacción. El historial identifica la boleta para ambas transiciones.

Al instalar, el script 10 lista depósitos anteriores sin movimiento de estado 2. Conciliar manualmente esos depósitos con el banco antes de adoptar el saldo acreditado como saldo de referencia. No se crea historial retroactivo ni se supone que estaban acreditados.

## Gastos bancarios

1. Ingresar el comprobante desde Compras, elegir el proveedor banco y el concepto existente **Gasto bancario**. Usar **Extracto** para el comprobante administrativo excluido de IVA Compras y el tipo fiscal que corresponda cuando exista documentación con IVA. Se conserva la imputación contable disponible en Compras. El comprobante queda en cuenta corriente y puede seleccionarse en una OP.
2. En Órdenes de Pago, seleccionar los comprobantes y los importes a imputar. En el diálogo de pago bancario, marcar **Débito por comprobantes de gasto bancario** e indicar banco, cuenta, importe, fecha efectiva y, si corresponde, referencia y observación. El medio de pago queda restringido al débito para esa OP. Puede cancelarse parcialmente el saldo de uno o más comprobantes.
3. La OP registra un único movimiento `G` identificado por `EsDebitoGasto=1`, con la clave interna de la orden en `idop`. El extracto muestra el débito, la OP y la referencia. El importe de la acreditación de un cheque es independiente del importe de un gasto.

El vínculo entidad–proveedor es una selección del usuario en el circuito existente. No se equiparan códigos entre maestros. Los gastos anteriores guardados por la rutina legada en `BancosOperaciones` se conservan para revisión y conciliación.

En la prueba integrada, una boleta de $100 en efectivo y $38 en valores dejó $38 pendientes al cierre. Al acreditar un ECHEQ de $36 y un cheque físico de $2, los pendientes bajaron a cero. Una OP parcial por $11 sobre un comprobante de $18 produjo un egreso único por $11 y dejó $7 de saldo pendiente. Se revirtieron los datos y objetos de prueba.

Además se verificó una acreditación individual mediante ADO y que SQL rechazara el reintento con el error 51209, revirtiendo la transacción de prueba. Queda pendiente ejecutar la prueba de dos sesiones concurrentes.

## Decisiones pendientes

- El recibo registra estado 1. El depósito y la nueva acreditación registran estados 2 y 3. Queda por definir la trazabilidad del endoso y del rechazo, además del significado operativo de los estados `Rech_ND` y `Rech_RC`.
- Para una acreditación errónea, definir una reversión vinculada a la operación `AC` y un nuevo movimiento de retorno a depositado. Para un rechazo real posterior, definir una operación diferente que represente la salida efectiva. La modificación directa de depósitos vinculados y acreditaciones queda bloqueada.
- El saldo acreditado y los valores pendientes se calculan en el Extracto Bancario. El resumen de Caja conserva su registración previa de depósitos; queda pendiente integrar la acreditación en esa consulta si debe conciliar los mismos valores pendientes.
- Confirmar cómo distinguir ingreso, retorno a cartera, nota de débito, recupero parcial o total y reversión. Se propone guardar un tipo de operación junto a su identificador para los movimientos nuevos. El alta debería validar el último estado bajo bloqueo por cheque, grabar desembolso o depósito y movimiento dentro de una transacción, y tener una clave de idempotencia por operación y cheque.
- Para débitos bancarios registrados como gastos, definir cómo corregir imputaciones, cuenta y fecha y cómo registrar una devolución efectiva. Se bloquean modificaciones directas del débito o de sus imputaciones y la anulación de comprobantes vinculados. Las anulaciones de otros movimientos conservan su circuito previo.
- Para futura contabilización, conservar como claves de origen el tipo de operación, su ID, el ID de cheque y la cuenta bancaria. Configurar las cuentas de valores a depositar y valores al cobro por empresa y tipo de cheque. La configuración puede usar la misma cuenta para físicos y ECHEQ. Validar el devengamiento y la reversión con el contador antes de generar asientos.

## Reversión

1. Volver a la versión anterior del ejecutable.
2. Conectarse a `BDSISGestion`. Restaurar las definiciones previas de los objetos que ya existían, en particular la vista, con sus permisos. Quitar solamente los procedimientos de consulta que esta instalación creó por primera vez.
3. Si `IX_Cheq_Mov_Ultimo` fue creado por esta instalación y ningún otro componente lo necesita, quitarlo con `DROP INDEX IX_Cheq_Mov_Ultimo ON dbo.Cheq_Mov`. La reversión no requiere modificaciones de datos.
4. Antes de volver a una versión anterior a las acreditaciones y débitos, verificar si ya se registraron movimientos `AC` o débitos identificados. Si existen, preservar columnas y datos y definir previamente cómo conciliará esos movimientos el ejecutable anterior. Quitar procedimientos y disparadores nuevos solo como parte de una reversión coordinada del esquema.
