# Reglas de negocio — Conciliación de facturas de flete

Resumen funcional del sistema (versión anonimizada). La "casa matriz" es la línea naviera
principal que emite las facturas de flete; la "agencia" es la representación local que las
cobra y rinde cuentas.

## 1. Ingesta y procesamiento

- **Fuente única de verdad:** el sistema se alimenta sólo de los `.xlsx` que envía la casa
  matriz. Los PDF son respaldo visual y se ignoran.
- **Procesamiento único:** una vez leído un XLSX, se mueve automáticamente a `02_Procesados`
  para evitar duplicados. El original no se borra ni se modifica.

## 2. Asignación de buques y trasbordos

- **Buques directos (flota local):** si los primeros 3 caracteres de la columna *Voyage*
  coinciden con un prefijo de la flota local, el viaje se preasigna automáticamente a ese buque.
- **Detección de trasbordos:** cualquier otro prefijo se marca como **"Trasbordo"**, deja el
  *Buque Final* en blanco y genera una alerta en el Dashboard.
- **Override manual:** el usuario puede reasignar el *Buque Final* de cualquier factura antes
  de la rendición (contempla roleos de carga).

## 3. Conciliación y disputas

- **Agrupación:** Facturas (FC) y Notas de Crédito (NC) se vinculan por número de **Shipment#**.
- **Trazabilidad continua:** las facturas anuladas/compensadas por una NC de igual valor no se
  eliminan; quedan con saldo cero para auditoría.
- **Mesa de disputas:** una factura "Con Inconveniente / A Corregir" se informa en la rendición
  actual pero no se cierra; queda retenida a la espera de una NC futura ("Suplementaria").
- **Provisiones (faltantes):** si la agencia cobró un Shipment que la matriz no facturó, se
  ingresa manualmente como línea pendiente a la espera de la factura real.

## 4. Motor de diferencia de cambio (ROE)

- Detecta automáticamente las facturas en EUR (lee la cadena final, ej. `EU 8.754,17`).
- Calcula el **ROE implícito** de la matriz dividiendo Total USD / Total EUR.
- Lo compara contra el **ROE Agencia** ingresado por el usuario e imprime el ajuste y la leyenda
  (**"A FAVOR MATRIZ"** o **"A FAVOR NUESTRO"**) en la liquidación del buque.

## 5. Ciclo de vida y rendición

- **Cierre de viaje:** al emitir la rendición, exporta un Excel con formato de presentación.
- **Purga:** las facturas "Normales" del viaje se mueven a "Historial" y salen del entorno activo.
- **Late Arrivals:** si entra un XLSX de un buque ya "Cerrado", se ingresa pero dispara una
  alerta crítica en el Dashboard para tratamiento manual.
