# Control diario de proteína — Tasty Poke Mataró

App: https://francohack1.github.io/Inventario-Tasty-Poke-Mataro/proteina/

- `index.html`: la app (apertura, producción, merma, cierre y resumen).
- `Codigo.gs`: script de Google. Guarda en la hoja, lee Ágora y envía el reporte los lunes.

**Productos:** se agregan y se quitan en Configuración, dentro de la app. Quedan en la pestaña `Productos` de la hoja; lo quitado deja de figurar desde ese día y conserva su historial.

**Envases:** se pesa sin hacer tare y la app resta el envase en todos los procesos. Se cambian en Configuración y quedan en la pestaña `Recipientes` (los de partida están en `ENVASES`, en `index.html`). Un producto puede llevar varios pesos, cada uno con su envase: se guardan como registros separados y se suman.

**Varios dispositivos:** se puede pesar a la vez. Cada uno ve lo de los demás en unos 30 segundos.

**Al cambiar `Codigo.gs`:** pegarlo en el script de Google sin borrar los valores de `AJUSTES` y publicar en Implementar > Gestionar implementaciones > Editar > Nueva versión (así se mantiene la URL). Hacerlo antes de subir `index.html`.

**Horario:** las ventas del día anterior se leen antes de las 8:00 y otra vez a las 11:00. Si cambia el horario o las pestañas en `Codigo.gs`, hay que ejecutar `instalar` una vez.

**Correcciones:** al corregir un pesaje, el valor anterior queda en la pestaña `Correcciones` y sale en el reporte semanal.

**Aviso diario:** apagado de entrada; se activa en los ajustes de la app. Entre las 11:00 y las 12:00, un correo solo si ayer faltó un pesaje o la diferencia fue alta.

**Cálculo:** consumo real = apertura + producción − merma − cierre. Diferencia = ventas − consumo real (negativa = falta producto).

**No subir nunca a este repositorio** la clave de Ágora: va solo en el script de Google.
La URL del script se pone en `SERVIDOR`, dentro de `index.html`.
