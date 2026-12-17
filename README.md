# Las arepas de Juanchis — Sistema de pedidos

Página de pedidos gratuita (GitHub Pages) que:

1. Envía el pedido al WhatsApp **300 556 0479** con el mensaje ya armado.
2. Guarda cada pedido en una **Google Sheet** (pestañas: Tablero, Pedidos, Resumen semanal, Gastos, Parámetros).
3. Te envía un correo por cada pedido nuevo (opcional).

Costo: **$0**. No necesita servidor ni hosting pago.

```
Cliente → index.html (GitHub Pages) ─┬─> WhatsApp (mensaje con el pedido)
                                     └─> Apps Script /exec ─> Google Sheet (+ correo)
```

## Archivos

| Archivo | Qué es |
|---|---|
| `index.html` | La página de pedidos. Precios, número y URL de la hoja se cambian en el bloque `CONFIG`. |
| `apps-script/Codigo.gs` | El código que recibe los pedidos y arma la hoja de control. |
| `apps-script/appsscript.json` | Configuración del proyecto de Apps Script (zona horaria Bogotá). |
| `img/arepas.png` | Imagen para la vista previa cuando compartes el enlace. |

## 1. Google Sheet + Apps Script (una sola vez, ~10 min)

1. Abre **https://sheets.new** con tu cuenta de Google (se crea una hoja en blanco). *(Ya hecho: la hoja y el proyecto "Pedidos Las arepas de Juanchis" están creados y conectados.)*
2. Menú **Extensiones → Apps Script**.
3. Borra lo que hay en `Código.gs` y pega todo el contenido de `apps-script/Codigo.gs`. Guarda (icono de disquete).
4. ⚙️ **Configuración del proyecto** → Zona horaria: **(GMT-05:00) Bogotá**.
5. Arriba, en el selector de funciones, elige **`configurar`** → **Ejecutar**.
   - Google pide permisos: **Revisar permisos → tu cuenta → Configuración avanzada → Ir a (proyecto) → Permitir**. Es normal: el script es tuyo.
   - Vuelve a la hoja: ya tiene las 5 pestañas.
6. **Implementar → Nueva implementación** → tipo **Aplicación web**:
   - Descripción: `pedidos`
   - Ejecutar como: **Yo**
   - Quién tiene acceso: **Cualquier persona**
   - **Implementar** → copia la **URL de la aplicación web** (termina en `/exec`).
7. Pega esa URL en `index.html`, en `sheetsUrl: ""`, y sube el cambio a GitHub.
8. En la pestaña **Parámetros**, llena las celdas amarillas: **costo por bowl** y **costo por chorizo**. Sin eso, la ganancia sale igual a la venta.

> Si cambias el código de Apps Script más adelante: **Implementar → Gestionar implementaciones → ✏️ → Versión: Nueva → Implementar**. La URL no cambia.

## 2. GitHub Pages

Repositorio → **Settings → Pages** → Source: **Deploy from a branch** → `main` / `(root)` → **Save**.
En 1–2 minutos queda en: **https://89lms03-bit.github.io/arepas-juanchis/**

## 3. Cómo se usa la hoja

- **Pedidos**: cada pedido entra con estado **Nuevo**. Cuando lo confirmes por WhatsApp, cámbialo a **Confirmado**; el viernes, a **Entregado**. Marca la casilla **Pagado** cuando te paguen. **Cancelado** lo saca de todos los totales.
- El **ID** (ej. `J1211-4K7Q`) aparece en el mensaje de WhatsApp y en la hoja, para cruzarlos.
- **Tablero**: ventas, costos, ganancia neta, margen, lo que falta por cobrar y cuántas arepas y chorizos preparar para el próximo viernes.
- **Resumen semanal**: lo mismo, agrupado por viernes de entrega.
- **Gastos**: anota aquí lo que no está en el costo por unidad (publicidad, ollas, transporte, etc.).
- Los precios y costos se toman de **Parámetros** en el momento del pedido. Si los cambias, los pedidos viejos conservan sus valores.
- Pedidos que hagas tú a mano (por llamada, en persona): agrégalos como fila nueva en **Pedidos** o, más fácil, mételos tú mismo por la página.

## Horario que maneja la página

- Abierto: **lunes 00:00 a jueves 12:00** (hora Colombia) → entrega el viernes de esa semana.
- Fuera de ese horario el cliente igual puede pedir; queda para el siguiente viernes y la hoja lo marca en **Fuera de horario**.

## Módulo de Sandra (pedidos directos)

Página: **https://89lms03-bit.github.io/arepas-juanchis/sandra/** (no aparece en buscadores).

- Pide un **PIN** la primera vez (se guarda en ese celular). El PIN vive en *Apps Script → Configuración del proyecto → Propiedades de script → `PIN_SANDRA`*; ahí se cambia.
- **Dictado por voz**: toca el micrófono y di el pedido, p. ej. *"Sandra Casallas, dos bowls y un chorizo, Compensar, paga con Nequi, celular 320 561 2270"*. La página llena el formulario; se revisa y se toca **Guardar**.
- También se puede llenar a mano, elegir el viernes, marcar *Ya pagó* y poner domicilio cobrado/pagado.
- Los pedidos entran a la hoja con estado **Confirmado** y origen **Sandra**, sin abrir WhatsApp ni enviar correo.
- Pestaña **Pedidos del viernes**: bowls, arepas y chorizos a preparar y la lista de pedidos.
- Para instalarla como app: en el celular, menú del navegador → **Agregar a pantalla de inicio**.

## Contabilidad

- **Compras**: arepas (cantidad = número de arepas), paquete de bowls (cantidad = bowls del paquete, ej. 50), chorizos, domicilio de insumos (lo que pagas para que te traigan las arepas).
- **Pedidos → V / W**: domicilio cobrado al cliente / lo que pagaste por llevarlo.
- **Parámetros**: costo por arepa ($1.000) y costo por chorizo; el costo del bowl se calcula solo con el último paquete de bowls.

## App instalable para clientes

- La página de pedidos es una **app instalable** (PWA): ícono "Juanchis" en la pantalla de inicio, abre sin barra del navegador y carga aunque la señal esté mala.
  - Android (Chrome): aparece el aviso **Instalar la app de Juanchis**.
  - iPhone (Safari): Compartir → **Agregar a inicio**.
- **Memoria del cliente** (solo en su celular): después del primer pedido saluda por el nombre, deja listos sus datos y ofrece **Repetir mi último pedido**. Botón "No soy yo" para borrarlos.
- Archivos: `manifest.json`, `sw.js`, `img/icono-*.png`.
