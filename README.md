# Inventario — app para Android

App web instalable (PWA): se instala desde Chrome como una app normal, funciona sin internet y guarda todo en el teléfono.

## Qué hace
- **Escanear** códigos de barras y QR con la cámara (o con un lector Bluetooth en modo teclado).
- **Hablar**: dicta «jabón zote 12», «código 7501055 cantidad 5», «entrada leche 24, salida aceite 3». Comandos: «modo entrada», «deshacer», «detener».
- **Excel base**: importa tu archivo (detecta solas las columnas Código, Descripción, Costo, Unidad, Categoría, Existencia). Al exportar genera *tu mismo archivo* con los costos al día, 3 columnas nuevas por inventario (Conteo, Diferencia, Valor dif.), los productos nuevos al final y una hoja de detalle. Se genera solo al cerrar un inventario.
- **Inventarios anteriores**: cada inventario toma como existencia inicial el conteo del anterior. Puedes abrirlos, editarlos, reabrirlos y compararlos entre sí.
- **Cálculos**: Inicial + Entradas − Salidas = Teórico; Conteo − Teórico = Diferencia; Diferencia × Costo = faltante/sobrante en dinero; consumo real.
- **Productos sin contar**: elige tratarlos como 0 (faltante total), como iguales al teórico, o excluirlos; siempre ves cuánto valen.
- **Productos y costos**: agregar, editar, eliminar; costo general o solo para un inventario.
- **Enviar/recibir**: menú Compartir de Android (Bluetooth, Quick Share/Wi‑Fi directo, WhatsApp, correo, Drive, USB). Respaldo completo para pasar todo a otro teléfono y **sumar conteos** de varios teléfonos.

## Cómo ponerla en tu teléfono
La cámara y el micrófono solo funcionan si la app se abre desde una dirección `https://`. La forma gratuita:
1. Crea una cuenta en github.com y un repositorio nuevo (por ejemplo `inventario`).
2. Sube **todos** los archivos de esta carpeta (incluida la carpeta `vendor`).
3. En el repositorio: Settings › Pages › Branch: `main` / root › Save.
4. Abre en Chrome de Android `https://TU-USUARIO.github.io/inventario/` y toca **Instalar** (o menú ⋮ › Instalar app / Agregar a pantalla principal).

Cualquier hosting con https sirve (Netlify, Cloudflare Pages, Firebase Hosting…).

## Archivos
`index.html`, `styles.css`, `app.js` (la app) · `sw.js` (sin internet y recibir archivos compartidos) · `manifest.webmanifest`, íconos · `vendor/` (SheetJS para Excel y ZXing para códigos) · `ejemplo/` (Excel base de prueba).
