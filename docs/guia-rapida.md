# Guia rapida (cliente)

## 1. Descargar el paquete
- Repositorio: `https://github.com/kizenproducciones/CLIENTE-snipeIT`
- Descargar ZIP (Code > Download ZIP) y descomprimir la carpeta completa en el equipo.

## 2. Si hay credenciales cifradas
- Si existe `credenciales\credenciales.enc`, ejecutar `aGITHUBcliente.bat descomprimir` e ingresar la clave entregada por el administrador.
- Se extraen `snipe_token.txt` y/o `snipe_url.txt` en `credenciales\`.
- Si no existe `credenciales.enc`, saltar este paso.

## 3. Subir el inventario del equipo a Snipe-IT
1. Ejecutar `11-inventarioSnipeit.bat`.
2. Si no hay token en `credenciales\snipe_token.txt`, pegar el token API cuando lo pida (o Enter vacio para solo generar el reporte local).
3. Al terminar, el activo queda creado o actualizado en Snipe-IT y los reportes locales en `reportes_inventario\`.

## Acceso a Snipe-IT
1. Abrir `accesos/SnipeIT-Servidor.url` para entrar a Snipe-IT.
2. Si se usa QR/dashboard, abrir `accesos/GeoQRDashboard.url`.

## Si no abre / falla la subida
- Verificar conexion a la red local.
- Verificar la URL configurada (`SNIPE_URL` en `11-inventarioSnipeit.bat` o `credenciales\snipe_url.txt`): actualmente `192.168.0.10` Ethernet / `192.168.119.100` Wi-Fi.
- Revisar el reporte en `reportes_inventario\` para ver el error.
- Avisar al administrador; no modificar nada en el servidor.

## Importante
- Este equipo usa el servicio central; no instala Snipe-IT localmente.
- No guardar tokens en archivos del paquete (salvo los que se descifren en `credenciales\`).
