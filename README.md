# Cliente Snipe / CTRact (recolector de inventario)

Paquete para copiar a cada equipo Windows cliente. **No instala Snipe-IT, PHP, Apache, MariaDB ni Python**: solo recolecta el inventario del equipo y, si se entrega un token API, lo crea/actualiza en el Snipe-IT central.

Repositorio del cliente: `https://github.com/kizenproducciones/CLIENTE-snipeIT`

## Contenido
- `11-inventarioSnipeit.bat` : ejecutar este en el cliente (lanza el recolector y usa el token si esta disponible).
- `11-inventarioSnipeit.ps1` : script PowerShell del inventario (debe ir junto al .bat).
- `aGITHUBcliente.bat` : en el servidor sube esta carpeta completa a GitHub (cifrando `credenciales`); en el cliente, `aGITHUBcliente.bat descomprimir` extrae las credenciales cifradas.
- `credenciales-crypto.ps1` : cifrado/descifrado AES-256 + HMAC-SHA256 de la carpeta `credenciales` (requerido por el .bat anterior).
- `credenciales/` : `LEEME.txt`, credenciales en claro del servidor (NO se suben) y `credenciales.enc` (cifrado, SI se sube).
- `accesos/`, `config/`, `docs/`, `reportes_inventario/`, `.gitignore`, `README-CLIENTE.md`.

## Flujo en el SERVIDOR (subir a GitHub)
1. Opcional: si quieres distribuir credenciales, crea en `credenciales\`:
   - `snipe_token.txt` : token API de Snipe-IT (una linea).
   - `snipe_url.txt` : URL del servidor (ej. `http://192.168.0.10`).
   Los archivos en claro quedan excluidos de Git y no se copian al repositorio.
2. Ejecuta `aGITHUBcliente.bat` y escribe una clave **fuerte** (minimo 12 caracteres, 3 tipos: minusculas/mayusculas/numeros/simbolos) cuando la pida.
   - Cifra `credenciales\` en `credenciales\credenciales.enc` (AES-256 + HMAC-SHA256, PBKDF2-SHA256 200000 iteraciones). La clave no se guarda.
   - Sincroniza la carpeta completa (sin `.env`, sin tokens en claro, sin reportes locales) y hace commit + push a `main`.
3. Si no hay credenciales en claro, sube el cliente sin credenciales (solo `credenciales\LEEME.txt`).

## Flujo en el CLIENTE (descargar y usar)
1. Descargar/clonar `https://github.com/kizenproducciones/CLIENTE-snipeIT` (boton **Code > Download ZIP** o `git clone`).
2. Si existe `credenciales\credenciales.enc`, ejecutar `aGITHUBcliente.bat descomprimir` e ingresar la clave.
   - Se extraen `snipe_token.txt` / `snipe_url.txt` en `credenciales\`.
3. Ejecutar `11-inventarioSnipeit.bat`.
   - Si `credenciales\snipe_token.txt` existe, se usa automaticamente (no pide token).
   - Si no existe, pide el token manualmente; Enter vacio = solo reporte local.
   - El token tambien se puede pasar como primer argumento (`11-inventarioSnipeit.bat TOKEN`) o por variable `SNIPE_TOKEN`.
4. Verificar la URL del servidor: por defecto `http://192.168.0.10`; el servidor tambien responde en `http://192.168.119.100` (Wi-Fi). Si usas `credenciales\snipe_url.txt`, ese valor tiene prioridad.
5. Reportes locales en `reportes_inventario\`.

## Que hace al subir el inventario
- Recolecta: hostname, serial, UUID, fabricante, modelo, SO/version/build, CPU, RAM, discos, IPs, MACs, usuario/dominio, ultimo arranque e instalacion del SO.
- Crea/actualiza el activo en Snipe-IT usando `asset_tag = hostname`.
- Crea fabricante/categoria (`Computador`)/modelo si no existen.
- **No borra ningun dato** en Snipe-IT.

## Seguridad
- Nunca se suben credenciales en claro: `.gitignore` excluye `credenciales/*` salvo `LEEME.txt` y `credenciales.enc`; ademas `aGITHUBcliente.bat` solo copia esos dos archivos y valida el staging antes de commitear.
- La clave de cifrado se pide por consola y no se almacena; si se pierde, no se pueden recuperar las credenciales cifradas.
- No incluir copias del servidor (`snipe-it-8.8.6`, `mariadb`, `php84`, `apache24`, `Python`, `APP-SQL`), backups, dumps ni `.env`.
- En el cliente, tras usar, se pueden borrar los archivos en claro de `credenciales\` si no se desean dejar alli.

## Requisitos del cliente
- Windows 10/11 con PowerShell 5.1+ (incluido por defecto).
- Conectividad de red al servidor Snipe-IT.
- Para subir desde el servidor: Git y acceso a GitHub (en este equipo ya configurado con `gh`/credential manager).
