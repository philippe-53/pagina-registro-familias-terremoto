# Despliegue con Docker

## Requisitos

- Docker Engine y Docker Compose.
- Un dominio propio con un registro DNS `A` que apunte a la IP pública del servidor. Si se configura un registro `AAAA`, también debe apuntar correctamente.
- Los puertos TCP 80 y 443 accesibles desde Internet para que Caddy emita y renueve el certificado HTTPS.

## Configuración

1. Copie `.env.example` a `.env` y configure el dominio real, el usuario y una contraseña aleatoria larga. No comparta ni suba `.env` al repositorio.

   En PowerShell puede generar una contraseña con:

   ```powershell
   python -c "import secrets; print(secrets.token_urlsafe(32))"
   ```

2. Para conservar el censo que ya existe, detenga el servidor local con `Ctrl+C` antes de copiar sus archivos. En PowerShell:

   ```powershell
   New-Item -ItemType Directory -Force data
   Copy-Item .\familias_afectadas.db .\data\familias_afectadas.db
   Copy-Item .\uploads .\data\uploads -Recurse -Force
   ```

   Si empieza con un censo vacío, cree la carpeta `data` antes de iniciar Compose. En Linux, el usuario del contenedor necesita permiso de escritura:

   ```sh
   mkdir -p data
   sudo chown -R 10001:10001 data
   ```

   En Windows, cree la carpeta con `New-Item -ItemType Directory -Force data`. Si migró datos en Linux, aplique `chown` después de copiarlos.

3. Construya y arranque el servicio:

   ```sh
   docker compose up --build -d
   ```

4. Abra `https://<su-dominio>` e inicie sesión con el usuario y contraseña configurados. HTTP redirige a HTTPS automáticamente.

## Administración

```sh
docker compose logs -f
docker compose ps
docker compose down
```

La base de datos y las fotografías se guardan en `data/`, fuera del contenedor. Respalde esa carpeta de forma periódica y mantenga `.env` protegido. Para usar una versión nueva, ejecute `docker compose up --build -d`.

Si todavía no tiene dominio público o no puede abrir los puertos 80 y 443, Caddy no podrá emitir el certificado; no exponga el puerto 8000 directamente a Internet.