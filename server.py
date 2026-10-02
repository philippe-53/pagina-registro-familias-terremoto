import base64
import binascii
import json
import hmac
import math
import os
import shutil
import socket
import sqlite3
import uuid
from email.parser import BytesParser
from email.policy import default
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from io import BytesIO
from pathlib import Path
from urllib.parse import unquote, urlsplit
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill


BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = Path(os.environ.get("DATA_DIR", str(BASE_DIR))).resolve()
DATABASE_PATH = DATA_DIR / "familias_afectadas.db"
UPLOAD_DIR = DATA_DIR / "uploads"
APP_USERNAME = os.environ.get("APP_USERNAME", "")
APP_PASSWORD = os.environ.get("APP_PASSWORD", "")
MAX_REQUEST_BYTES = 10 * 1024 * 1024
MAX_IMAGE_BYTES = 8 * 1024 * 1024
FIELD_LIMITS = {
    "numero_identificacion": 10,
    "nombre_completo": 200,
    "numero_telefono": 40,
    "direccion_vivienda": 1000,
}
ALLOWED_VALUES = {
    "estado_bien": {"destruido", "no_habitable", "averiado"},
    "ubicacion_vivienda": {"urbana", "rural"},
    "tipo_ayuda": {
        "vivienda_nueva",
        "materiales_construccion",
        "otra_ayuda",
        "no_necesita",
    },
}
IMAGE_FORMATS = {
    "image/jpeg": (".jpg", lambda data: data.startswith(b"\xff\xd8\xff")),
    "image/png": (".png", lambda data: data.startswith(b"\x89PNG\r\n\x1a\n")),
    "image/gif": (".gif", lambda data: data.startswith((b"GIF87a", b"GIF89a"))),
    "image/webp": (
        ".webp",
        lambda data: data.startswith(b"RIFF") and data[8:12] == b"WEBP",
    ),
}


def initialize_database():
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    legacy_database = BASE_DIR / "familias_afectadas.db"
    legacy_uploads = BASE_DIR / "uploads"
    if DATABASE_PATH.resolve() != legacy_database.resolve() and not DATABASE_PATH.exists():
        if legacy_database.is_file():
            shutil.copy2(legacy_database, DATABASE_PATH)
        if legacy_uploads.is_dir() and not UPLOAD_DIR.exists():
            shutil.copytree(legacy_uploads, UPLOAD_DIR)
    UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
    schema = (BASE_DIR / "database.sql").read_text(encoding="utf-8")
    with sqlite3.connect(DATABASE_PATH) as connection:
        connection.executescript(schema)
        columns = {row[1] for row in connection.execute("PRAGMA table_info(familias_afectadas)")}
        if "ayuda_entregada" not in columns:
            connection.execute(
                "ALTER TABLE familias_afectadas ADD COLUMN ayuda_entregada INTEGER NOT NULL DEFAULT 0 CHECK (ayuda_entregada IN (0, 1))"
            )
        if "ayuda_entregada_en" not in columns:
            connection.execute("ALTER TABLE familias_afectadas ADD COLUMN ayuda_entregada_en TEXT")


def load_records():
    with sqlite3.connect(DATABASE_PATH) as connection:
        connection.row_factory = sqlite3.Row
        rows = connection.execute(
            """SELECT id, numero_identificacion, nombre_completo, numero_telefono,
                      direccion_vivienda, estado_bien, ubicacion_vivienda,
                      tipo_ayuda, ayuda_entregada, ayuda_entregada_en,
                      imagen_path, latitud, longitud, creado_en
               FROM familias_afectadas
               ORDER BY creado_en DESC, id DESC"""
        ).fetchall()
    return [dict(row) for row in rows]


def excel_safe(value):
    if isinstance(value, str) and value.startswith(("=", "+", "-", "@", "\t", "\r")):
        return "'" + value
    return value


class FamilyRequestHandler(BaseHTTPRequestHandler):
    server_version = "FamilyRegistry/1.0"

    def require_authentication(self):
        if not APP_USERNAME and not APP_PASSWORD:
            return True

        authorization = self.headers.get("Authorization", "")
        try:
            scheme, token = authorization.split(" ", 1)
            if scheme.lower() != "basic":
                raise ValueError("Invalid authentication scheme")
            credentials = base64.b64decode(token, validate=True).decode("utf-8")
            username, password = credentials.split(":", 1)
            authenticated = hmac.compare_digest(
                username.encode("utf-8"), APP_USERNAME.encode("utf-8")
            ) and hmac.compare_digest(
                password.encode("utf-8"), APP_PASSWORD.encode("utf-8")
            )
        except (ValueError, UnicodeDecodeError, binascii.Error):
            authenticated = False

        if authenticated:
            return True

        self.send_response(401)
        self.send_header("WWW-Authenticate", 'Basic realm="Censo familiar", charset="UTF-8"')
        self.send_header("Content-Length", "0")
        self.end_headers()
        return False

    def send_json(self, status, payload):
        response = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(response)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(response)

    def do_GET(self):
        path = urlsplit(self.path).path
        if path == "/healthz":
            try:
                with sqlite3.connect(DATABASE_PATH) as connection:
                    connection.execute("SELECT 1")
                self.send_json(200, {"status": "ok"})
            except sqlite3.Error:
                self.send_json(503, {"status": "unavailable"})
            return

        if not self.require_authentication():
            return

        if path in {"/", "/ensayo.html"}:
            self.send_file(BASE_DIR / "ensayo.html", "text/html; charset=utf-8")
            return

        if path == "/dashboard":
            self.send_file(BASE_DIR / "dashboard.html", "text/html; charset=utf-8")
            return

        if path == "/api/familias":
            self.send_json(200, {"records": load_records()})
            return

        if path == "/api/familias/export.xlsx":
            self.send_excel()
            return

        if path.startswith("/uploads/"):
            filename = Path(unquote(path.removeprefix("/uploads/"))).name
            image_path = UPLOAD_DIR / filename
            if filename and image_path.is_file():
                image_type = next(
                    (mime for mime, (extension, _) in IMAGE_FORMATS.items()
                     if image_path.suffix == extension),
                    "application/octet-stream",
                )
                self.send_file(image_path, image_type)
                return

        self.send_json(404, {"error": "No se encontró el recurso."})

    def send_file(self, path, content_type):
        content = path.read_bytes()
        self.send_response(200)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(content)))
        self.send_header("X-Content-Type-Options", "nosniff")
        self.end_headers()
        self.wfile.write(content)

    def send_excel(self):
        labels = {
            "destruido": "Destruido",
            "no_habitable": "No habitable",
            "averiado": "Averiado",
            "urbana": "Urbana",
            "rural": "Rural",
            "vivienda_nueva": "Vivienda nueva",
            "materiales_construccion": "Materiales de construcción",
            "otra_ayuda": "Otra ayuda",
            "no_necesita": "No necesita",
        }
        headers = [
            "ID", "Número de identificación", "Nombre completo", "Número de teléfono",
            "Dirección de la vivienda", "Estado del bien", "Ubicación", "Tipo de ayuda",
            "Ayuda entregada", "Fecha de entrega", "Imagen (ruta)",
            "Latitud", "Longitud", "Fecha de registro",
        ]
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Familias"
        sheet.append(headers)
        for record in load_records():
            sheet.append([
                record["id"],
                excel_safe(record["numero_identificacion"]),
                excel_safe(record["nombre_completo"]),
                excel_safe(record["numero_telefono"]),
                excel_safe(record["direccion_vivienda"]),
                labels.get(record["estado_bien"], record["estado_bien"]),
                labels.get(record["ubicacion_vivienda"], record["ubicacion_vivienda"]),
                labels.get(record["tipo_ayuda"], record["tipo_ayuda"]),
                "Sí" if record["ayuda_entregada"] else "No",
                record["ayuda_entregada_en"] or "",
                excel_safe(record["imagen_path"] or ""),
                record["latitud"],
                record["longitud"],
                record["creado_en"],
            ])

        header_fill = PatternFill("solid", fgColor="285D4B")
        for cell in sheet[1]:
            cell.fill = header_fill
            cell.font = Font(color="FFFFFF", bold=True)
            cell.alignment = Alignment(vertical="center")
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        widths = [8, 22, 30, 20, 42, 18, 14, 28, 17, 22, 40, 14, 14, 22]
        for index, width in enumerate(widths, start=1):
            sheet.column_dimensions[chr(64 + index)].width = width
        for row in sheet.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(vertical="top", wrap_text=True)

        output = BytesIO()
        workbook.save(output)
        content = output.getvalue()
        self.send_response(200)
        self.send_header(
            "Content-Type",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
        self.send_header("Content-Disposition", 'attachment; filename="familias_afectadas.xlsx"')
        self.send_header("Content-Length", str(len(content)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(content)

    def do_POST(self):
        if not self.require_authentication():
            return

        if urlsplit(self.path).path != "/api/familias":
            self.send_json(404, {"error": "No se encontró el recurso."})
            return

        try:
            content_length = int(self.headers.get("Content-Length", "0"))
        except ValueError:
            self.send_json(400, {"error": "Tamaño de solicitud inválido."})
            return

        if content_length <= 0 or content_length > MAX_REQUEST_BYTES:
            self.send_json(413, {"error": "La solicitud está vacía o supera el límite de 10 MB."})
            return

        content_type = self.headers.get("Content-Type", "")
        if not content_type.lower().startswith("multipart/form-data;"):
            self.send_json(415, {"error": "El formulario debe enviarse como multipart/form-data."})
            return

        try:
            fields, image = self.parse_multipart(content_type, self.rfile.read(content_length))
            self.validate_fields(fields)
            image_extension = self.validate_image(image) if image else None
            latitude, longitude = self.parse_coordinates(fields)
        except (ValueError, UnicodeDecodeError) as error:
            self.send_json(400, {"error": str(error)})
            return

        image_path = None
        image_file = None
        if image and image_extension:
            filename = f"{uuid.uuid4().hex}{image_extension}"
            image_file = UPLOAD_DIR / filename
            image_path = f"/uploads/{filename}"
            UPLOAD_DIR.mkdir(exist_ok=True)
            image_file.write_bytes(image["data"])

        try:
            with sqlite3.connect(DATABASE_PATH) as connection:
                cursor = connection.execute(
                    """INSERT INTO familias_afectadas (
                        numero_identificacion, nombre_completo, numero_telefono,
                        direccion_vivienda, estado_bien, ubicacion_vivienda,
                        tipo_ayuda, imagen_path, latitud, longitud
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                    (
                        fields["numero_identificacion"],
                        fields["nombre_completo"],
                        fields["numero_telefono"],
                        fields["direccion_vivienda"],
                        fields["estado_bien"],
                        fields["ubicacion_vivienda"],
                        fields["tipo_ayuda"],
                        image_path,
                        latitude,
                        longitude,
                    ),
                )
                record_id = cursor.lastrowid
        except sqlite3.IntegrityError:
            if image_file:
                image_file.unlink(missing_ok=True)
            self.send_json(409, {"error": "Ese número de identificación ya está registrado o los datos no son válidos."})
            return
        except sqlite3.Error:
            if image_file:
                image_file.unlink(missing_ok=True)
            self.send_json(500, {"error": "No se pudo guardar el registro en la base de datos."})
            return

        self.send_json(201, {"id": record_id, "message": "Registro guardado correctamente."})

    def do_DELETE(self):
        if not self.require_authentication():
            return

        path = urlsplit(self.path).path
        prefix = "/api/familias/"
        record_id_text = path.removeprefix(prefix) if path.startswith(prefix) else ""
        if not record_id_text.isascii() or not record_id_text.isdecimal() or int(record_id_text) < 1:
            self.send_json(404, {"error": "No se encontró el registro."})
            return

        try:
            with sqlite3.connect(DATABASE_PATH) as connection:
                row = connection.execute(
                    "SELECT imagen_path FROM familias_afectadas WHERE id = ?",
                    (int(record_id_text),),
                ).fetchone()
                if row is None:
                    self.send_json(404, {"error": "El registro ya no existe."})
                    return
                image_path = row[0]
                connection.execute(
                    "DELETE FROM familias_afectadas WHERE id = ?",
                    (int(record_id_text),),
                )
        except sqlite3.Error:
            self.send_json(500, {"error": "No se pudo eliminar el registro."})
            return

        image_removed = True
        if image_path:
            image_filename = Path(image_path).name
            with sqlite3.connect(DATABASE_PATH) as connection:
                still_referenced = connection.execute(
                    "SELECT 1 FROM familias_afectadas WHERE imagen_path = ? LIMIT 1",
                    (image_path,),
                ).fetchone()
            if not still_referenced:
                try:
                    (UPLOAD_DIR / image_filename).unlink(missing_ok=True)
                except OSError:
                    image_removed = False

        self.send_json(200, {"id": int(record_id_text), "imageRemoved": image_removed})

    def do_PATCH(self):
        if not self.require_authentication():
            return

        path = urlsplit(self.path).path
        prefix = "/api/familias/"
        suffix = "/entrega"
        if not path.startswith(prefix) or not path.endswith(suffix):
            self.send_json(404, {"error": "No se encontró el recurso."})
            return
        record_id_text = path[len(prefix):-len(suffix)]
        if not record_id_text.isascii() or not record_id_text.isdecimal() or int(record_id_text) < 1:
            self.send_json(404, {"error": "No se encontró el registro."})
            return

        try:
            content_length = int(self.headers.get("Content-Length", "0"))
            if content_length <= 0 or content_length > 1024:
                raise ValueError
            if not self.headers.get("Content-Type", "").lower().startswith("application/json"):
                raise ValueError
            payload = json.loads(self.rfile.read(content_length))
            delivered = payload.get("entregada")
            if not isinstance(delivered, bool):
                raise ValueError
        except (ValueError, json.JSONDecodeError):
            self.send_json(400, {"error": "Indique si la ayuda fue entregada."})
            return

        try:
            with sqlite3.connect(DATABASE_PATH) as connection:
                cursor = connection.execute(
                    """UPDATE familias_afectadas
                       SET ayuda_entregada = ?,
                           ayuda_entregada_en = CASE WHEN ? = 1 THEN CURRENT_TIMESTAMP ELSE NULL END
                       WHERE id = ? AND tipo_ayuda != 'no_necesita'""",
                    (int(delivered), int(delivered), int(record_id_text)),
                )
                if cursor.rowcount == 0:
                    self.send_json(404, {"error": "No se encontró el censo o no requiere ayuda."})
                    return
                row = connection.execute(
                    "SELECT ayuda_entregada_en FROM familias_afectadas WHERE id = ?",
                    (int(record_id_text),),
                ).fetchone()
        except sqlite3.Error:
            self.send_json(500, {"error": "No se pudo actualizar la entrega de ayuda."})
            return

        self.send_json(200, {
            "id": int(record_id_text),
            "entregada": delivered,
            "entregadaEn": row[0],
        })

    def parse_multipart(self, content_type, body):
        try:
            header = f"Content-Type: {content_type}\r\nMIME-Version: 1.0\r\n\r\n".encode("ascii")
        except UnicodeEncodeError as error:
            raise ValueError("Tipo de formulario inválido.") from error
        message = BytesParser(policy=default).parsebytes(header + body)
        if not message.is_multipart():
            raise ValueError("No se pudo leer el formulario enviado.")

        fields = {}
        image = None
        for part in message.iter_parts():
            name = part.get_param("name", header="content-disposition")
            if not name:
                continue
            payload = part.get_payload(decode=True) or b""
            if name == "imagen":
                filename = part.get_filename()
                if filename:
                    if image is not None:
                        raise ValueError("Solo se permite adjuntar una imagen.")
                    image = {"content_type": part.get_content_type(), "data": payload}
                continue
            try:
                fields[name] = payload.decode(part.get_content_charset() or "utf-8").strip()
            except LookupError as error:
                raise ValueError("El formulario contiene una codificación inválida.") from error
        return fields, image

    def validate_fields(self, fields):
        for name, maximum in FIELD_LIMITS.items():
            value = fields.get(name, "").strip()
            if not value:
                raise ValueError("Complete todos los campos obligatorios.")
            if len(value) > maximum:
                raise ValueError(f"El campo {name.replace('_', ' ')} supera el límite permitido.")
            if name == "numero_identificacion" and (
                not value.isascii() or not value.isdecimal() or len(value) < 6
            ):
                raise ValueError("El número de identificación debe contener entre 6 y 10 dígitos.")
            if name in {"nombre_completo", "direccion_vivienda"}:
                value = value.upper()
            fields[name] = value

        for name, allowed in ALLOWED_VALUES.items():
            if fields.get(name) not in allowed:
                raise ValueError("Seleccione una opción válida para todos los campos de evaluación.")

    def validate_image(self, image):
        if len(image["data"]) > MAX_IMAGE_BYTES:
            raise ValueError("La imagen supera el límite de 8 MB.")
        image_format = IMAGE_FORMATS.get(image["content_type"])
        if not image_format or not image_format[1](image["data"]):
            raise ValueError("La imagen debe ser JPG, PNG, GIF o WEBP válida.")
        return image_format[0]

    def parse_coordinates(self, fields):
        latitude_text = fields.get("latitud", "")
        longitude_text = fields.get("longitud", "")
        if not latitude_text and not longitude_text:
            return None, None
        if not latitude_text or not longitude_text:
            raise ValueError("La latitud y la longitud deben enviarse juntas.")
        try:
            latitude = float(latitude_text)
            longitude = float(longitude_text)
        except ValueError as error:
            raise ValueError("Las coordenadas no son válidas.") from error
        if not math.isfinite(latitude) or not math.isfinite(longitude):
            raise ValueError("Las coordenadas no son válidas.")
        if not -90 <= latitude <= 90 or not -180 <= longitude <= 180:
            raise ValueError("Las coordenadas están fuera de rango.")
        return latitude, longitude


def main():
    if bool(APP_USERNAME) != bool(APP_PASSWORD):
        raise SystemExit("Configure APP_USERNAME y APP_PASSWORD juntos, o deje ambos vacíos.")
    if os.environ.get("REQUIRE_AUTH", "").lower() in {"1", "true", "yes"} and not APP_USERNAME:
        raise SystemExit("APP_USERNAME y APP_PASSWORD son obligatorios en este despliegue.")

    initialize_database()
    port = int(os.environ.get("PORT", "8000"))
    host = os.environ.get("HOST", "127.0.0.1")
    server = ThreadingHTTPServer((host, port), FamilyRequestHandler)
    print(f"Formulario disponible en http://127.0.0.1:{port}")
    if host in {"0.0.0.0", ""}:
        try:
            with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as probe:
                probe.connect(("192.0.2.1", 1))
                lan_ip = probe.getsockname()[0]
            if not lan_ip.startswith("127."):
                print(f"Desde el móvil conectado al mismo Wi-Fi: http://{lan_ip}:{port}")
        except OSError:
            pass
        if not APP_USERNAME:
            print("Aviso: sin autenticación; no exponga este servidor a una red pública.")
    print(f"Base de datos: {DATABASE_PATH}")
    print("Presione Ctrl+C para detener el servidor.")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nServidor detenido.")
    finally:
        server.server_close()


if __name__ == "__main__":
    main()