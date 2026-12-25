"""python -m unittest discover -s tests"""

import contextlib
import hashlib
import io
import json
import pathlib
import sys
import tempfile
import unittest
from unittest import mock

sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent.parent))

import RecoverMail as rm  # noqa: E402

CABECERA = b"From: Ana <ana@a.es>\nTo: b@b.es\nDate: Thu, 01 Jan 2026 10:00:00 +0100\nSubject: "
MIXTO = b"""From: a@a.es
Subject: adjuntos
MIME-Version: 1.0
Content-Type: multipart/mixed; boundary=X

--X
Content-Type: text/html

<head><style>p{color:red}</style></head><script>alert(1)</script><p>Hola</p><p>Adi&oacute;s</p>
--X
Content-Type: application/pdf; name=factura.pdf
Content-Disposition: inline; filename=factura.pdf
Content-Transfer-Encoding: base64

QUJD
--X
Content-Type: message/rfc822

Subject: reenviado
From: c@c.es

texto del reenviado
--X--
"""


class Base(unittest.TestCase):
    def setUp(self):
        carpeta = tempfile.TemporaryDirectory()
        self.addCleanup(carpeta.cleanup)
        self.dir = pathlib.Path(carpeta.name)

    def mbox(self, *correos, nombre="c.mbox"):
        ruta = self.dir / nombre
        ruta.write_bytes(
            b"".join(b"From x@y Thu Jan  1 00:00:00 2026\n" + c + b"\n\n" for c in correos))
        return ruta

    def ejecutar(self, *args):
        with contextlib.redirect_stdout(io.StringIO()) as salida:
            codigo = rm.main([*map(str, args), "--outdir", str(self.dir / "out"), "-o", "i"])
        return codigo, salida.getvalue()

    def analizar(self, *correos, limite=2000):
        return rm.analyze_mbox(self.mbox(*correos), max_body_chars=limite, top_n=5,
                               include_body=True, prefer_plain=True)

    def json(self):
        return json.loads((self.dir / "out/i.json").read_text(encoding="utf-8"))


class Analisis(Base):
    def test_cabeceras_sin_codificar(self):
        for codificacion in ("latin-1", "utf-8"):
            correo = "From: José <j@a.es>\nDate: mañana\nSubject: Reunión\n\nhola"
            ruta = self.mbox(correo.encode(codificacion))
            self.assertEqual(self.ejecutar(ruta)[0], 0)
            email = self.json()[0]["emails"][0]
            self.assertEqual(
                (email["from_"], email["subject"], email["raw_date"]),
                ("José <j@a.es>", "Reunión", "mañana"))

    def test_cabeceras_mime_y_partidas(self):
        email = self.analizar(b"Subject: =?utf-8?q?Reuni=C3=B3n?=\n de equipo\n\nx").emails[0]
        self.assertEqual(email.subject, "Reunión de equipo")

    def test_duplicados_con_el_cuerpo_completo(self):
        largo = b"A" * 3000
        distintos = self.analizar(CABECERA + b"1\n\n" + largo + b"uno",
                                  CABECERA + b"2\n\n" + largo + b"dos",
                                  CABECERA + b"3\n\n", CABECERA + b"4\n\n")
        self.assertEqual(distintos.duplicates_by_hash, 0)
        self.assertIn("truncado", distintos.emails[0].body)
        iguales = self.analizar(*[CABECERA + b"1\n\nmismo texto"] * 3)
        self.assertEqual(iguales.duplicates_by_hash, 2)

    def test_adjuntos_inline_y_reenviados(self):
        email = self.analizar(MIXTO).emails[0]
        self.assertEqual([a.filename for a in email.attachments],
                         ["factura.pdf", "adjunto_sin_nombre"])
        self.assertEqual(email.attachments[0].sha256, hashlib.sha256(b"ABC").hexdigest())
        self.assertEqual(email.body, "Hola\n\nAdiós")

    def test_html_sin_cerrar_head(self):
        self.assertEqual(rm.html_to_text_basic("<head><title>x</title><body>Hola<br>tú"), "Hola\ntú")

    def test_integridad(self):
        ruta = self.mbox(CABECERA + b"1\n\nx")
        antes = ruta.read_bytes()
        artefacto = rm.analyze_mbox(
            ruta, max_body_chars=0, top_n=5, include_body=True, prefer_plain=True)
        self.assertEqual(ruta.read_bytes(), antes)
        self.assertEqual(artefacto.sha256, hashlib.sha256(antes).hexdigest())
        self.assertTrue(artefacto.integrity_ok)
        with mock.patch.object(rm, "sha256_file", side_effect=["a", "b"]):
            self.assertFalse(self.analizar(CABECERA + b"1\n\nx").integrity_ok)


class Informes(Base):
    def test_texto_hostil(self):
        ruta = self.mbox(CABECERA + b"R&D <b>oferta <para> [/red] <script>\n\n<img onerror=x>",
                         nombre="[raro] & <c>.mbox")
        codigo, salida = self.ejecutar(ruta)
        self.assertEqual(codigo, 0, salida)
        informe = (self.dir / "out/i.html").read_text(encoding="utf-8")
        self.assertNotIn("<img onerror", informe)
        self.assertTrue((self.dir / "out/i.pdf").read_bytes().startswith(b"%PDF"))

    def test_un_informe_que_falla_se_avisa(self):
        ruta = self.mbox(CABECERA + b"1\n\nx")
        with mock.patch.object(rm, "export_pdf", side_effect=RuntimeError("sin reportlab")):
            codigo, salida = self.ejecutar(ruta)
        self.assertEqual(codigo, 1)
        self.assertIn("no se pudo generar (sin reportlab)", salida)
        self.assertTrue((self.dir / "out/i.html").exists())

    def test_fichero_vacio_se_avisa(self):
        buena, vacia = self.mbox(CABECERA + b"1\n\nx"), self.dir / "vacia.mbox"
        vacia.touch()
        codigo, salida = self.ejecutar(buena, vacia)
        self.assertEqual(codigo, 1)
        self.assertIn("no contiene correos", salida)

    def test_rutas_repetidas_y_patrones(self):
        ruta = self.mbox(CABECERA + b"1\n\nx")
        self.assertEqual(self.ejecutar(ruta, ruta, self.dir / "*.mbox")[0], 0)
        self.assertEqual(len(self.json()), 1)
        self.assertEqual(self.ejecutar(self.dir / "noexiste")[0], 2)


if __name__ == "__main__":
    unittest.main()
