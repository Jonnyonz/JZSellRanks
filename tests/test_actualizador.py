"""Pruebas de actualizador.py sin red: respuestas de GitHub armadas a mano y descargas file://.

Correr desde la raíz del repo:  python -m unittest discover -s tests -v
"""
import hashlib
import os
import pathlib
import re
import sys
import tempfile
import unittest

RAIZ = pathlib.Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))
import actualizador  # noqa: E402

BASE = actualizador.PREFIJO_DESCARGA


def respuesta(version, adjuntos=None, base=BASE):
    if adjuntos is None:
        adjuntos = [f'RankingVentas_Setup_{version}.exe', 'SHA256SUMS.txt']
    return {'tag_name': f'v{version}',
            'assets': [{'name': n, 'browser_download_url': f'{base}v{version}/{n}'} for n in adjuntos]}


class TestActualizador(unittest.TestCase):
    def test_la_version_es_la_misma_en_los_tres_lugares(self):
        iss = (RAIZ / 'installer' / 'setup.iss').read_text(encoding='utf-8')
        self.assertEqual(re.search(r'#define MyAppVersion "([^"]+)"', iss).group(1), actualizador.VERSION)
        cambios = (RAIZ / 'CHANGELOG.md').read_text(encoding='utf-8')
        self.assertEqual(re.search(r'^## (\S+)', cambios, re.M).group(1), actualizador.VERSION)

    def test_elegir_release(self):
        nueva = actualizador.elegir_release(respuesta('1.10.0'), version_actual='1.9.3')
        self.assertEqual(nueva['version'], '1.10.0', 'compara por número: 1.10 es más nueva que 1.9')
        self.assertEqual(nueva['nombre'], 'RankingVentas_Setup_1.10.0.exe')
        self.assertTrue(nueva['url'].endswith('/v1.10.0/RankingVentas_Setup_1.10.0.exe'))
        self.assertIsNone(actualizador.elegir_release(respuesta('1.4.0'), version_actual='1.4.0'), 'la misma')
        self.assertIsNone(actualizador.elegir_release(respuesta('1.3.1'), version_actual='1.4.0'), 'más vieja')
        self.assertIsNone(actualizador.elegir_release({}, version_actual='1.4.0'), 'respuesta vacía')
        sin_sumas = respuesta('2.0.0', ['RankingVentas_Setup_2.0.0.exe'])
        self.assertIsNone(actualizador.elegir_release(sin_sumas, version_actual='1.4.0'), 'sin SHA256SUMS no se ofrece')
        ajena = respuesta('2.0.0', base='https://example.com/descargas/')
        self.assertIsNone(actualizador.elegir_release(ajena, version_actual='1.4.0'), 'descarga fuera del repo')

    def test_hash_esperado_acepta_los_dos_formatos(self):
        sumas = 'AAAA  otro.exe\nBBBB *RankingVentas_Setup_1.4.0.exe\ncccc  tercero.exe\n'
        self.assertEqual(actualizador.hash_esperado(sumas, 'RankingVentas_Setup_1.4.0.exe'), 'bbbb')
        self.assertEqual(actualizador.hash_esperado(sumas, 'tercero.exe'), 'cccc')
        with self.assertRaises(ValueError):
            actualizador.hash_esperado(sumas, 'no_esta.exe')

    def test_descargar_verifica_el_sha256(self):
        with tempfile.TemporaryDirectory() as origen, tempfile.TemporaryDirectory() as destino:
            contenido = b'instalador de mentira' * 5000
            nombre = 'RankingVentas_Setup_9.9.9.exe'
            pathlib.Path(origen, nombre).write_bytes(contenido)
            sumas = pathlib.Path(origen, 'SHA256SUMS.txt')
            release = {'version': '9.9.9', 'nombre': nombre, 'url': pathlib.Path(origen, nombre).as_uri(),
                       'url_sumas': sumas.as_uri()}

            sumas.write_text(f'{hashlib.sha256(contenido).hexdigest()} *{nombre}\n')
            avances = []
            ruta = actualizador.descargar(release, destino, lambda hecho, total: avances.append((hecho, total)))
            self.assertEqual(pathlib.Path(ruta).read_bytes(), contenido)
            self.assertEqual(avances[-1], (len(contenido), len(contenido)))

            sumas.write_text(f'{"0" * 64}  {nombre}\n')
            with self.assertRaises(ValueError):
                actualizador.descargar(release, destino)
            self.assertFalse(os.path.exists(ruta), 'un instalador que no verifica se borra')


if __name__ == '__main__':
    unittest.main()
