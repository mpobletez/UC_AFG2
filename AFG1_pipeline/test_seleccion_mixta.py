"""Pruebas del contrato y del filtro mixto con datos sintéticos."""
import unittest

import numpy as np
import pandas as pd

from AFG1_pipeline.pipeline_afg1 import candidatas_anova, seleccionar_mixto, crear_pipeline


class SeleccionMixtaTest(unittest.TestCase):
    def setUp(self):
        n = 40
        self.y = np.tile([0, 1], n // 2)
        self.data = pd.DataFrame({
            'comuna': ['A'] * n,
            'fecha': pd.date_range('2020-01-01', periods=n, freq='MS'),
            'objetivo': self.y,
            'cantidad_incendios': self.y,
            'protegida': np.ones(n),
            'E10000009_senal': 1 - self.y,
            'E10000010_constante': np.ones(n),
            'E10000011_nula': np.full(n, np.nan)
        })
        self.cfg = {'objetivo': 'objetivo', 'variables_climaticas': [], 'semilla': 42}
        self.nums, self.cats = ['protegida'], ['comuna']

    def test_contrato_y_motivos(self):
        ns, cs, r = seleccionar_mixto(self.data, self.nums, self.cats, self.cfg, 'fold_1')
        self.assertEqual(ns, self.nums)
        self.assertEqual(cs, self.cats)
        r = r.set_index('Variable')
        self.assertEqual(r.loc['protegida', 'Estado_ANOVA'], 'CONSTANTE')
        self.assertEqual(r.loc['protegida', 'Decision'], 'CONSERVADA')
        self.assertEqual(r.loc['comuna', 'Estado_ANOVA'], 'NO_APLICA_CATEGORICA')
        self.assertEqual(r.loc['candidata__E10000009_senal_lag1', 'Estado_ANOVA'], 'PASA')
        self.assertEqual(r.loc['candidata__E10000009_senal_lag1', 'Motivo'], 'FUERA_ALCANCE_MODELO_FIJO')
        self.assertEqual(r.loc['candidata__E10000010_constante_lag1', 'Motivo'], 'DESCARTE_CONSTANTE')
        self.assertEqual(r.loc['candidata__E10000011_nula_lag1', 'Motivo'], 'DESCARTE_SIN_DATOS')
        self.assertFalse(r.index.str.contains('cantidad_incendios|objetivo').any())

    def test_rezago_calendario_y_sin_mutacion(self):
        datos = self.data.drop(index=1)
        antes = datos.copy(deep=True)
        x = candidatas_anova(datos, self.nums, self.cfg)
        self.assertTrue(pd.isna(x.loc[2, 'candidata__E10000009_senal_lag1']))
        self.assertEqual(x.loc[3, 'candidata__E10000009_senal_lag1'], datos.loc[2, 'E10000009_senal'])
        pd.testing.assert_frame_equal(antes, datos)

    def test_predicciones_iguales(self):
        datos = self.data.copy()
        datos['protegida'] = np.arange(len(datos), dtype=float)
        tr, va = datos.iloc[:30], datos.iloc[30:]
        ns, cs, _ = seleccionar_mixto(tr, self.nums, self.cats, self.cfg, 'fold_1')
        viejo = crear_pipeline('logistica', self.nums, self.cats, self.cfg, {'modelo__C': 0.1})
        nuevo = crear_pipeline('logistica', ns, cs, self.cfg, {'modelo__C': 0.1})
        viejo.fit(tr[self.nums + self.cats], tr['objetivo'])
        nuevo.fit(tr[ns + cs], tr['objetivo'])
        np.testing.assert_array_equal(
            viejo.predict_proba(va[self.nums + self.cats]), nuevo.predict_proba(va[ns + cs]))


if __name__ == '__main__':
    unittest.main()
