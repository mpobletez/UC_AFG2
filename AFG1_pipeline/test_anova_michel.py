"""Regresión sintética de selección de fuentes y orden de predictores."""
import unittest

import numpy as np
import pandas as pd

from AFG1_pipeline.pipeline_afg1 import (
    FUENTES_CLIMATICAS_PROTEGIDAS, seleccionar_fuentes_anova,
    construir_predictores, crear_pipeline,
)


class AnovaMichelTest(unittest.TestCase):
    def setUp(self):
        n = 48
        y = np.tile([0, 1], n // 2)
        self.df = pd.DataFrame({
            'comuna': ['A'] * n,
            'fecha': pd.date_range('2020-01-01', periods=n, freq='MS'),
            'objetivo': y, 'cantidad_incendios': y,
            'E10000009_senal': 1 - y,
            'E10000010_constante': np.ones(n),
            'E10000011_nula': np.full(n, np.nan),
        })
        for i, c in enumerate(FUENTES_CLIMATICAS_PROTEGIDAS):
            self.df[c] = np.arange(n, dtype=float) + i
        self.df[FUENTES_CLIMATICAS_PROTEGIDAS[0]] = 1.0

    def test_salida_y_motivos(self):
        antes = self.df.copy(deep=True)
        fuentes, r = seleccionar_fuentes_anova(self.df, 'objetivo', 'fold_1')
        self.assertEqual(fuentes, list(FUENTES_CLIMATICAS_PROTEGIDAS))
        r = r.set_index('Variable')
        self.assertEqual(r.loc[fuentes[0], 'Motivo'], 'CRITERIO_EXPERTO_PROTEGIDA')
        self.assertEqual(r.loc['E10000009_senal', 'Motivo'], 'FUERA_ALCANCE_MODELO_FIJO')
        self.assertEqual(r.loc['E10000010_constante', 'Motivo'], 'DESCARTE_CONSTANTE')
        self.assertEqual(r.loc['E10000011_nula', 'Motivo'], 'DESCARTE_SIN_DATOS')
        self.assertNotIn('cantidad_incendios', r.index)
        pd.testing.assert_frame_equal(self.df, antes)

    def test_ingenieria_y_predicciones(self):
        fuentes, _ = seleccionar_fuentes_anova(self.df.iloc[:30], 'objetivo', 'fold_1')
        nuevo, ns, cs = construir_predictores(self.df.iloc[:40], fuentes)
        viejo, nv, cv = construir_predictores(self.df, FUENTES_CLIMATICAS_PROTEGIDAS)
        self.assertEqual(ns + cs, nv + cv)
        self.assertEqual(len(ns + cs), 35)
        pd.testing.assert_frame_equal(nuevo[ns + cs], viejo.iloc[:40][nv + cv])
        cfg = {'semilla': 42}
        for nombre, params in [
            ('logistica', {'modelo__C': 0.1}),
            ('random_forest', {'modelo__n_estimators': 10, 'modelo__max_depth': 3}),
        ]:
            a = crear_pipeline(nombre, nv, cv, cfg, params)
            b = crear_pipeline(nombre, ns, cs, cfg, params)
            a.fit(viejo.iloc[:30][nv + cv], viejo.iloc[:30]['objetivo'])
            b.fit(nuevo.iloc[:30][ns + cs], nuevo.iloc[:30]['objetivo'])
            np.testing.assert_array_equal(
                a.predict_proba(viejo.iloc[30:40][nv + cv]),
                b.predict_proba(nuevo.iloc[30:40][ns + cs]))

    def test_faltante_falla(self):
        with self.assertRaises(ValueError):
            seleccionar_fuentes_anova(
                self.df.drop(columns=[FUENTES_CLIMATICAS_PROTEGIDAS[0]]),
                'objetivo', 'fold_1')


if __name__ == '__main__':
    unittest.main()
