import unittest

from inventario import formato_pesos, ordenar_matriz


class InventarioTests(unittest.TestCase):
    def setUp(self):
        self.inventario = [
            ["001", "Teclado", "Perifericos", 25000, 12],
            ["002", "Mouse", "Perifericos", 15000, 8],
        ]

    def test_formato_pesos(self):
        self.assertEqual(formato_pesos(25000), "$25.000")

    def test_ordenar_precio_no_modifica_original(self):
        original = [producto[:] for producto in self.inventario]
        ordenada = ordenar_matriz(self.inventario, 3)

        self.assertEqual(self.inventario, original)
        self.assertEqual(ordenada[0][1], "Mouse")


if __name__ == "__main__":
    unittest.main()
