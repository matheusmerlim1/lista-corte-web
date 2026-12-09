"""Montagem da tabela a partir dos registros lidos no SOLIDWORKS (sem precisar do SOLIDWORKS).
Rodar: python -m unittest discover -s sw/testes
"""
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import tabela  # noqa: E402


def reg(arquivo, qtd=1, cutlist="", config="Default", origem="Peça", **props):
    return {"arquivo": arquivo, "config": config, "cutlist": cutlist, "origem": origem, "qtd": qtd, "props": props}


class TestMontar(unittest.TestCase):
    def test_ocorrencias_iguais_somam(self):
        t = tabela.montar([reg("C:/a/CHAPA.SLDPRT", Title="Chapa"), reg("C:/a/chapa.sldprt", Title="Chapa"),
                           reg("C:/a/PARAF.SLDPRT", Title="Parafuso")])["tabela"]
        self.assertEqual(t[0][:6], tabela.FIXAS)
        self.assertEqual(len(t), 3)
        self.assertEqual(t[1][1], 2)
        self.assertEqual(t[1][2], "CHAPA")

    def test_configuracao_e_item_da_cut_list_separam(self):
        t = tabela.montar([reg("C:/a/P.SLDPRT", config="A"), reg("C:/a/P.SLDPRT", config="B"),
                           reg("C:/a/S.SLDPRT", 2, "Item1", origem="Cut list"),
                           reg("C:/a/S.SLDPRT", 3, "Item2", origem="Cut list"),
                           reg("C:/a/S.SLDPRT", 2, "Item1", origem="Cut list")])["tabela"]
        self.assertEqual([l[1] for l in t[1:]], [1, 1, 4, 3])

    def test_quantity_da_cut_list_nao_vira_coluna(self):
        t = tabela.montar([reg("C:/a/S.SLDPRT", 2, "Item1", QUANTITY="2", Title="W200")])["tabela"]
        self.assertNotIn("QUANTITY", t[0])
        self.assertIn("Title", t[0])

    def test_propriedades_uniao_ordem_e_vazias_fora(self):
        t = tabela.montar([reg("C:/a/X.SLDPRT", Mass="1.2", Fornecedor="ACME", Title="Chapa", Vazia=""),
                           reg("C:/a/Y.SLDPRT", title="Tubo", SpecPT="Ø2\"")])["tabela"]
        cab = t[0]
        self.assertNotIn("Vazia", cab)
        # Title antes de SpecPT antes de Mass; as desconhecidas no fim; "title" minúsculo = a mesma coluna
        self.assertLess(cab.index("Title"), cab.index("SpecPT"))
        self.assertLess(cab.index("SpecPT"), cab.index("Mass"))
        self.assertEqual(cab[-1], "Fornecedor")
        self.assertEqual(t[2][cab.index("Title")], "Tubo")
        self.assertEqual(t[2][cab.index("Mass")], "")

    def test_unidade_no_titulo(self):
        t = tabela.montar([reg("C:/a/S.SLDPRT", 1, "I", LENGTH="1855")], {"length": "mm"})["tabela"]
        self.assertIn("LENGTH (mm)", t[0])

    def test_quantidade_fracionaria_fica(self):
        t = tabela.montar([reg("C:/a/S.SLDPRT", 1.5, "I")])["tabela"]
        self.assertEqual(t[1][1], 1.5)


class TestPropriedadesDaPeca(unittest.TestCase):
    def test_props_da_peca_depois_das_do_item_com_unidade(self):
        r = reg("C:/a/S.SLDPRT", 1, "I", Title="W200", LENGTH="1855", **{"Peça · Title": "Skid", "Peça · Mass": "450.9"})
        cab = tabela.montar([r], tabela.UNIDADES)["tabela"][0]
        self.assertLess(cab.index("Title"), cab.index("Peça · Title"))
        self.assertIn("Peça · Mass (kg)", cab)
        self.assertIn("LENGTH (mm)", cab)


class TestUnidades(unittest.TestCase):
    def test_mmgs_e_ips_viram_mm_kg(self):
        import leitor_sw
        # MMGS: comprimento em mm, massa em g (9705.41 g = 9.70541 kg)
        p = leitor_sw.converter_unidades({"LENGTH": "2603", "Mass": "9705.41", "Title": "HP"}, 1.0, 1e-3)
        self.assertEqual(p, {"LENGTH": "2603", "Mass": "9.70541", "Title": "HP"})
        # IPS: polegada e libra
        p = leitor_sw.converter_unidades({"Length": "10", "Mass": "2"}, 25.4, 0.45359237)
        self.assertEqual(p, {"Length": "254", "Mass": "0.907185"})
        # texto que não é número fica como veio
        self.assertEqual(leitor_sw.converter_unidades({"Mass": "-"}, 1, 1e-3), {"Mass": "-"})


if __name__ == "__main__":
    unittest.main()
