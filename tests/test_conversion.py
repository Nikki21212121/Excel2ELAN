import unittest
import xml.etree.ElementTree as ET
from unittest.mock import patch

import pandas as pd

import transcription_extractor_core as converter


class ConversionTests(unittest.TestCase):
    def test_an_int_vocabulary_includes_overlap_direction_tokens(self):
        items = [{
            "spk_name": "Maria",
            "spk_code": "A",
            "text": "hola",
            "start_ms": 0,
            "end_ms": 1000,
            "int_turno_token": None,
            "an_int_tokens": ["<SP/>"],
        }]

        xml_text = converter.generate_elan_from_items(items, "_test.eaf")
        root = ET.fromstring(xml_text)
        values = [
            node.text
            for node in root.findall(".//CONTROLLED_VOCABULARY[@CV_ID='An_int']/CV_ENTRY_ML/CVE_VALUE")
        ]

        self.assertIn("<M-T/>", values)
        self.assertIn("<T-M/>", values)
        self.assertIn("<T-T/>", values)

    def test_solapamiento_column_creates_sp_annotation(self):
        df = pd.DataFrame([{
            "DURACION": "00:00:00-00:00:01",
            "CONTENIDO": "hola",
            "NOMBRE": "Maria",
            "solapamiento": 1,
        }])

        with patch("pandas.read_excel", return_value=df):
            items, _ = converter.read_interventions_from_excel(
                excel_path="dummy.xlsx",
                sheet_name=None,
                col_duracion=converter.COLUMN_DURACION,
                col_contenido=converter.COLUMN_CONTENIDO,
                col_nombre=converter.COLUMN_NOMBRE,
                col_interv=converter.COLUMN_INTERVENCION,
            )

        self.assertEqual(items[0]["an_int_tokens"], ["<SP/>"])


if __name__ == "__main__":
    unittest.main()
