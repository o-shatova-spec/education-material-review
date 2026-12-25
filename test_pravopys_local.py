"""Run: python -m unittest -v test_pravopys_local.py. Хмарні сервіси не залучаються."""
import unittest
from unittest.mock import patch
from io import BytesIO
from zipfile import ZipFile
import json
import os

import ukrainian_language_review as lang
import local_review


class PravopysTests(unittest.TestCase):
    def test_registry_examples(self):
        meta=json.loads(lang.RULES_PATH.read_text(encoding="utf-8"))
        self.assertEqual(meta["edition"],"2026")
        for rule in meta["rules"]:
            for example in rule["examples"]["positive"]:
                with self.subTest(rule=rule["id"],text=example):
                    self.assertTrue(any(r["rule_id"]==rule["id"] for r in lang.check_rules(example)))
            for example in rule["examples"]["negative"]:
                with self.subTest(rule=rule["id"],text=example):
                    self.assertFalse(any(r["rule_id"]==rule["id"] for r in lang.check_rules(example)))

    def test_valid_alternatives_and_homonyms(self):
        good="Ефір, етер, аудиторія, авдиторія, півострів, берег півострова, вітер із півдня, пів яблука, півлітра, ненавидіти, по першому поверху, будь із ким, піваркуш, край піваркуша."
        self.assertEqual(lang.check_rules(good),[])

    def test_context(self):
        for line in ('Виправте помилки: проект.', 'Приклад: «проект».'):
            hits=lang.check_rules(line)
            self.assertEqual(hits[0]["status"],"Потребує уточнення")
        self.assertEqual(lang.check_rules("приймати участь")[0]["status"],"Рекомендація")
        self.assertEqual(lang.check_rules("проект","Сторінка 1 (OCR)",ocr=True)[0]["status"],"Потребує уточнення")

    def test_urls_and_capitalization(self):
        self.assertFalse(lang.check_rules("https://example.org/проект"))
        self.assertEqual(lang.check_rules("Проект.")[0]["suggestion"],"Проєкт")
        self.assertFalse(lang.check_rules("Збройні Сили України"))
        self.assertTrue(lang.check_rules("Збройні сили України"))

    def test_no_cap_and_missing_tools(self):
        with patch.object(lang,"_spell_unknown",return_value=None), patch.dict(os.environ,{"UK_REVIEW_LT_PORT":""}):
            report=lang.review_language([(f"Абзац {i}","проект") for i in range(260)])
        self.assertEqual(len(report["findings"]),260)
        self.assertEqual(report["blocks_checked"],260)
        self.assertEqual(report["backends"]["dictionary"],"не підключено")
        self.assertIn("Не всі",report["limitation"])

    def test_dictionary_signal_not_false_verdict(self):
        with patch.object(lang,"_spell_unknown",return_value={"техноабракадабра"}), patch.dict(os.environ,{"UK_REVIEW_LT_PORT":""}):
            result=lang.review_language([("А","техноабракадабра"),("Б","техноабракадабра")])
        self.assertEqual(len(result["findings"]),2)
        self.assertTrue(all(x["status"]=="Потребує уточнення" for x in result["findings"]))

    def test_lt_utf16(self):
        self.assertEqual(lang._utf16_to_py("😀проект",2),1)
        self.assertEqual(lang._utf16_to_py("😀проект",8),7)

    def test_docx_body_table_and_header(self):
        from docx import Document
        d=Document();d.add_paragraph("Проект уроку.")
        table=d.add_table(rows=1,cols=1);table.cell(0,0).text="пів-яблука"
        d.sections[0].header.paragraphs[0].text="Збройні сили України"
        buf=BytesIO();d.save(buf)
        with patch.object(lang,"_spell_unknown",return_value=None), patch.object(local_review,"ocr_available",return_value=False), patch.dict(os.environ,{"UK_REVIEW_LT_PORT":""}):
            result=local_review.review_local("Робочий аркуш.docx",buf.getvalue(),"worksheet")
        self.assertEqual(result["version"],local_review.LOCAL_REVIEW_VERSION)
        r=result["language_review"];self.assertIsNotNone(r)
        self.assertTrue(any("header" in f["location"] for f in r["findings"]))
        self.assertTrue(any("пів-яблука"==f["fragment"] for f in r["findings"]))
        self.assertTrue(any("Мовна перевірка" in d["criterion"] for d in result["diagnostics"]))

    def test_pdf_text(self):
        import pymupdf
        d=pymupdf.open()
        page=d.new_page()
        page.insert_text((50,50),"Latin URL example.org")
        raw=d.tobytes();d.close()
        r=local_review.review_local("Документ.pdf",raw,"worksheet")
        self.assertEqual(r["language_review"]["blocks_checked"],1)


if __name__=="__main__":
    unittest.main()
