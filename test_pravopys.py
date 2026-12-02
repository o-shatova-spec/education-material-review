
import unittest
from pathlib import Path

from agent import (
    PRAVOPYS_FILE,
    MAX_CHARS_PER_CHUNK,
    load_pravopys_pages,
    build_pravopys_index,
    find_pravopys_rules,
    build_chunks,
)


class TestPravopys2026(unittest.TestCase):

    def test_pdf_exists(self):
        """Офіційний PDF додано до проєкту."""
        self.assertTrue(
            Path(PRAVOPYS_FILE).is_file(),
            "Файл Українського правопису не знайдено."
        )

    def test_pdf_reading(self):
        """PDF відкривається та містить текст."""
        pages = load_pravopys_pages()

        self.assertGreater(
            len(pages),
            0,
            "Не вдалося прочитати сторінки PDF."
        )

        self.assertTrue(
            any(
                "правопис" in p["text"].lower()
                for p in pages
            ),
            "У PDF не знайдено тексту про Правопис."
        )

    def test_page_numbers(self):
        """Кожен фрагмент має номер сторінки."""
        pages = load_pravopys_pages()

        for page in pages:
            self.assertIsInstance(page["page"], int)
            self.assertGreater(page["page"], 0)
            self.assertTrue(page["text"].strip())

    def test_pravopys_index(self):
        """Перевірити індексацію всіх 168 параграфів."""
        index = build_pravopys_index()

        self.assertEqual(
            set(index.keys()),
            set(range(1, 169)),
            "Індекс має містити параграфи від 1 до 168."
        )

        for number, rule in index.items():
            self.assertEqual(
                rule["paragraph"],
                number
            )
            self.assertIsInstance(
                rule["page"],
                int
            )
            self.assertGreater(
                rule["page"],
                0
            )
            self.assertTrue(
                rule["text"].strip(),
                f"Параграф {number} не містить тексту."
            )

    def test_search_apostrophe(self):
        """Пошук правил щодо апострофа."""
        results = find_pravopys_rules(
            "апостроф",
            limit=5
        )

        self.assertGreater(
            len(results),
            0,
            "Пошук правил щодо апострофа не дав результатів."
        )

        self.assertTrue(
            any(
                "апостроф" in r["text"].lower()
                for r in results
            ),
            "У знайдених фрагментах немає правила про апостроф."
        )

    def test_search_punctuation(self):
        """Пошук положень щодо пунктуації."""
        results = find_pravopys_rules(
            "пунктуація кома розділові знаки",
            limit=5
        )

        self.assertGreater(
            len(results),
            0,
            "Не знайдено положень щодо пунктуації."
        )

    def test_empty_search(self):
        """Порожній запит не викликає помилки."""
        self.assertEqual(
            find_pravopys_rules(""),
            []
        )

    def test_chunk_size_preserved(self):
        """Збережено попередній розмір фрагментів."""
        self.assertEqual(
            MAX_CHARS_PER_CHUNK,
            6500
        )

    def test_existing_chunking(self):
        """Поділ навчального матеріалу працює."""
        blocks = [
            ("Сторінка 1", "Тестовий навчальний текст.")
        ]

        chunks = build_chunks(blocks)

        self.assertEqual(len(chunks), 1)
        self.assertIn(
            "Тестовий навчальний текст.",
            chunks[0]["text"]
        )


if __name__ == "__main__":
    unittest.main(verbosity=2)
