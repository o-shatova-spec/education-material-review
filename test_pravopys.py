
import unittest
import re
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
        """Перевірити наявність PDF Правопису."""
        self.assertTrue(
            Path(PRAVOPYS_FILE).is_file(),
            "Файл Українського правопису не знайдено."
        )

    def test_pdf_reading(self):
        """Перевірити читання тексту PDF."""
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
            "У PDF не знайдено тексту Правопису."
        )

    def test_page_numbers(self):
        """Перевірити нумерацію сторінок PDF."""
        pages = load_pravopys_pages()

        for page in pages:
            self.assertIsInstance(page["page"], int)
            self.assertGreater(page["page"], 0)
            self.assertTrue(page["text"].strip())

    def test_pravopys_index(self):
        """Перевірити індексацію 168 параграфів."""
        index = build_pravopys_index()

        self.assertEqual(
            set(index.keys()),
            set(range(1, 169)),
            "Індекс має містити § 1–168."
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
                f"Параграф {number} порожній."
            )

    def test_pravopys_paragraph_boundaries(self):
        """Перевірити початок і межі параграфів."""
        index = build_pravopys_index()

        previous_page = 0

        for number in range(1, 169):
            rule = index[number]
            text = rule["text"]

            # Початок має містити правильний номер.
            opening = rf"^\s*§\s*{number}(?!\d)\s*\.?"

            self.assertRegex(
                text,
                opening,
                f"Параграф {number} має "
                "неправильний початок."
            )

            # Сторінки не можуть іти назад.
            self.assertGreaterEqual(
                rule["page"],
                previous_page,
                f"Порушено порядок сторінок "
                f"у параграфі {number}."
            )

            previous_page = rule["page"]

            # Заголовок наступного параграфа
            # не повинен входити до поточного.
            if number < 168:
                next_heading = re.compile(
                    rf"(?m)^\s*§\s*{number + 1}"
                    rf"(?!\d)(?:\s*\.|\s|$)"
                )

                self.assertIsNone(
                    next_heading.search(text),
                    f"У параграфі {number} "
                    f"знайдено початок "
                    f"параграфа {number + 1}."
                )

            self.assertGreater(
                len(text),
                20,
                f"Параграф {number} "
                "містить надто мало тексту."
            )

    def test_search_apostrophe(self):
        """Перевірити пошук правила про апостроф."""
        results = find_pravopys_rules(
            "апостроф",
            limit=5
        )

        self.assertGreater(
            len(results),
            0,
            "Пошук апострофа не дав результатів."
        )

        self.assertTrue(
            any(
                "апостроф" in r["text"].lower()
                for r in results
            ),
            "У результатах немає згадки "
            "про апостроф."
        )

    def test_search_punctuation(self):
        """Перевірити пошук пунктуаційних правил."""
        results = find_pravopys_rules(
            "пунктуація кома розділові знаки",
            limit=5
        )

        self.assertGreater(
            len(results),
            0,
            "Положень щодо пунктуації не знайдено."
        )

    def test_empty_search(self):
        """Перевірити обробку порожнього запиту."""
        self.assertEqual(
            find_pravopys_rules(""),
            []
        )

    def test_chunk_size_preserved(self):
        """Перевірити збереження розміру фрагментів."""
        self.assertEqual(
            MAX_CHARS_PER_CHUNK,
            6500
        )

    def test_existing_chunking(self):
        """Перевірити попередній алгоритм поділу."""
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
