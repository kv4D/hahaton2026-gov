import tempfile
import unittest
from datetime import date
from pathlib import Path

from docx import Document

from backend.core.pii import PiiMasker, mask_and_call
from backend.core.tariff_nlp import (
    MIN_TARIFF_NOTICE_DAYS,
    analyze_tariff_notification_file,
    analyze_tariff_notification_text,
)


class PiiMaskerTestCase(unittest.TestCase):
    def test_masks_and_restores_all_ip_pii_entities(self) -> None:
        raw = (
            "Индивидуальный предприниматель Коваль Владимир Эдмундович, "
            "ИНН: 240100226524, ОГРНИП 312246831400251, адрес: "
            "663740, Красноярский край, Абанский район, п. Абан, ул. Советская, д. 12, "
            "тел. +7 (902) 911-22-33, e-mail: koval.avto@mail.ru. "
            "Уведомление об изменении тарифа на маршруте № 567/1 с 15.06.2026."
        )
        masker = PiiMasker(known_names=["Коваль Владимир Эдмундович"])
        res = masker.mask(raw)

        # Ни одно персональное поле не должно остаться в замаскированном тексте
        self.assertNotIn("Коваль", res.masked_text)
        self.assertNotIn("Владимир", res.masked_text)
        self.assertNotIn("240100226524", res.masked_text)
        self.assertNotIn("312246831400251", res.masked_text)
        self.assertNotIn("koval.avto@mail.ru", res.masked_text)
        self.assertNotIn("911-22-33", res.masked_text)
        self.assertNotIn("ул. Советская", res.masked_text)

        # Доменные факты (маршрут и дата) сохранены для анализа LLM
        self.assertIn("567/1", res.masked_text)
        self.assertIn("15.06.2026", res.masked_text)

        # 100% обратимая подстановка
        restored = masker.unmask(res.masked_text, res.mapping)
        self.assertEqual(restored, raw)
        self.assertGreaterEqual(res.stats["total"], 5)

    def test_masks_leading_zero_inn_and_inflected_surname(self) -> None:
        raw = (
            "В отношении ИП Сергеева Михаила Александровича (ИНН 032101531434) "
            "проведено наблюдение по маршруту № 518."
        )
        masker = PiiMasker(known_names=["Сергеев Михаил Александрович"])
        res = masker.mask(raw)

        self.assertNotIn("Сергеева", res.masked_text)
        self.assertNotIn("032101531434", res.masked_text)
        self.assertEqual(masker.unmask(res.masked_text, res.mapping), raw)

    def test_mask_and_call_never_leaks_pii_to_external_llm(self) -> None:
        raw = "ИП Куницин Денис Анатольевич, ИНН 246111483147: тариф меняется с 20.06.2026."
        seen_by_llm: list[str] = []

        def fake_llm(prompt: str) -> str:
            seen_by_llm.append(prompt)
            # LLM возвращает ответ, используя замаскированные токены
            return f"Проверено: {prompt}"

        output, mask_result = mask_and_call(
            raw,
            fake_llm,
            known_names=["Куницин Денис Анатольевич"],
        )
        self.assertEqual(len(seen_by_llm), 1)
        self.assertNotIn("Куницин", seen_by_llm[0])
        self.assertNotIn("246111483147", seen_by_llm[0])
        self.assertIn("Куницин Денис Анатольевич", output)
        self.assertIn("246111483147", output)
        self.assertGreaterEqual(mask_result.stats["total"], 2)


class TariffNotificationParserTestCase(unittest.TestCase):
    def test_detects_15_day_rule_violation_like_kunitsin_case(self) -> None:
        # Реальный сценарий Куницина: уведомление подано с нарушением срока на 2 дня (за 13 дней)
        text = (
            "УВЕДОМЛЕНИЕ об изменении тарифов на регулярные перевозки\n"
            "Вх. № 83-1024 от 05.05.2026\n"
            "ИП Куницин Денис Анатольевич (ИНН 246111483147) уведомляет "
            "Министерство транспорта Красноярского края о том, что на межмуниципальном "
            "маршруте № 580/1 новые тарифы вводятся в действие с 18.05.2026 "
            "(повышение с 450 руб. до 520 руб.). Форма по Приказу № 83-9н соблюдена."
        )
        res = analyze_tariff_notification_text(text)

        self.assertEqual(MIN_TARIFF_NOTICE_DAYS, 15)
        self.assertEqual(res.route_numbers, ["580/1"])
        self.assertEqual(res.submission_date, date(2026, 5, 5))
        self.assertEqual(res.effective_date, date(2026, 5, 18))
        self.assertEqual(res.notice_days, 13)
        self.assertEqual(res.shortfall_days, 2)
        self.assertTrue(res.violation_d)
        self.assertEqual(res.old_tariff_rub, 450.0)
        self.assertEqual(res.new_tariff_rub, 520.0)
        self.assertIn("580/1", res.legal_summary)
        self.assertIn("2", res.legal_summary)

    def test_compliant_15_day_notice_has_no_violation(self) -> None:
        text = (
            "Уведомление от 01.05.2026 по форме Приказа № 83-9н.\n"
            "На маршруте № 545/2 и № 555 новые тарифы применяются с 20.05.2026."
        )
        res = analyze_tariff_notification_text(text)

        self.assertEqual(res.route_numbers, ["545/2", "555"])
        self.assertEqual(res.submission_date, date(2026, 5, 1))
        self.assertEqual(res.effective_date, date(2026, 5, 20))
        self.assertEqual(res.notice_days, 19)
        self.assertEqual(res.shortfall_days, 0)
        self.assertFalse(res.violation_d)

    def test_parses_docx_and_supports_masked_llm_fallback(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            docx_path = Path(tmpdir) / "tariff_notice.docx"
            doc = Document()
            doc.add_paragraph("ИП Коваль Владимир Эдмундович, ИНН 240100226524")
            doc.add_paragraph(
                "Прошу учесть изменение стоимости проезда по маршруту № 567/1 "
                "со следующего понедельника (см. устное согласование)."
            )
            doc.save(docx_path)

            llm_inputs: list[str] = []

            def fake_llm_extractor(masked_text: str) -> str:
                llm_inputs.append(masked_text)
                return '{"submission_date": "2026-06-10", "effective_date": "2026-06-18", "route_numbers": ["567/1"]}'

            res = analyze_tariff_notification_file(
                docx_path,
                known_names=["Коваль Владимир Эдмундович"],
                llm_extractor=fake_llm_extractor,
            )

            self.assertEqual(len(llm_inputs), 1)
            self.assertNotIn("Коваль", llm_inputs[0])
            self.assertNotIn("240100226524", llm_inputs[0])
            self.assertTrue(res.used_llm_fallback)
            self.assertEqual(res.notice_days, 8)
            self.assertEqual(res.shortfall_days, 7)
            self.assertTrue(res.violation_d)


if __name__ == "__main__":
    unittest.main()
