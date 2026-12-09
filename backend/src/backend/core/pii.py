import re
from dataclasses import dataclass, field
from typing import Callable, Optional


@dataclass
class PiiMaskResult:
    """Результат маскирования персональных данных перед передачей во внешнюю LLM."""

    masked_text: str
    mapping: dict[str, str]
    stats: dict[str, int] = field(default_factory=dict)


class PiiMasker:
    """Детерминированная прослойка маскирования ПДн (п. 9 ТЗ) и обратной подстановки."""

    _EMAIL_RE = re.compile(r"\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}\b")
    _PHONE_RE = re.compile(
        r"(?:\+7|8)\s*[\(\-]?\s*\d{3}\s*[\)\-]?\s*\d{3}[\s\-]?\d{2}[\s\-]?\d{2}"
        r"|\(\d{3,4}\)\s*\d{2,3}[\s\-]?\d{2}[\s\-]?\d{2}"
    )
    _ADDRESS_RE = re.compile(
        r"(?:\b\d{6}\s*,\s*[^\n;]+?|"
        r"\bКрасноярский\s+край\s*,\s*[^\n;]+?)"
        r"(?=(?:,\s*(?:тел|телефон|e-mail|email|эл\.|инн|огрн)\b|(?<=\d)\.\s+[А-ЯЁA-Z]|\n|$))",
        flags=re.IGNORECASE,
    )
    _OGRN_RE = re.compile(r"(?<!\d)\d{15}(?!\d)|(?<!\d)\d{13}(?!\d)")
    _INN_RE = re.compile(r"(?<!\d)\d{12}(?!\d)|(?<!\d)\d{10}(?!\d)")
    _IP_FIO_FULL_RE = re.compile(
        r"(?<=\bИндивидуальный предприниматель\s)([А-ЯЁ][а-яё\-]+\s+[А-ЯЁ][а-яё\-]+\s+[А-ЯЁ][а-яё\-]+)"
        r"|(?<=\bИП\s)([А-ЯЁ][а-яё\-]+\s+[А-ЯЁ][а-яё\-]+\s+[А-ЯЁ][а-яё\-]+)"
        r"|(?<=\bИП\s)([А-ЯЁ][а-яё\-]+\s+[А-ЯЁ]\.\s*[А-ЯЁ]\.)",
    )

    def __init__(self, known_names: Optional[list[str]] = None) -> None:
        self.known_names = [n.strip() for n in (known_names or []) if n and n.strip()]

    @staticmethod
    def _stem_word(word: str) -> str:
        """Грубая основа русского слова для перехвата косвенных падежей ФИО."""
        clean = word.strip().rstrip(".")
        if len(clean) <= 4:
            return re.escape(clean)
        # Отсекаем до 2 конечных символов (окончания -а/-у/-ом/-ой/-е/-и/-я)
        stem = clean[:-2] if len(clean) >= 6 else clean[:-1]
        return re.escape(stem) + r"[а-яёА-ЯЁ]{0,4}"

    def _build_known_name_patterns(self) -> list[re.Pattern[str]]:
        patterns: list[re.Pattern[str]] = []
        for full_name in self.known_names:
            parts = [p for p in re.split(r"\s+", full_name) if p]
            if len(parts) >= 3:
                # Полное ФИО в любом падеже: 'Сергеева Михаила Александровича'
                full_pat = r"\b" + r"\s+".join(self._stem_word(p) for p in parts[:3]) + r"\b"
                patterns.append(re.compile(full_pat, flags=re.IGNORECASE))
                # Фамилия + инициалы: 'Сергеева М.А.'
                init_pat = (
                    r"\b"
                    + self._stem_word(parts[0])
                    + rf"\s+{re.escape(parts[1][0])}\.\s*{re.escape(parts[2][0])}\."
                )
                patterns.append(re.compile(init_pat, flags=re.IGNORECASE))
            elif parts:
                patterns.append(re.compile(r"\b" + self._stem_word(parts[0]) + r"\b", flags=re.IGNORECASE))
        return patterns

    def mask(self, text: str) -> PiiMaskResult:
        """Заменяет персональные данные в тексте на обратимые токены [FIO_1], [INN_1], ..."""
        mapping: dict[str, str] = {}
        reverse: dict[str, str] = {}
        counters: dict[str, int] = {}

        def _register(kind: str, original: str) -> str:
            if original in reverse:
                return reverse[original]
            counters[kind] = counters.get(kind, 0) + 1
            token = f"[{kind}_{counters[kind]}]"
            mapping[token] = original
            reverse[original] = token
            return token

        def _sub_pattern(current: str, pattern: re.Pattern[str], kind: str) -> str:
            def _repl(match: re.Match[str]) -> str:
                # Не трогаем уже замаскированные токены
                val = match.group(0)
                if val.startswith("[") and val.endswith("]"):
                    return val
                return _register(kind, val)

            return pattern.sub(_repl, current)

        masked = text
        # 1. Контакты (e-mail, телефоны)
        masked = _sub_pattern(masked, self._EMAIL_RE, "EMAIL")
        masked = _sub_pattern(masked, self._PHONE_RE, "PHONE")
        # 2. Почтовые адреса
        masked = _sub_pattern(masked, self._ADDRESS_RE, "ADDRESS")
        # 3. ОГРН/ОГРНИП (13/15 цифр) раньше ИНН (10/12 цифр)
        masked = _sub_pattern(masked, self._OGRN_RE, "OGRN")
        masked = _sub_pattern(masked, self._INN_RE, "INN")
        # 4. Известные ФИО (включая косвенные падежи)
        for pat in self._build_known_name_patterns():
            masked = _sub_pattern(masked, pat, "FIO")
        # 5. Произвольные ФИО после ИП / Индивидуальный предприниматель
        masked = _sub_pattern(masked, self._IP_FIO_FULL_RE, "FIO")

        stats = dict(counters)
        stats["total"] = sum(counters.values())
        return PiiMaskResult(masked_text=masked, mapping=mapping, stats=stats)

    @staticmethod
    def unmask(text: str, mapping: dict[str, str]) -> str:
        """Восстанавливает исходные ПДн по словарю подстановок."""
        restored = text
        for token in sorted(mapping.keys(), key=len, reverse=True):
            restored = restored.replace(token, mapping[token])
        return restored


def mask_and_call(
    text: str,
    llm_fn: Callable[[str], str],
    *,
    known_names: Optional[list[str]] = None,
) -> tuple[str, PiiMaskResult]:
    """Безопасно вызывает внешнюю LLM-функцию: маскирует ПДн до вызова и восстанавливает в ответе."""
    masker = PiiMasker(known_names=known_names)
    mask_result = masker.mask(text)
    raw_response = llm_fn(mask_result.masked_text)
    restored_response = masker.unmask(raw_response, mask_result.mapping)
    return restored_response, mask_result
