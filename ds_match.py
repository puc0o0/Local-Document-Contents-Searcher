"""Exact and approximate phrase matching for normalized document text."""

import re
from typing import NamedTuple


EXACT = 'Exact match'
SIMILAR = 'Similar match'
MATCH_MODES = (EXACT, SIMILAR)


class Match(NamedTuple):
    rank: int
    text: str


def _typo_pattern(phrase):
    """Find one insertion, deletion, substitution, or adjacent transposition."""
    letters = [re.escape(letter) for letter in phrase]
    patterns = []
    for index in range(len(letters)):
        head, tail = ''.join(letters[:index]), ''.join(letters[index + 1:])
        patterns.append(head + '.' + tail)
        if index + 1 < len(letters):
            patterns.append(head + letters[index] + '.' + tail)
            patterns.append(head + letters[index + 1] + letters[index] + ''.join(letters[index + 2:]))
        patterns.append(head + tail)
    return re.compile('|'.join(dict.fromkeys(patterns)))


class PhraseMatcher:
    def __init__(self, phrase, mode):
        self.phrase = phrase
        self.include_similar = mode == SIMILAR
        before = r'(?<!\w)' if re.match(r'\w', phrase[0]) else ''
        after = r'(?!\w)' if re.match(r'\w', phrase[-1]) else ''
        self.whole_phrase = re.compile(before + re.escape(phrase) + after)
        self.compact = phrase.replace(' ', '')
        self.typos = None
        self.seeds = ()
        if self.include_similar and 4 <= len(self.compact) <= 80:
            self.typos = _typo_pattern(self.compact)
            # An adjacent swap can change at most two of these three pieces.
            size = len(self.compact)
            self.seeds = tuple(self.compact[size * i // 3:size * (i + 1) // 3] for i in range(3))

    def find(self, text, whole_cell=False):
        if whole_cell:
            if text == self.phrase:
                return Match(0, text)
        elif found := self.whole_phrase.search(text):
            return Match(0, found.group())
        if not self.include_similar:
            return None

        # Prefer a mere spacing change or partial match to an edited term.
        if self.phrase in text:
            return Match(1, self.phrase)
        compact = text.replace(' ', '')
        offset = compact.find(self.compact)
        if offset >= 0:
            return Match(1, self._fragment(text, compact, offset, offset + len(self.compact)))
        if self.typos and any(seed in compact for seed in self.seeds):
            if found := self.typos.search(compact):
                return Match(2, self._fragment(text, compact, *found.span()))
        return None

    @staticmethod
    def _fragment(text, compact, start, end):
        if len(text) == len(compact):
            return compact[start:end]
        offsets = [index for index, letter in enumerate(text) if letter != ' ']
        return text[offsets[start]:offsets[end - 1] + 1]
