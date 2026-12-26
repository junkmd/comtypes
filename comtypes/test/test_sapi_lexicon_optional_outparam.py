"""Probe `[out, optional]` with an integer default against SAPI.

`ISpeechLexicon.GetWords` in the Windows Speech Object Library has
`(['out', 'optional'], POINTER(c_int), 'GenerationId', 0)`. On `main`,
the integer default stays in `paramflags`, so the call fails with
`TypeError` instead of returning the generation id.
"""

import re
import unittest
from pathlib import Path

from comtypes.client import CreateObject


def _probe_sapi() -> bool:
    try:
        CreateObject("SAPI.SpLexicon")
    except Exception as err:  # noqa: BLE001 - availability probe
        print(f"SAPI probe: SpLexicon unusable: {err!r}")
        return False
    print("SAPI probe: SpLexicon available")
    return True


SAPI_AVAILABLE = _probe_sapi()


def _print_getwords_spec() -> None:
    try:
        from comtypes.gen import SpeechLib

        print(f"SpeechLib module: {SpeechLib.__file__}")
        for generated in sorted(Path(SpeechLib.__file__).parent.glob("*.py")):
            source = generated.read_text(encoding="utf-8", errors="replace")
            if "GenerationId" not in source:
                continue
            for match in re.finditer(
                r"^.*\['out', 'optional'\].*GenerationId.*$", source, re.MULTILINE
            ):
                print(f"{generated.name}: {match.group(0).strip()}")
    except Exception as err:  # noqa: BLE001 - probe output only
        print(f"SpeechLib generated spec unavailable: {err!r}")


@unittest.skipUnless(SAPI_AVAILABLE, "Requires the Windows Speech Object Library.")
class TestGetWords(unittest.TestCase):
    def test_get_words_generation_id(self):
        lexicon = CreateObject("SAPI.SpLexicon")
        _print_getwords_spec()
        generation_id, words = lexicon.GetWords()
        print(f"GetWords returned generation_id={generation_id!r}, words={words!r}")
        self.assertIsInstance(generation_id, int)
        self.assertIsNotNone(words)


if __name__ == "__main__":
    unittest.main()
