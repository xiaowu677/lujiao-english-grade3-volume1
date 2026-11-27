import json
import re
import unittest
from pathlib import Path

import openpyxl


ROOT = Path(__file__).resolve().parents[1]
DATA_PATH = ROOT / "data" / "grade3.json"
WORKBOOK_PATH = ROOT / "data" / "鲁教版三年级英语上册 单词表V2-修正版.xlsx"

EXPECTED_COUNTS = {
    "unit1": 30,
    "unit2": 18,
    "unit3": 34,
    "unit4": 28,
    "unit5": 21,
    "unit6": 31,
    "unit7": 24,
}


class Grade3DataTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.data = json.loads(DATA_PATH.read_text(encoding="utf-8"))
        worksheet = openpyxl.load_workbook(WORKBOOK_PATH, data_only=True).worksheets[0]
        cls.rows = list(worksheet.iter_rows(min_row=2, values_only=True))
        cls.by_unit = {}
        for row in cls.rows:
            cls.by_unit.setdefault(row[0].lower().replace(" ", ""), []).append(row)

    def test_units_and_words_match_v2_in_order(self):
        self.assertEqual(
            [unit["id"] for unit in self.data["units"]],
            list(EXPECTED_COUNTS),
        )
        self.assertEqual(len(self.rows), 186)
        for unit in self.data["units"]:
            source = self.by_unit[unit["id"]]
            self.assertEqual(len(unit["words"]), EXPECTED_COUNTS[unit["id"]])
            self.assertEqual(
                [word["sourceEn"] for word in unit["words"]],
                [row[1] for row in source],
            )
            for actual, row in zip(unit["words"], source):
                self.assertEqual(actual["zh"], row[3])
                self.assertEqual(actual["ipa"], row[2])

    def test_every_word_has_complete_learning_content(self):
        all_english = []
        training_sentences = set()
        acceptance_sentences = set()
        for unit in self.data["units"]:
            for word in unit["words"]:
                all_english.append(word["en"])
                for field in (
                    "en",
                    "zh",
                    "ipa",
                    "pos",
                    "group",
                    "sceneId",
                    "trainingSentence",
                    "trainingZh",
                    "acceptanceSentence",
                    "acceptanceZh",
                ):
                    self.assertTrue(word[field], f"{unit['id']} {word['sourceEn']} {field}")
                self.assertEqual(word["trainingSentence"].count("{{word}}"), 1)
                self.assertEqual(word["acceptanceSentence"].count("{{word}}"), 1)
                self.assertEqual(word["acceptanceZh"].count("{{word}}"), 1)
                self.assertNotEqual(
                    word["trainingSentence"],
                    word["acceptanceSentence"],
                )
                training_sentences.add(word["trainingSentence"])
                acceptance_sentences.add(word["acceptanceSentence"])
        self.assertEqual(len(all_english), 186)
        self.assertEqual(len(set(all_english)), 186)
        self.assertEqual(len(training_sentences), 186)
        self.assertEqual(len(acceptance_sentences), 186)

    def test_four_unique_stories_cover_each_unit_exactly_once(self):
        for unit in self.data["units"]:
            expected = {word["en"] for word in unit["words"]}
            self.assertEqual(len(unit["scenes"]), 4)
            scene_words = [
                word
                for scene in unit["scenes"]
                for word in scene["wordEns"]
            ]
            self.assertEqual(len(scene_words), len(set(scene_words)))
            self.assertEqual(set(scene_words), expected)
            for scene in unit["scenes"]:
                for field in ("title", "subtitle", "story", "storyZh"):
                    self.assertTrue(scene[field].strip())
                story = scene["story"].lower()
                for word in scene["wordEns"]:
                    self.assertRegex(
                        story,
                        rf"(?<![a-z]){re.escape(word.lower())}(?![a-z])",
                        f"{unit['id']} scene {scene['id']} missing word {word}",
                    )
            for word in unit["words"]:
                scene = next(
                    scene
                    for scene in unit["scenes"]
                    if word["en"] in scene["wordEns"]
                )
                self.assertEqual(word["sceneId"], scene["id"])


if __name__ == "__main__":
    unittest.main()
