#!/usr/bin/env python3
"""Merge the corrected Grade 3 workbook with authored learning content."""

from __future__ import annotations

import json
from pathlib import Path

import openpyxl


ROOT = Path(__file__).resolve().parents[1]
WORKBOOK = ROOT / "data" / "鲁教版三年级英语上册 单词表V2-修正版.xlsx"
CONTENT = ROOT / "data" / "content.json"
OUTPUT = ROOT / "data" / "grade3.json"

CANONICAL = {
    "I'm (I am)": "I'm",
    "what's (what is)": "what's",
    "he's (he is)": "he's",
    "she's (she is)": "she's",
    "let's (let us)": "let's",
    "it's (it is)": "it's",
    "don't (do not)": "don't",
    "you're (you are)": "you're",
    "isn't (is not)": "isn't",
}

PRONOUNS = {"I", "you", "he", "she", "it", "me", "us", "we", "what", "her"}
DETERMINERS = {"this", "that", "my", "your", "our", "the", "a", "an", "many"}
PREPOSITIONS = {"of", "at", "to", "in", "for", "about", "around"}
CONJUNCTIONS = {"and"}
ADVERBS = {"how", "tomorrow", "too", "so", "now", "here", "else"}
INTERJECTIONS = {
    "hello",
    "hi",
    "goodbye",
    "bye",
    "oh",
    "wow",
    "ha-ha",
    "yes",
    "no",
    "OK",
    "thanks",
    "woof",
    "yeah",
}
ADJECTIVES = {
    "good",
    "fine",
    "nice",
    "small",
    "big",
    "cool",
    "new",
    "long",
    "right",
    "fun",
    "happy",
    "old",
    "ready",
    "great",
    "beautiful",
    "strong",
    "tall",
    "welcome",
}
VERBS = {
    "am",
    "are",
    "is",
    "thank",
    "see",
    "meet",
    "start",
    "look",
    "have",
    "know",
    "put",
    "tidy",
    "make",
    "like",
    "share",
    "love",
    "cook",
    "let",
    "don't",
    "I'm",
    "he's",
    "she's",
    "let's",
    "it's",
    "you're",
    "isn't",
}
CONTRACTIONS = {
    "I'm",
    "what's",
    "he's",
    "she's",
    "let's",
    "it's",
    "don't",
    "you're",
    "isn't",
}
COLOR_WORDS = {
    "red",
    "yellow",
    "orange",
    "white",
    "green",
    "blue",
    "purple",
    "black",
    "brown",
    "pink",
}
NUMBERS = {
    "one",
    "two",
    "three",
    "four",
    "five",
    "six",
    "seven",
    "eight",
    "nine",
    "ten",
}
PHRASES = {
    "How are you?",
    "Good morning!",
    "See you tomorrow.",
    "Nice to meet you.",
    "Good afternoon!",
    "Thanks.",
    "look at",
    "I don't know.",
    "what about",
    "how many",
    "Here you are!",
    "how old",
}

ZH_IN_CONTEXT = {
    "Miss": "女士",
    "hello": "你好",
    "hi": "嗨",
    "how": "怎么",
    "good": "好",
    "fine": "好",
    "and": "和",
    "see": "看见",
    "nice": "美好",
    "to": "到",
    "Mr": "先生",
    "of": "的",
    "the": "这",
    "at": "在",
    "look": "看",
    "no": "不",
    "a": "a",
    "an": "an",
    "around": "周围",
    "about": "关于",
    "what about": "呢",
    "red": "红色",
    "yellow": "黄色",
    "orange": "橙色",
    "white": "白色",
    "green": "绿色",
    "blue": "蓝色",
    "purple": "紫色",
    "black": "黑色",
    "brown": "棕色",
    "pink": "粉色",
    "else": "其他",
    "so": "这么",
    "that": "那",
    "in": "里面",
    "tidy": "整洁",
    "room": "房间",
    "now": "现在",
    "here": "在这里",
    "old": "老",
    "how old": "几岁",
    "count": "数",
    "happy": "快乐",
    "you're": "you're",
    "for": "给",
    "ready": "准备好",
    "we": "我们",
    "welcome": "欢迎的",
    "PE": "体育课",
    "what's": "是什么",
    "he's": "他是",
    "she's": "她是",
    "isn't": "不",
    "cake": "蛋糕",
    "great": "极好",
    "family": "家庭",
    "mother": "妈妈",
    "father": "爸爸",
    "brother": "哥哥",
    "baby": "宝宝",
    "sister": "姐姐",
    "woof": "汪汪",
    "puppy": "小狗",
    "yeah": "是的",
    "grandfather": "祖父",
    "grandmother": "祖母",
    "teacher": "老师",
    "driver": "司机",
    "love": "爱",
}

TRAINING_CAPITALIZE = {"what about"}


def pos_for(word):
    if word in CONTRACTIONS:
        return "phr."
    if word in COLOR_WORDS:
        return "n. & adj."
    if word == "cook":
        return "n."
    if word in PHRASES:
        return "phr."
    if word in PRONOUNS:
        return "pron."
    if word in DETERMINERS:
        return "det."
    if word in PREPOSITIONS:
        return "prep."
    if word in CONJUNCTIONS:
        return "conj."
    if word in ADVERBS:
        return "adv."
    if word in INTERJECTIONS:
        return "interj."
    if word in ADJECTIVES:
        return "adj."
    if word in VERBS:
        return "v."
    if word in NUMBERS:
        return "num."
    return "n."


GROUP_BY_POS = {
    "n.": "noun",
    "v.": "verb",
    "adj.": "adjective",
    "adv.": "adverb",
    "pron.": "pronoun",
    "prep.": "preposition",
    "det.": "determiner",
    "conj.": "conjunction",
    "interj.": "interjection",
    "num.": "number",
    "phr.": "phrase",
    "n. & adj.": "adjective",
}


def load_workbook_units():
    worksheet = openpyxl.load_workbook(WORKBOOK, data_only=True).worksheets[0]
    units = {}
    for unit, source_en, ipa, zh in worksheet.iter_rows(min_row=2, values_only=True):
        canonical = CANONICAL.get(source_en, source_en)
        pos = pos_for(canonical)
        units.setdefault(unit.lower().replace(" ", ""), []).append(
            {
                "sourceEn": source_en,
                "en": canonical,
                "zh": zh,
                "ipa": ipa,
                "pos": pos,
                "group": GROUP_BY_POS[pos],
            }
        )
    return units


def merge_unit(source, authored):
    scene_by_word = {}
    scenes = []
    for scene in authored["scenes"]:
        canonical_words = [CANONICAL.get(word, word) for word in scene["wordEns"]]
        for word in canonical_words:
            if word in scene_by_word:
                raise ValueError(f"{authored['id']}: {word} appears in two scenes")
            scene_by_word[word] = scene["id"]
        scenes.append({**scene, "wordEns": canonical_words})

    words = []
    for word in source[authored["id"]]:
        content = authored["content"].get(word["sourceEn"])
        if not content:
            raise ValueError(f"{authored['id']}: missing content for {word['sourceEn']}")
        if word["en"] not in scene_by_word:
            raise ValueError(f"{authored['id']}: {word['en']} has no scene")
        words.append(
            {
                **word,
                "zhInContext": ZH_IN_CONTEXT.get(
                    word["en"],
                    word["zh"].split("；", 1)[0],
                ),
                "sceneId": scene_by_word[word["en"]],
                "trainingSentence": content[0],
                "trainingZh": content[1],
                "trainingCapitalize": word["en"] in TRAINING_CAPITALIZE,
                "acceptanceSentence": content[2],
                "acceptanceZh": content[3],
            }
        )

    extra = set(authored["content"]) - {word["sourceEn"] for word in source[authored["id"]]}
    if extra:
        raise ValueError(f"{authored['id']}: extra content {sorted(extra)}")
    return {
        "id": authored["id"],
        "title": authored["title"],
        "titleZh": authored["titleZh"],
        "words": words,
        "scenes": scenes,
    }


def main():
    authored = json.loads(CONTENT.read_text(encoding="utf-8"))
    workbook_units = load_workbook_units()
    result = {
        "version": authored["version"],
        "grade": authored["grade"],
        "volume": authored["volume"],
        "publisher": authored["publisher"],
        "units": [
            merge_unit(workbook_units, unit)
            for unit in authored["units"]
        ],
    }
    OUTPUT.write_text(
        json.dumps(result, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    print(
        json.dumps(
            {
                "output": str(OUTPUT),
                "counts": {
                    unit["id"]: len(unit["words"])
                    for unit in result["units"]
                },
            },
            ensure_ascii=False,
        )
    )


if __name__ == "__main__":
    main()
