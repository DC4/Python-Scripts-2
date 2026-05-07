# -*- coding: utf-8 -*-
"""
Created on Wed Apr  9 22:03:28 2025

@author: 1510806
"""

# https://stackoverflow.com/questions/15173225/calculate-cosine-similarity-given-2-sentence-strings

import math
import re
from collections import Counter

WORD = re.compile(r"\w+")


def get_cosine(vec1, vec2):
    intersection = set(vec1.keys()) & set(vec2.keys())
    numerator = sum([vec1[x] * vec2[x] for x in intersection])

    sum1 = sum([vec1[x] ** 2 for x in list(vec1.keys())])
    sum2 = sum([vec2[x] ** 2 for x in list(vec2.keys())])
    denominator = math.sqrt(sum1) * math.sqrt(sum2)

    if not denominator:
        return 0.0
    else:
        return float(numerator) / denominator


def text_to_vector(text):
    words = WORD.findall(text)
    return Counter(words)


text1 = "This is a foo bar sentence ."
text2 = "This sentence is similar to a foo bar sentence ."

text1 = "cpe:2.3:a:smartbear:zephyr_enterprise:*:*:*:*:*:*:*:*"
text2 = "cpe:2.3:a:smartbear:zephyr_enterprise:7.15.0:*:*:*:*:*:*:* (Official)"

vector1 = text_to_vector(text1)
vector2 = text_to_vector(text2)

cosine = get_cosine(vector1, vector2)

print("Cosine:", cosine)