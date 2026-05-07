# -*- coding: utf-8 -*-
"""
Created on Wed Apr  9 22:20:24 2025

@author: 1510806
"""

import nltk
from nltk.translate import bleu
from nltk.translate.bleu_score import SmoothingFunction
smoothie = SmoothingFunction().method4

C1='Text'
C2='Best'

C1 = "cpe:2.3:a:smartbear:zephyr_enterprise:*:*:*:*:*:*:*:*"
C2 = "cpe:2.3:a:smartbear:zephyr_enterprise:7.15.0:*:*:*:*:*:*:* (Official)"

print('BLEUscore:',bleu([C1], C2, smoothing_function=smoothie))

