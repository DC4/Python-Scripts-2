# -*- coding: utf-8 -*-
"""
Created on Wed Apr  9 22:23:10 2025

@author: 1510806
"""

import textdistance

C1 = "cpe:2.3:a:smartbear:zephyr_enterprise:*:*:*:*:*:*:*:*"
C2 = "cpe:2.3:a:smartbear:zephyr_enterprise:7.15.0:*:*:*:*:*:*:* (Official)"

print (textdistance.hamming.normalized_similarity(C1, C2))