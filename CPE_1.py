# -*- coding: utf-8 -*-
"""
Created on Wed Apr  9 22:13:50 2025

@author: 1510806
"""

from difflib import SequenceMatcher

def similar(a, b):
    #return SequenceMatcher(None, a, b).ratio()
    print (SequenceMatcher(None, a, b).ratio())


similar("cpe:2.3:a:smartbear:zephyr_enterprise:*:*:*:*:*:*:*:*","cpe:2.3:a:smartbear:zephyr_enterprise:7.15.0:*:*:*:*:*:*:* (Official)")
