import io
import os
import re
import json
import time
import math
import zipfile
from datetime import datetime
from concurrent.futures import ThreadPoolExecutor, as_completed

import streamlit as st

st.set_page_config(page_title="Feeder Fleet KM & Cost Report", layout="wide")

try:
    import numpy as np
    import pandas as pd
    import requests
    from requests.adapters import HTTPAdapter
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.formatting.rule import CellIsRule
except ImportError as _imp_err:
    st.error(
        f"Missing Python package: `{_imp_err.name}`. "
        "Please make sure `requirements.txt` contains: streamlit, pandas, numpy, openpyxl, requests."
    )
    st.stop()

CACHE_FILE = "route_distance_cache.json"
GEO_CACHE_FILE = "office_geocode_cache.json"
CACHE_VERSION = 2
ROAD_EST_FACTOR = 1.28

TYPE_NORMALIZE = {
    "COLOADER": "CO-LOADER",
    "MCDFEEDER": "MCD-FEEDER",
    "MCDREGIONALLH": "MCD-REGIONAL LH",
    "OFD": "OFD",
    "PICKUP": "PICKUP",
}
TARGET_TYPES = set(TYPE_NORMALIZE.values())
MCD_TYPES = {"MCD-FEEDER", "MCD-REGIONAL LH"}

# Verified overrides for corrupted coordinates in OfficeMaster.xlsx
# (YNRH had lat 62.92, ZKPH had Varanasi coords, DDNS had Agra coords)
COORD_OVERRIDES = {
    "YNRH": (30.1290, 77.2674),
    "ZKPH": (30.6425, 76.8173),
    "DDNS": (30.3165, 78.0322),
}

# Codes whose old cached legs must be invalidated if loading a v1 cache
STALE_FIX_CODES = {
    "YNRH", "ZKPH", "DDNS", "ZRASF", "PDYH", "DELPG", "MUMH", "BKLH",
    "SXRSH", "SJPB", "GGNRCH", "MUMDAH", "NDAPH2", "AGRH", "BTDH",
}

# Verified offline coordinates for ALL missing-coord OfficeMaster codes,
# ALL Ro & Branch list codes not in OfficeMaster, and ALL extra MCD hub codes.
# Guarantees instant 0ms resolution with zero Nominatim timeouts on Streamlit Cloud.
BUILTIN_HUB_COORDS = {
    # OfficeMaster blank-coord codes with no same-city valid office
    "SMLH": (31.1048, 77.1734),     # Shimla, HP
    "GDMH": (23.0753, 70.1337),     # Gandhidham, GJ
    "TVLAH": (9.3835, 76.5741),     # Thiruvalla, KL
    "KRMNB": (18.4386, 79.1288),    # Karimnagar, TS
    "NZMDH": (18.6725, 78.0941),    # Nizamabad, TS
    "NSKH": (19.9975, 73.7898),     # Nashik, MH
    "SOLH": (17.6599, 75.9064),     # Solapur, MH
    "PNPH": (29.3909, 76.9635),     # Panipat, HR
    "PNQCH": (18.7606, 73.8636),    # Chakan / Khed, Pune, MH
    "KARADH": (17.2899, 74.1818),   # Karad, MH
    "AHNRH": (19.0948, 74.7480),    # Ahilyanagar, MH
    "TRPH1": (11.1085, 77.3411),    # Tiruppur, TN
    "BRGH": (26.8147, 75.5469),     # Bagru, RJ
    "BGHB": (28.6928, 76.9355),     # Bahadurgarh, HR
    "BLSRB": (21.4934, 86.9135),    # Baleshwar, OD
    "KRNLB": (15.8281, 78.0373),    # Kurnool, AP
    "DHULE": (20.9042, 74.7749),    # Dhule, MH
    "GNTRS": (16.3067, 80.4365),    # Guntur, AP
    "SSBD": (17.2403, 78.4294),     # Shamshabad Airport, TS
    "AZMB": (26.0739, 83.1859),     # Azamgarh, UP
    "TPTSB": (13.6288, 79.4192),    # Chandragiri / Tirupati, AP
    "ALPZB": (9.4981, 76.3388),     # Alappuzha, KL
    "LTRB": (18.4088, 76.5604),     # Latur, MH
    "KLMHB": (8.8932, 76.6141),     # Kollam, KL

    # Ro & Branch list codes NOT in OfficeMaster
    "AGRH": (27.2095, 77.9686),     # Agra (matches AGR1)
    "AGTLH": (23.8315, 91.2868),    # Agartala, TR
    "AKLH": (20.7002, 77.0082),     # Akola, MH
    "ALWH": (27.5530, 76.6346),     # Alwar, RJ
    "AMVH": (20.9374, 77.7796),     # Amravati, MH
    "BDRKSF": (21.0574, 86.4963),   # Bhadrak, OD
    "BEEDSF": (18.9891, 75.7601),   # Beed, MH
    "BEHH": (27.8897, 76.2800),     # Behror, RJ
    "BGHH": (28.6928, 76.9355),     # Bahadurgarh, HR
    "BGPSF": (25.2425, 86.9842),    # Bhagalpur, BR
    "BHIWSF1": (28.7975, 76.1322),  # Bhiwani, HR
    "BHLH": (25.3407, 74.6313),     # Bhilwara, RJ
    "BKNH": (28.0229, 73.3119),     # Bikaner, RJ
    "BLPSF": (23.6687, 87.6828),    # Bolpur, WB
    "BMTH": (18.1517, 74.5777),     # Baramati, MH
    "BNSHH": (23.5461, 74.4350),    # Banswara, RJ
    "BRMSF1": (24.0983, 88.2683),   # Baharampur, WB
    "BSTSF": (26.8140, 82.7630),    # Basti, UP
    "BTDH": (30.2110, 74.9455),     # Bathinda, PB
    "CGSRSF": (26.2248, 91.6825),   # Changsari, AS
    "COKSF1": (9.6838, 76.3360),    # Cherthala, KL
    "DELHO": (28.6366, 77.1422),    # Delhi Naraina HO
    "DELNJH": (28.6090, 76.9798),   # Najafgarh, DL
    "ECILSF": (17.4691, 78.5724),   # ECIL, Hyderabad, TS
    "FIZSF": (27.1591, 78.3957),    # Firozabad, UP
    "GNDSF": (27.1340, 81.9619),    # Gonda, UP
    "JALGH": (21.0077, 75.5626),    # Jalgaon, MH
    "JALNAH": (19.8347, 75.8816),   # Jalna, MH
    "JNDSF1": (29.3160, 76.3150),   # Jind, HR
    "KASH": (29.2104, 78.9619),     # Kashipur, UK
    "KHPH": (18.7867, 73.3458),     # Khopoli, MH
    "KHSH": (18.3446, 73.8501),     # Khed Shivapur, Pune, MH
    "KLCHRH": (9.9742, 76.4730),    # Kolenchery, KL
    "KLMH": (8.8932, 76.6141),      # Kollam, KL
    "KNDLH": (18.0600, 74.0200),    # Khandala (Satara), MH
    "KNDRSF": (17.4600, 78.3620),   # Kondapur, Hyderabad, TS
    "KNPLYH": (9.0543, 76.5356),    # Karunagappally, KL
    "KTMGM": (10.0596, 76.6258),    # Kothamangalam, KL
    "KYKLMH": (9.1725, 76.5015),    # Kayamkulam, KL
    "LTRH": (18.4088, 76.5604),     # Latur, MH
    "MRTAS": (28.9845, 77.7064),    # Meerut, UP
    "MVTPAH": (9.9894, 76.5790),    # Muvattupuzha, KL
    "MVTSF": (9.8658, 76.5977),     # Koothattukulam, KL
    "NDDH": (19.1383, 77.3210),     # Nanded, MH
    "PALISF": (25.7711, 73.3234),   # Pali, RJ
    "PHGH": (31.2240, 75.7708),     # Phagwara, PB
    "PNQ72": (18.6061, 73.7192),    # Marunji, Pune, MH
    "PNQFG": (18.4960, 73.9630),    # Fursungi, Pune, MH
    "PNQJH": (18.2762, 74.1604),    # Jejuri, Pune, MH
    "PNQKK": (18.4148, 74.5162),    # Kurkumbh, Pune, MH
    "PNQLH": (18.7557, 73.4091),    # Lonavala, MH
    "PNQMCR": (19.0040, 73.9438),   # Manchar, Pune, MH
    "PRBNH": (19.2608, 76.7748),    # Parbhani, MH
    "PRDSSF": (17.4411, 78.4867),   # Paradise, Secunderabad, TS
    "PTAH": (9.2648, 76.7870),      # Pathanamthitta, KL
    "PTQH": (32.2643, 75.6421),     # Pathankot, PB
    "PYNRH": (12.0956, 75.2030),    # Payyannur, KL
    "RKSH": (30.0869, 78.2676),     # Rishikesh, UK
    "RYGH": (19.1712, 83.4163),     # Rayagada, OD
    "SGNSF": (29.9038, 73.8772),    # Sri Ganganagar, RJ
    "SIKRH": (27.6094, 75.1399),    # Sikar, RJ
    "SILSF": (20.2737, 73.0169),    # Silvassa, DN
    "SLPSF": (26.2648, 82.0727),    # Sultanpur, UP
    "STRAH": (17.6805, 74.0183),    # Satara, MH
    "SXRS": (34.0837, 74.7973),     # Srinagar, JK
    "TDPCH": (9.8490, 76.9700),     # Cheruthoni, Idukki, KL
    "TVLH": (8.7139, 77.7567),      # Tirunelveli, TN
    "WALISP": (17.0484, 74.2624),   # Islampur-Walwa, MH
    "YVMSF": (20.3888, 78.1204),    # Yavatmal, MH
    "ZRASF": (9.8863, 77.0338),     # Kerala Idukki corridor approx (between ADIH & KTPNAH)

    # Extra MCD alias / hub codes
    "ALPYH": (9.4981, 76.3388),     # Alappuzha, KL
    "AROH": (9.8749, 76.3065),      # Aroor, KL
    "COKH1": (10.0130, 76.2913),    # Kochi, KL (matches COKH)
    "DELCK": (28.6506, 77.2303),    # Chandni Chowk, DL
    "DELGB": (28.6476, 77.2189),    # G.B. Road / Central Delhi (adjacent to DELPG/DELJWNH)
    "HNJHV": (18.5913, 73.7389),    # Hinjewadi, Pune, MH
    "JPRHV": (26.9124, 75.7873),    # Jaipur, RJ
    "LKOTPVB": (26.7915, 80.8969),  # Transport Nagar, Lucknow, UP
    "PATVB": (25.6016, 85.1908),    # Patna, BR
    "SHIRH": (18.1333, 73.9833),    # Shirwal, MH (between KNDLH & PNQHWH)
    "WRGLSF": (17.9689, 79.5941),   # Warangal, TS
    "AMBVH": (30.3414, 76.8366),    # Ambala Virtual Hub (matches AMBH)
    "Q10059": (19.6200, 85.0800),   # NH-16 corridor approx (BAMB -> BBSH, 2 rows)
    "Q10022": (19.8500, 85.3500),   # NH-16 corridor approx (BAMB -> BBSH, 2 rows)
    "Q10025": (20.1000, 85.6200),   # NH-16 corridor approx (BAMB -> BBSH, 2 rows)
}

CORRIDOR_APPROX_CODES = {"ZRASF", "Q10022", "Q10025", "Q10059"}

RO_TO_ZONE_FALLBACK = {
    "AMDRO": "WEST", "BBSRO": "EAST", "BHORO": "WEST", "BLRRO": "SOUTH",
    "CCURO": "EAST", "CHIRO": "SOUTH", "COKRO": "SOUTH", "DELRO": "NORTH",
    "GAURO": "EAST", "HPJRO": "NORTH", "HRYRO": "NORTH", "HYDRO": "SOUTH",
    "JPRRO": "NORTH", "LKORO": "NORTH", "MAHRO": "WEST", "MUMRO": "WEST",
    "NGPRO": "WEST", "PATRO": "EAST", "UPWRO": "NORTH",
}

DEFAULT_BRANCH_RO_ZONE = {
    "ADIH": ("COKRO", "SOUTH"), "AGR1": ("LKORO", "NORTH"), "AGRH": ("LKORO", "NORTH"), "AGTLH": ("GAURO", "EAST"),
    "AHNRH": ("MAHRO", "WEST"), "AJMH": ("JPRRO", "NORTH"), "AKLH": ("NGPRO", "WEST"), "ALGH": ("UPWRO", "NORTH"),
    "ALPZB": ("COKRO", "SOUTH"), "ALWH": ("JPRRO", "NORTH"), "ALYH": ("COKRO", "SOUTH"), "AMBH": ("HRYRO", "NORTH"),
    "AMDH": ("AMDRO", "WEST"), "AMDKKH": ("AMDRO", "WEST"), "AMDSAT": ("AMDRO", "WEST"), "AMVH": ("NGPRO", "WEST"),
    "ANDH": ("AMDRO", "WEST"), "ANGH": ("BBSRO", "EAST"), "ANKH": ("AMDRO", "WEST"), "ASNH": ("CCURO", "EAST"),
    "ASRH": ("HPJRO", "NORTH"), "ATLH": ("COKRO", "SOUTH"), "AZMB": ("LKORO", "NORTH"), "BAMB": ("BBSRO", "EAST"),
    "BANDH": ("MUMRO", "WEST"), "BARAH": ("CCURO", "EAST"), "BBSH": ("BBSRO", "EAST"), "BDIH": ("HPJRO", "NORTH"),
    "BDQH": ("AMDRO", "WEST"), "BDRKSF": ("BBSRO", "EAST"), "BEEDSF": ("MAHRO", "WEST"), "BEHH": ("JPRRO", "NORTH"),
    "BGHB": ("HRYRO", "NORTH"), "BGHH": ("HRYRO", "NORTH"), "BGMH": ("BLRRO", "SOUTH"), "BGPSF": ("PATRO", "EAST"),
    "BHIWSF1": ("HRYRO", "NORTH"), "BHLH": ("JPRRO", "NORTH"), "BHOH": ("BHORO", "WEST"), "BHRSFH": ("PATRO", "EAST"),
    "BKLH": ("AMDRO", "WEST"), "BKNH": ("JPRRO", "NORTH"), "BLPSF": ("CCURO", "EAST"), "BLR110": ("BLRRO", "SOUTH"),
    "BLR111": ("BLRRO", "SOUTH"), "BLR136": ("BLRRO", "SOUTH"), "BLR202": ("BLRRO", "SOUTH"), "BLR230": ("BLRRO", "SOUTH"),
    "BLRDH": ("BLRRO", "SOUTH"), "BLREH": ("BLRRO", "SOUTH"), "BLRH": ("BLRRO", "SOUTH"), "BLRHBR": ("BLRRO", "SOUTH"),
    "BLRNK": ("BLRRO", "SOUTH"), "BLRPYH": ("BLRRO", "SOUTH"), "BLRSH": ("BLRRO", "SOUTH"), "BLRYNK": ("BLRRO", "SOUTH"),
    "BLSPH": ("HPJRO", "NORTH"), "BLSRB": ("BBSRO", "EAST"), "BLYH": ("UPWRO", "NORTH"), "BMLH": ("DELRO", "NORTH"),
    "BMTH": ("MAHRO", "WEST"), "BNSHH": ("JPRRO", "NORTH"), "BOKH": ("PATRO", "EAST"), "BRGH": ("JPRRO", "NORTH"),
    "BRMSF1": ("CCURO", "EAST"), "BSTSF": ("LKORO", "NORTH"), "BTDH": ("HPJRO", "NORTH"), "BVNRH": ("AMDRO", "WEST"),
    "BWDH": ("JPRRO", "NORTH"), "BWNB": ("CCURO", "EAST"), "BWNDH": ("MUMRO", "WEST"), "BWNDLH": ("MUMRO", "WEST"),
    "CCUD": ("CCURO", "EAST"), "CCUDUNH": ("CCURO", "EAST"), "CCUGAH": ("CCURO", "EAST"), "CCUH": ("CCURO", "EAST"),
    "CCUHZH": ("CCURO", "EAST"), "CCUSH": ("CCURO", "EAST"), "CCUTLH": ("CCURO", "EAST"), "CGSRSF": ("GAURO", "EAST"),
    "CHIAMB": ("CHIRO", "SOUTH"), "CHIGUIV": ("CHIRO", "SOUTH"), "CHIH": ("CHIRO", "SOUTH"), "CHIKH": ("CHIRO", "SOUTH"),
    "CHIPAR": ("CHIRO", "SOUTH"), "CHIPRG": ("CHIRO", "SOUTH"), "CHITHA": ("CHIRO", "SOUTH"), "CHITL": ("CHIRO", "SOUTH"),
    "CJBCB": ("CHIRO", "SOUTH"), "CJBH": ("CHIRO", "SOUTH"), "CLTH": ("COKRO", "SOUTH"), "COKAP": ("COKRO", "SOUTH"),
    "COKH": ("COKRO", "SOUTH"), "COKSF1": ("COKRO", "SOUTH"), "CPNH": ("MAHRO", "WEST"), "CTKH": ("BBSRO", "EAST"),
    "DDNS": ("UPWRO", "NORTH"), "DDNSQH": ("UPWRO", "NORTH"), "DELAP": ("DELRO", "NORTH"), "DELAPH": ("DELRO", "NORTH"),
    "DELCPH": ("DELRO", "NORTH"), "DELDGP": ("DELRO", "NORTH"), "DELGTK": ("DELRO", "NORTH"), "DELHO": ("DELRO", "NORTH"),
    "DELJPH": ("DELRO", "NORTH"), "DELJWNH": ("DELRO", "NORTH"), "DELKAM": ("DELRO", "NORTH"), "DELNJH": ("DELRO", "NORTH"),
    "DELNRNB": ("DELRO", "NORTH"), "DELOKH": ("DELRO", "NORTH"), "DELPG": ("DELRO", "NORTH"), "DELPV": ("DELRO", "NORTH"),
    "DELRITH": ("DELRO", "NORTH"), "DELSDH": ("DELRO", "NORTH"), "DELSVN": ("DELRO", "NORTH"), "DELTYH": ("DELRO", "NORTH"),
    "DELVKH": ("DELRO", "NORTH"), "DGLH": ("CHIRO", "SOUTH"), "DGPS": ("CCURO", "EAST"), "DHULE": ("MAHRO", "WEST"),
    "DNBH": ("PATRO", "EAST"), "DVEH": ("BLRRO", "SOUTH"), "ECILSF": ("HYDRO", "SOUTH"), "ERDH": ("CHIRO", "SOUTH"),
    "FBDH": ("DELRO", "NORTH"), "FIZSF": ("LKORO", "NORTH"), "FZBH": ("LKORO", "NORTH"), "GAH": ("PATRO", "EAST"),
    "GAUH": ("GAURO", "EAST"), "GCBLB": ("HYDRO", "SOUTH"), "GDMH": ("AMDRO", "WEST"), "GGNH": ("DELRO", "NORTH"),
    "GGNRCH": ("DELRO", "NORTH"), "GKPB": ("LKORO", "NORTH"), "GNDSF": ("LKORO", "NORTH"), "GNRH": ("AMDRO", "WEST"),
    "GNTRS": ("HYDRO", "SOUTH"), "GOAH": ("MAHRO", "WEST"), "GOAMAR": ("MAHRO", "WEST"), "GWLH": ("BHORO", "WEST"),
    "GZBH": ("UPWRO", "NORTH"), "HALDH": ("UPWRO", "NORTH"), "HBLH": ("BLRRO", "SOUTH"), "HGLDNH": ("CCURO", "EAST"),
    "HGLH": ("CCURO", "EAST"), "HLDH": ("CCURO", "EAST"), "HMPS": ("HPJRO", "NORTH"), "HOSURH": ("BLRRO", "SOUTH"),
    "HOWDG": ("CCURO", "EAST"), "HOWH": ("CCURO", "EAST"), "HRDH": ("UPWRO", "NORTH"), "HSNH": ("BLRRO", "SOUTH"),
    "HSRH": ("HRYRO", "NORTH"), "HYDB": ("HYDRO", "SOUTH"), "HYDBPH": ("HYDRO", "SOUTH"), "HYDH": ("HYDRO", "SOUTH"),
    "HYDHD": ("HYDRO", "SOUTH"), "HYDHV": ("HYDRO", "SOUTH"), "HYDM": ("HYDRO", "SOUTH"), "HYDP": ("HYDRO", "SOUTH"),
    "HYDS": ("HYDRO", "SOUTH"), "HZBH": ("PATRO", "EAST"), "HZPH": ("PATRO", "EAST"), "INDH": ("BHORO", "WEST"),
    "IXCH": ("HPJRO", "NORTH"), "IXD1": ("LKORO", "NORTH"), "IXJH": ("HPJRO", "NORTH"), "IXMH": ("CHIRO", "SOUTH"),
    "IXUH": ("MAHRO", "WEST"), "IXUWAL": ("MAHRO", "WEST"), "JALGH": ("MAHRO", "WEST"), "JALNAH": ("MAHRO", "WEST"),
    "JBLH": ("BHORO", "WEST"), "JDPH": ("JPRRO", "NORTH"), "JHSH": ("UPWRO", "NORTH"), "JJPRH": ("BBSRO", "EAST"),
    "JLRH": ("HPJRO", "NORTH"), "JNDSF1": ("HRYRO", "NORTH"), "JNRH": ("AMDRO", "WEST"), "JPRBPH": ("JPRRO", "NORTH"),
    "JPRH": ("JPRRO", "NORTH"), "JSRH": ("PATRO", "EAST"), "KARADH": ("MAHRO", "WEST"), "KASH": ("UPWRO", "NORTH"),
    "KBMH": ("CHIRO", "SOUTH"), "KGPRH": ("CCURO", "EAST"), "KHDH": ("COKRO", "SOUTH"), "KHPH": ("MUMRO", "WEST"),
    "KHSH": ("MAHRO", "WEST"), "KLCHRH": ("COKRO", "SOUTH"), "KLKH": ("HPJRO", "NORTH"), "KLMH": ("COKRO", "SOUTH"),
    "KLPH": ("MAHRO", "WEST"), "KLPTAH": ("COKRO", "SOUTH"), "KNDLH": ("MAHRO", "WEST"), "KNDRSF": ("HYDRO", "SOUTH"),
    "KNLH": ("HRYRO", "NORTH"), "KNP1": ("LKORO", "NORTH"), "KNPKNB": ("LKORO", "NORTH"), "KNPLYH": ("COKRO", "SOUTH"),
    "KNRH": ("COKRO", "SOUTH"), "KOTH": ("JPRRO", "NORTH"), "KOTTH": ("COKRO", "SOUTH"), "KRMNB": ("HYDRO", "SOUTH"),
    "KRNB": ("CCURO", "EAST"), "KRNLB": ("HYDRO", "SOUTH"), "KSDH": ("COKRO", "SOUTH"), "KTKLH": ("COKRO", "SOUTH"),
    "KTKRAH": ("COKRO", "SOUTH"), "KTMGM": ("COKRO", "SOUTH"), "KTPNAH": ("COKRO", "SOUTH"), "KYKLMH": ("COKRO", "SOUTH"),
    "LDHH": ("HPJRO", "NORTH"), "LKOCB": ("LKORO", "NORTH"), "LKOH": ("LKORO", "NORTH"), "LKOTP1": ("LKORO", "NORTH"),
    "LLGNB": ("GAURO", "EAST"), "LTRH": ("MAHRO", "WEST"), "MBDH": ("UPWRO", "NORTH"), "MCDH": ("CCURO", "EAST"),
    "MDCLB": ("HYDRO", "SOUTH"), "MHLH": ("HPJRO", "NORTH"), "MLDS": ("CCURO", "EAST"), "MLRH": ("BLRRO", "SOUTH"),
    "MNSRH": ("DELRO", "NORTH"), "MRTAS": ("UPWRO", "NORTH"), "MRTH": ("UPWRO", "NORTH"), "MSNH": ("AMDRO", "WEST"),
    "MTHB": ("LKORO", "NORTH"), "MTHRH": ("PATRO", "EAST"), "MUMANDH": ("MUMRO", "WEST"), "MUMBSH": ("MUMRO", "WEST"),
    "MUMCHE": ("MUMRO", "WEST"), "MUMDAH": ("MUMRO", "WEST"), "MUMFORT": ("MUMRO", "WEST"), "MUMGE": ("MUMRO", "WEST"),
    "MUMGTK": ("MUMRO", "WEST"), "MUMH": ("MUMRO", "WEST"), "MUMLWP": ("MUMRO", "WEST"), "MUMMIDC": ("MUMRO", "WEST"),
    "MUMMLD": ("MUMRO", "WEST"), "MUMSPD": ("MUMRO", "WEST"), "MUMTCS": ("MUMRO", "WEST"), "MVTPAH": ("COKRO", "SOUTH"),
    "MVTSF": ("COKRO", "SOUTH"), "MYSH": ("BLRRO", "SOUTH"), "MZNH": ("UPWRO", "NORTH"), "MZPH": ("PATRO", "EAST"),
    "NDAGR": ("DELRO", "NORTH"), "NDAH": ("DELRO", "NORTH"), "NDAPH2": ("DELRO", "NORTH"), "NDDH": ("MAHRO", "WEST"),
    "NGPH": ("NGPRO", "WEST"), "NGPLAVA": ("NGPRO", "WEST"), "NGPSAD": ("NGPRO", "WEST"), "NGPWDI": ("NGPRO", "WEST"),
    "NGRCH": ("CHIRO", "SOUTH"), "NSKH": ("MAHRO", "WEST"), "PALISF": ("JPRRO", "NORTH"), "PATBCH": ("PATRO", "EAST"),
    "PATCH": ("PATRO", "EAST"), "PATH": ("PATRO", "EAST"), "PATKBO": ("PATRO", "EAST"), "PATKP": ("PATRO", "EAST"),
    "PATROB": ("PATRO", "EAST"), "PDYH": ("CHIRO", "SOUTH"), "PHGH": ("HPJRO", "NORTH"), "PKDH": ("COKRO", "SOUTH"),
    "PKLH": ("HPJRO", "NORTH"), "PNPH": ("HRYRO", "NORTH"), "PNQ72": ("MAHRO", "WEST"), "PNQBH": ("MAHRO", "WEST"),
    "PNQCH": ("MAHRO", "WEST"), "PNQFG": ("MAHRO", "WEST"), "PNQH": ("MAHRO", "WEST"), "PNQHWH": ("MAHRO", "WEST"),
    "PNQJH": ("MAHRO", "WEST"), "PNQKK": ("MAHRO", "WEST"), "PNQLH": ("MAHRO", "WEST"), "PNQMCR": ("MAHRO", "WEST"),
    "PNQNH": ("MAHRO", "WEST"), "PNQP41": ("MAHRO", "WEST"), "PNQP42": ("MAHRO", "WEST"), "PNQP57": ("MAHRO", "WEST"),
    "PNQPB": ("MAHRO", "WEST"), "PNQRJNH": ("MAHRO", "WEST"), "PNQSH": ("MAHRO", "WEST"), "PNQWH": ("MAHRO", "WEST"),
    "PNVLH": ("MUMRO", "WEST"), "PRBNH": ("MAHRO", "WEST"), "PRDSSF": ("HYDRO", "SOUTH"), "PRNA": ("PATRO", "EAST"),
    "PRRH": ("CHIRO", "SOUTH"), "PTAH": ("COKRO", "SOUTH"), "PTMB": ("BHORO", "WEST"), "PTQH": ("HPJRO", "NORTH"),
    "PWNH": ("HPJRO", "NORTH"), "PYNRH": ("COKRO", "SOUTH"), "RAIH": ("BHORO", "WEST"), "RBL1": ("LKORO", "NORTH"),
    "RJPH": ("HPJRO", "NORTH"), "RKLS": ("BBSRO", "EAST"), "RKSH": ("UPWRO", "NORTH"), "RKTH": ("AMDRO", "WEST"),
    "RNC1": ("PATRO", "EAST"), "RRKH": ("UPWRO", "NORTH"), "RTQH": ("HRYRO", "NORTH"), "RUDH": ("UPWRO", "NORTH"),
    "RWRH": ("HRYRO", "NORTH"), "RYGH": ("BBSRO", "EAST"), "SBDH": ("UPWRO", "NORTH"), "SGLH": ("MAHRO", "WEST"),
    "SGNSF": ("JPRRO", "NORTH"), "SHNRH": ("COKRO", "SOUTH"), "SIKRH": ("JPRRO", "NORTH"), "SILSF": ("AMDRO", "WEST"),
    "SJPB": ("LKORO", "NORTH"), "SKPB": ("PATRO", "EAST"), "SLGH": ("CCURO", "EAST"), "SLMH": ("CHIRO", "SOUTH"),
    "SLPSF": ("LKORO", "NORTH"), "SMLH": ("HPJRO", "NORTH"), "SMPHB": ("PATRO", "EAST"), "SNP2": ("HRYRO", "NORTH"),
    "SNPH": ("HRYRO", "NORTH"), "SNTPH": ("CCURO", "EAST"), "SODH": ("CCURO", "EAST"), "SOLH": ("MAHRO", "WEST"),
    "SREH": ("UPWRO", "NORTH"), "SRPH": ("CHIRO", "SOUTH"), "SRTH": ("AMDRO", "WEST"), "SSBD": ("HYDRO", "SOUTH"),
    "STMH": ("PATRO", "EAST"), "STRAH": ("MAHRO", "WEST"), "SXRS": ("HPJRO", "NORTH"), "SXRSH": ("HPJRO", "NORTH"),
    "TDPAH": ("COKRO", "SOUTH"), "TDPCH": ("COKRO", "SOUTH"), "THRH": ("COKRO", "SOUTH"), "TLYH": ("COKRO", "SOUTH"),
    "TNQH": ("MUMRO", "WEST"), "TNQKLY": ("MUMRO", "WEST"), "TRPH1": ("CHIRO", "SOUTH"), "TRVH": ("COKRO", "SOUTH"),
    "TRYH": ("CHIRO", "SOUTH"), "TVLAH": ("COKRO", "SOUTH"), "TVLH": ("CHIRO", "SOUTH"), "UDPH": ("JPRRO", "NORTH"),
    "UDPIH": ("BLRRO", "SOUTH"), "VASAIH": ("MUMRO", "WEST"), "VASAOH": ("MUMRO", "WEST"), "VJAGN": ("HYDRO", "SOUTH"),
    "VJAH": ("HYDRO", "SOUTH"), "VLRS": ("CHIRO", "SOUTH"), "VNS1": ("LKORO", "NORTH"), "VNSTPT": ("LKORO", "NORTH"),
    "VPIH": ("AMDRO", "WEST"), "VPMH": ("CHIRO", "SOUTH"), "VTZH": ("HYDRO", "SOUTH"), "WALISP": ("MAHRO", "WEST"),
    "WRGH": ("HYDRO", "SOUTH"), "YNRH": ("HRYRO", "NORTH"), "YVMSF": ("NGPRO", "WEST"), "ZKPH": ("HPJRO", "NORTH"),
    "ZRASF": ("COKRO", "SOUTH"),
}

BHORO_BRANCHES = {"BHOH", "GWLH", "INDH", "JBLH", "PTMB", "RAIH"}

DEFAULT_BRANCH_PLACES = {
    "ADIH": "ADIMALI", "AGR1": "AGRA", "AGRH": "AGRA", "AGTLH": "AGARTALA",
    "AHNRH": "AHILYANAGAR", "AJMH": "AJMER", "AKLH": "AKOLA", "ALGH": "ALIGARH",
    "ALPYH": "ALAPPUZHA", "ALPZB": "ALAPPUZHA", "ALWH": "ALWAR", "ALYH": "ALWAYE",
    "AMBH": "AMBALA", "AMBVH": "AMBALA", "AMDH": "AHMEDABAD", "AMDKKH": "AHMEDABAD",
    "AMDSAT": "AHMEDABAD", "AMVH": "AMRAVATI", "ANDH": "ANAND", "ANGH": "ANGUL",
    "ANKH": "ANKLESHWAR", "AROH": "AROOR", "ASNH": "ASANSOL", "ASRH": "AMRITSAR",
    "ATLH": "ATTINGAL", "AZMB": "AZAMGARH", "BAMB": "BERHAMPUR", "BANDH": "MUMBAI",
    "BARAH": "BARASAT", "BBSH": "BHUBANESWAR", "BDIH": "BADDI", "BDQH": "VADODARA",
    "BDRKSF": "BHADRAK", "BEEDSF": "BEED", "BEHH": "BEHROR", "BGHB": "BAHADURGARH",
    "BGHH": "BAHADURGARH", "BGMH": "BELGAUM", "BGPSF": "BHAGALPUR", "BHIWSF1": "BHIWANI",
    "BHLH": "BHILWARA", "BHOH": "BHOPAL", "BHRSFH": "BIHARSHARIF", "BKLH": "BAKROL",
    "BKNH": "BIKANER", "BLPSF": "BOLPUR", "BLR110": "BENGALURU", "BLR111": "BENGALURU",
    "BLR136": "BENGALURU", "BLR202": "BENGALURU", "BLR230": "BENGALURU", "BLRDH": "BENGALURU",
    "BLREH": "BENGALURU", "BLRH": "BENGALURU", "BLRHBR": "BENGALURU", "BLRNK": "BENGALURU",
    "BLRPYH": "BENGALURU", "BLRSH": "BENGALURU", "BLRYNK": "BENGALURU", "BLSPH": "BILASPUR HP",
    "BLSRB": "BALESHWAR", "BLYH": "BAREILLY", "BMLH": "DELHI", "BMTH": "BARAMATI",
    "BNSHH": "BANSWARA", "BOKH": "BOKARO", "BRGH": "BAGRU", "BRMSF1": "BAHARAMPORE",
    "BSTSF": "BASTI", "BTDH": "BATHINDA", "BVNRH": "BHAVNAGAR", "BWDH": "BHIWADI",
    "BWNB": "BURDWAN", "BWNDH": "BHIWANDI", "BWNDLH": "BHIWANDI", "CCUD": "KOLKATA",
    "CCUDUNH": "KOLKATA", "CCUGAH": "KOLKATA", "CCUH": "KOLKATA", "CCUHZH": "KOLKATA",
    "CCUSH": "KOLKATA", "CCUTLH": "KOLKATA", "CGSRSF": "CHANGSARI", "CHIAMB": "CHENNAI",
    "CHIGUIV": "CHENNAI", "CHIH": "CHENNAI", "CHIKH": "CHENNAI", "CHIPAR": "CHENNAI",
    "CHIPRG": "CHENNAI", "CHITHA": "CHENNAI", "CHITL": "CHENNAI", "CJBCB": "COIMBATORE",
    "CJBH": "COIMBATORE", "CLTH": "CALICUT", "COKAP": "COCHIN AIRPORT", "COKH": "KOCHI",
    "COKH1": "KOCHI", "COKSF1": "CHERTHALA", "CPNH": "CHIPLUN", "CTKH": "CUTTACK",
    "DDNS": "DEHRADUN", "DDNSQH": "DEHRADUN", "DELAP": "DELHI", "DELAPH": "DELHI",
    "DELCK": "DELHI CHANDNI CHOWK", "DELCPH": "DELHI CP", "DELDGP": "DELHI DURGAPURI",
    "DELGB": "DELHI GB ROAD", "DELGTK": "DELHI AZADPUR", "DELHO": "DELHI HO",
    "DELJPH": "DELHI JANAKPURI", "DELJWNH": "DELHI JHANDEWALAN", "DELKAM": "DELHI KAMLA NAGAR",
    "DELNJH": "DELHI NAJAFGARH", "DELNRNB": "DELHI NARAINA", "DELOKH": "DELHI OKHLA",
    "DELPG": "DELHI PAHARGANJ", "DELPV": "DELHI PASCHIM VIHAR", "DELRITH": "DELHI ROHINI",
    "DELSDH": "DELHI SANT NAGAR", "DELSVN": "DELHI SAVITRI NAGAR", "DELTYH": "DELHI TRANS YAMUNA",
    "DELVKH": "DELHI VASANT KUNJ", "DGLH": "DINDIGUL", "DGPS": "DURGAPUR", "DHULE": "DHULE",
    "DNBH": "DHANBAD", "DVEH": "DAVANGERE", "ECILSF": "HYDERABAD ECIL", "ERDH": "ERODE",
    "FBDH": "FARIDABAD", "FIZSF": "FIROZABAD", "FZBH": "FAIZABAD", "GAH": "GAYA",
    "GAUH": "GUWAHATI", "GCBLB": "HYDERABAD", "GDMH": "GANDHIDHAM", "GGNH": "GURUGRAM",
    "GGNRCH": "GURUGRAM", "GKPB": "GORAKHPUR", "GNDSF": "GONDA", "GNRH": "GANDHINAGAR",
    "GNTRS": "GUNTUR", "GOAH": "GOA", "GOAMAR": "MARGAO GOA", "GWLH": "GWALIOR",
    "GZBH": "GHAZIABAD", "HALDH": "HALDWANI", "HBLH": "HUBBALLI", "HGLDNH": "DANKUNI",
    "HGLH": "HOOGHLY", "HLDH": "HALDIA", "HMPS": "HAMIRPUR HP", "HNJHV": "HINJEWADI PUNE",
    "HOSURH": "HOSUR", "HOWDG": "DHULAGARH", "HOWH": "HOWRAH", "HRDH": "HARIDWAR",
    "HSNH": "HASSAN", "HSRH": "HISAR", "HYDB": "HYDERABAD", "HYDBPH": "HYDERABAD",
    "HYDH": "HYDERABAD", "HYDHD": "HYDERABAD", "HYDHV": "HYDERABAD", "HYDM": "HYDERABAD",
    "HYDP": "HYDERABAD", "HYDS": "HYDERABAD", "HZBH": "HAZARIBAGH", "HZPH": "HAJIPUR",
    "INDH": "INDORE", "IXCH": "CHANDIGARH", "IXD1": "PRAYAGRAJ", "IXJH": "JAMMU",
    "IXMH": "MADURAI", "IXUH": "AURANGABAD", "IXUWAL": "WALUJ", "JALGH": "JALGAON",
    "JALNAH": "JALNA", "JBLH": "JABALPUR", "JDPH": "JODHPUR", "JHSH": "JHANSI",
    "JJPRH": "JAJPUR", "JLRH": "JALANDHAR", "JNDSF1": "JIND", "JNRH": "JAMNAGAR",
    "JPRBPH": "JAIPUR", "JPRH": "JAIPUR", "JPRHV": "JAIPUR", "JSRH": "JAMSHEDPUR",
    "KARADH": "KARAD", "KASH": "KASHIPUR", "KBMH": "KUMBAKONAM", "KGPRH": "KHARAGPUR",
    "KHDH": "KANHANGAD", "KHPH": "KHOPOLI", "KHSH": "KHED SHIVAPUR", "KLCHRH": "KOLENCHERY",
    "KLKH": "KALKA", "KLMH": "KOLLAM", "KLPH": "KOLHAPUR", "KLPTAH": "KALPETTA",
    "KNDLH": "KHANDALA", "KNDRSF": "KONDAPUR", "KNLH": "KARNAL", "KNP1": "KANPUR",
    "KNPKNB": "KANPUR", "KNPLYH": "KARUNAGAPPALLY", "KNRH": "KANNUR", "KOTH": "KOTA",
    "KOTTH": "KOTTAYAM", "KRMNB": "KARIMNAGAR", "KRNB": "KRISHNAGAR", "KRNLB": "KURNOOL",
    "KSDH": "KASARGOD", "KTKLH": "KOTTAKKAL", "KTKRAH": "KOTTARAKKARA", "KTMGM": "KOTHAMANGALAM",
    "KTPNAH": "KATTAPPANA", "KYKLMH": "KAYAMKULAM", "LDHH": "LUDHIANA", "LKOCB": "LUCKNOW",
    "LKOH": "LUCKNOW", "LKOTP1": "LUCKNOW", "LKOTPVB": "LUCKNOW", "LLGNB": "GUWAHATI",
    "LTRH": "LATUR", "MBDH": "MORADABAD", "MCDH": "MECHEDA", "MDCLB": "MEDCHAL",
    "MHLH": "MOHALI", "MLDS": "MALDA", "MLRH": "MANGALURU", "MNSRH": "MANESAR",
    "MRTAS": "MEERUT", "MRTH": "MEERUT", "MSNH": "MEHSANA", "MTHB": "MATHURA",
    "MTHRH": "MOTIHARI", "MUMANDH": "MUMBAI", "MUMBSH": "BOISAR", "MUMCHE": "MUMBAI",
    "MUMDAH": "MUMBAI", "MUMFORT": "MUMBAI", "MUMGE": "MUMBAI", "MUMGTK": "MUMBAI",
    "MUMH": "MUMBAI", "MUMLWP": "MUMBAI", "MUMMIDC": "MUMBAI", "MUMMLD": "MUMBAI",
    "MUMSPD": "NAVI MUMBAI", "MUMTCS": "MUMBAI", "MVTPAH": "MUVATTUPUZHA", "MVTSF": "KOOTHATTUKULAM",
    "MYSH": "MYSURU", "MZNH": "MUZAFFARNAGAR", "MZPH": "MUZAFFARPUR", "NDAGR": "GREATER NOIDA",
    "NDAH": "NOIDA", "NDAPH2": "NOIDA", "NDDH": "NANDED", "NGPH": "NAGPUR",
    "NGPLAVA": "NAGPUR", "NGPSAD": "NAGPUR", "NGPWDI": "NAGPUR", "NGRCH": "NAGERCOIL",
    "NSKH": "NASHIK", "PALISF": "PALI", "PATBCH": "PATNA", "PATCH": "PATNA",
    "PATH": "PATNA", "PATKBO": "PATNA", "PATKP": "PATNA", "PATROB": "PATNA",
    "PATVB": "PATNA", "PDYH": "PONDICHERRY", "PHGH": "PHAGWARA", "PKDH": "PALAKKAD",
    "PKLH": "PANCHKULA", "PNPH": "PANIPAT", "PNQ72": "MARUNJI PUNE", "PNQBH": "PUNE",
    "PNQCH": "CHAKAN PUNE", "PNQFG": "PUNE", "PNQH": "PUNE", "PNQHWH": "HINJEWADI PUNE",
    "PNQJH": "JEJURI PUNE", "PNQKK": "KURKUMBH PUNE", "PNQLH": "LONAVALA", "PNQMCR": "MANCHAR PUNE",
    "PNQNH": "PUNE", "PNQP41": "PUNE", "PNQP42": "PUNE", "PNQP57": "PUNE",
    "PNQPB": "PUNE", "PNQRJNH": "RANJANGAON PUNE", "PNQSH": "PUNE", "PNQWH": "PUNE",
    "PNVLH": "PANVEL", "PRBNH": "PARBHANI", "PRDSSF": "SECUNDERABAD", "PRNA": "PURNEA",
    "PRRH": "CHENNAI", "PTAH": "PATHANAMTHITTA", "PTMB": "PITHAMPUR", "PTQH": "PATHANKOT",
    "PWNH": "PARWANOO", "PYNRH": "PAYYANNUR", "RAIH": "RAIPUR", "RBL1": "RAEBARELI",
    "RJPH": "RAJPURA", "RKLS": "ROURKELA", "RKSH": "RISHIKESH", "RKTH": "RAJKOT",
    "RNC1": "RANCHI", "RRKH": "ROORKEE", "RTQH": "ROHTAK", "RUDH": "RUDRAPUR",
    "RWRH": "REWARI", "RYGH": "RAYAGADA", "SBDH": "SAHIBABAD", "SGLH": "SANGLI",
    "SGNSF": "SRIGANGANAGAR", "SHIRH": "SHIRWAL", "SHNRH": "SHORNUR", "SIKRH": "SIKAR",
    "SILSF": "SILVASSA", "SJPB": "SHAHJAHANPUR", "SKPB": "SHEIKHPURA", "SLGH": "SILIGURI",
    "SLMH": "SALEM", "SLPSF": "SULTANPUR", "SMLH": "SHIMLA", "SMPHB": "SAMASTIPUR",
    "SNP2": "KUNDLI", "SNPH": "SONIPAT", "SNTPH": "SHANTIPUR", "SODH": "SODEPUR",
    "SOLH": "SOLAPUR", "SREH": "SAHARANPUR", "SRPH": "SRIPERUMBUDUR", "SRTH": "SURAT",
    "SSBD": "SHAMSHABAD", "STMH": "SITAMARHI", "STRAH": "SATARA", "SXRS": "SRINAGAR",
    "SXRSH": "SRINAGAR", "TDPAH": "THODUPUZHA", "TDPCH": "CHERUTHONY", "THRH": "THRISSUR",
    "TLYH": "THALASSERY", "TNQH": "THANE", "TNQKLY": "KALYAN", "TRPH1": "TIRUPPUR",
    "TRVH": "TRIVANDRUM", "TRYH": "TRICHY", "TVLAH": "THIRUVALLA", "TVLH": "TIRUNELVELI",
    "UDPH": "UDAIPUR", "UDPIH": "UDUPI", "VASAIH": "VASAI", "VASAOH": "VASAI",
    "VJAGN": "VIJAYAWADA", "VJAH": "VIJAYAWADA", "VLRS": "VELLORE", "VNS1": "VARANASI",
    "VNSTPT": "VARANASI", "VPIH": "VAPI", "VPMH": "VILLUPURAM", "VTZH": "VISAKHAPATNAM",
    "WALISP": "ISLAMPUR", "WRGH": "WARANGAL", "WRGLSF": "WARANGAL", "YNRH": "YAMUNA NAGAR",
    "YVMSF": "YAVATMAL", "ZKPH": "ZIRAKPUR", "ZRASF": "IDUKKI CORRIDOR (KL)",
    "Q10059": "ODISHA NH16", "Q10022": "ODISHA NH16", "Q10025": "ODISHA NH16",
}

EXTRA_REF_COLS = {
    "Primary_Route", "Primary_RouteCode", "All_Routes_Operated",
    "Carried_Weight", "Total_Capacity", "Unmapped_Trips", "Types_Operated",
    "Vendor_Name", "Category",
}


# =========================================================
# 1. HELPERS & UNIVERSAL FILE READER (EXCEL / CSV / ZIP)
# =========================================================
def _find_col(columns, candidates):
    norm_map = {re.sub(r"[^a-z0-9]", "", str(c).lower()): c for c in columns}
    for cand in candidates:
        key = re.sub(r"[^a-z0-9]", "", cand.lower())
        if key in norm_map:
            return norm_map[key]
    return None


def _make_http_session():
    sess = requests.Session()
    adapter = HTTPAdapter(pool_connections=12, pool_maxsize=12, max_retries=0)
    sess.mount("http://", adapter)
    sess.mount("https://", adapter)
    sess.headers.update({"User-Agent": "TrackonFeederFleetTool/2.0"})
    return sess


def unpack_uploaded_files(uploaded_files):
    payloads = []
    for f in uploaded_files:
        fname = f.name
        fbytes = f.getvalue()
        if fname.lower().endswith(".zip"):
            with zipfile.ZipFile(io.BytesIO(fbytes)) as zf:
                for info in zf.infolist():
                    if info.is_dir():
                        continue
                    inner = os.path.basename(info.filename)
                    if not inner or inner.startswith(".") or inner.startswith("~$") or "__MACOSX" in info.filename:
                        continue
                    if inner.lower().endswith((".xlsx", ".xls", ".csv")):
                        payloads.append((inner, zf.read(info.filename)))
        elif fname.lower().endswith((".xlsx", ".xls", ".csv")):
            payloads.append((fname, fbytes))
    return tuple(payloads)


@st.cache_data(show_spinner=False)
def load_ro_branch_master_cached(file_bytes=None, file_path=None):
    branch_map = dict(DEFAULT_BRANCH_RO_ZONE)
    ro_zone_map = dict(RO_TO_ZONE_FALLBACK)
    if file_bytes is not None or file_path is not None:
        try:
            df = pd.read_excel(io.BytesIO(file_bytes)) if file_bytes is not None else pd.read_excel(file_path)
            cols = list(df.columns)
            c_zone = _find_col(cols, ["Zone", "Origin Zone"])
            c_ro = _find_col(cols, ["RPTRO", "RO", "OPSROCode", "Origin RO"])
            c_br = _find_col(cols, ["RPTBranchcode", "BranchCode", "Branch Code", "OfficeCode"])
            if c_zone and c_ro and c_br:
                for z, ro, br in zip(df[c_zone], df[c_ro], df[c_br]):
                    z_s = str(z).strip().upper()
                    ro_s = str(ro).strip().upper()
                    br_s = str(br).strip().upper()
                    if not br_s or br_s in {"NAN", "NONE"} or not ro_s or ro_s in {"NAN", "NONE"} or z_s == "GRAND TOTAL":
                        continue
                    if ro_s == "BHORO" or br_s in BHORO_BRANCHES:
                        ro_s, z_s = "BHORO", "WEST"
                    branch_map[br_s] = (ro_s, z_s)
                    ro_zone_map[ro_s] = z_s
        except Exception:
            pass
    ro_zone_map["BHORO"] = "WEST"
    for br in list(branch_map.keys()):
        if branch_map[br][0] == "BHORO" or br in BHORO_BRANCHES:
            branch_map[br] = ("BHORO", "WEST")
    return branch_map, ro_zone_map


@st.cache_data(show_spinner=False)
def read_contract_files_cached(file_payloads, sheet_name="ContractVehicle_DetailReport"):
    def _read_one(item):
        fname, fbytes = item
        bio = io.BytesIO(fbytes)
        if fname.lower().endswith(".csv"):
            df = pd.read_csv(bio, low_memory=False)
        else:
            xls = pd.ExcelFile(bio)
            target_sheet = sheet_name if sheet_name in xls.sheet_names else xls.sheet_names[0]
            df = pd.read_excel(xls, sheet_name=target_sheet)
        df["_SourceFile"] = fname
        return df

    if len(file_payloads) <= 1:
        frames = [_read_one(x) for x in file_payloads]
    else:
        with ThreadPoolExecutor(max_workers=min(4, len(file_payloads))) as ex:
            frames = list(ex.map(_read_one, file_payloads))
    return pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()


@st.cache_data(show_spinner=False)
def read_mcd_lookup_cached(file_payloads):
    wanted_norm = {"mastercdno", "routecode", "route", "mcdfromzone", "mcdfromro", "mcdfrombranch", "lhtype"}
    def _read_one_mcd(item):
        fname, fbytes = item
        bio = io.BytesIO(fbytes)
        if fname.lower().endswith(".csv"):
            return pd.read_csv(
                bio,
                usecols=lambda c: re.sub(r"[^a-z0-9]", "", str(c).lower()) in wanted_norm,
                low_memory=False,
            )
        return pd.read_excel(
            bio,
            usecols=lambda c: re.sub(r"[^a-z0-9]", "", str(c).lower()) in wanted_norm,
        )

    if len(file_payloads) <= 1:
        raw_frames = [_read_one_mcd(x) for x in file_payloads]
    else:
        with ThreadPoolExecutor(max_workers=min(4, len(file_payloads))) as ex:
            raw_frames = list(ex.map(_read_one_mcd, file_payloads))
    frames = [df for df in raw_frames if not df.empty]

    if not frames:
        return pd.DataFrame(columns=["MasterCDNo_Key", "MCD_Route", "MCD_RouteCode", "MCD_Zone", "MCD_RO", "MCD_Branch"])

    mcd = pd.concat(frames, ignore_index=True)
    cols = list(mcd.columns)
    c_mcd = _find_col(cols, ["MasterCDNo", "Master CD No", "Ref", "MCD No"])
    c_route = _find_col(cols, ["Route", "Route Name"])
    c_rcode = _find_col(cols, ["RouteCode", "Route Code"])
    c_zone = _find_col(cols, ["MCD_FromZone", "FromZone", "Zone"])
    c_ro = _find_col(cols, ["MCD_FromRO", "FromRO", "Origin RO", "RO"])
    c_br = _find_col(cols, ["MCD_FromBranch", "FromBranch", "Origin Branch"])
    if not c_mcd:
        return pd.DataFrame(columns=["MasterCDNo_Key", "MCD_Route", "MCD_RouteCode", "MCD_Zone", "MCD_RO", "MCD_Branch"])

    out = pd.DataFrame()
    out["MasterCDNo_Key"] = mcd[c_mcd].astype(str).str.strip().str.upper()
    out["MCD_Route"] = mcd[c_route].astype(str).str.strip().str.upper() if c_route else ""
    out["MCD_RouteCode"] = mcd[c_rcode].astype(str).str.strip().str.upper() if c_rcode else ""
    out["MCD_Zone"] = mcd[c_zone].astype(str).str.strip().str.upper() if c_zone else ""
    out["MCD_RO"] = mcd[c_ro].astype(str).str.strip().str.upper() if c_ro else ""
    out["MCD_Branch"] = mcd[c_br].astype(str).str.strip().str.upper() if c_br else ""
    out = out[out["MasterCDNo_Key"].ne("") & out["MasterCDNo_Key"].ne("NAN")]
    return out.drop_duplicates(subset=["MasterCDNo_Key"], keep="first").reset_index(drop=True)


# =========================================================
# 2. OFFICE MASTER (RESCUES ALL DMS FORMATS + 100% OFFLINE COORDS)
# =========================================================
def _dms_to_decimal(val):
    """Handles decimal, DMS (° ' "), asterisk (*), dot-DMS, compact MMSS, smart quotes, trailing commas."""
    if pd.isna(val):
        return None
    s = str(val).strip().rstrip(",").strip()
    if not s or s.lower() in {"nan", "none", "null", "-"}:
        return None
    try:
        return round(float(s), 6)
    except ValueError:
        pass
    # Decimal with hemisphere only (e.g. 28.5675’N or 34.07844.n)
    m_dec = re.match(r"^\s*(\d+\.\d+)\s*[°'’\".\s]*([NSEW])\s*$", s, re.I)
    if m_dec:
        dec = float(m_dec.group(1))
        return round(-dec if m_dec.group(2).upper() in {"S", "W"} else dec, 6)
    # Compact MMSS (e.g. 19.0536.8"n)
    m_cmp = re.match(r"^\s*(\d{1,2})\.(\d{2})(\d{2}(?:\.\d+)?)\s*[\"”'’\s]*([NSEW])\s*$", s, re.I)
    if m_cmp:
        deg, mins, secs = float(m_cmp.group(1)), float(m_cmp.group(2)), float(m_cmp.group(3))
        if mins < 60 and secs < 60:
            dec = deg + mins / 60.0 + secs / 3600.0
            return round(-dec if m_cmp.group(4).upper() in {"S", "W"} else dec, 6)
    # Asterisk with decimal seconds (e.g. 77*12*35*7”E)
    m_ast = re.match(r"^\s*(\d+)\*(\d+)\*(\d+)\*(\d+)\s*[\"”'’\s]*([NSEW])\s*$", s, re.I)
    if m_ast:
        deg, mins = float(m_ast.group(1)), float(m_ast.group(2))
        secs = float(f"{m_ast.group(3)}.{m_ast.group(4)}")
        dec = deg + mins / 60.0 + secs / 3600.0
        return round(-dec if m_ast.group(5).upper() in {"S", "W"} else dec, 6)
    # Standard / dot-degree / asterisk DMS
    m = re.match(
        r"""^\s*(\d+(?:\.\d+)?)\s*[°d*\.]\s*(\d+(?:\.\d+)?)?\s*['’m*]?\s*(\d+(?:\.\d+)?)?\s*["”s*]?\s*([NSEW])?\s*$""",
        s,
        re.I,
    )
    if not m:
        return None
    deg = float(m.group(1))
    mins = float(m.group(2) or 0)
    secs = float(m.group(3) or 0)
    if mins >= 60 or secs >= 60:
        return None
    dec = deg + mins / 60.0 + secs / 3600.0
    return round(-dec if (m.group(4) or "").upper() in {"S", "W"} else dec, 6)


def _is_valid_india_coord(lat, lng):
    return lat is not None and lng is not None and (6.0 <= lat <= 38.0) and (68.0 <= lng <= 98.0)


def _haversine_road_est(lat1, lon1, lat2, lon2):
    r = 6371.0
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dp = math.radians(lat2 - lat1)
    dl = math.radians(lon2 - lon1)
    a = math.sin(dp / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dl / 2) ** 2
    return round(2 * r * math.asin(math.sqrt(a)) * ROAD_EST_FACTOR, 2)


def _haversine_straight(lat1, lon1, lat2, lon2):
    r = 6371.0
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dp = math.radians(lat2 - lat1)
    dl = math.radians(lon2 - lon1)
    a = math.sin(dp / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dl / 2) ** 2
    return 2 * r * math.asin(math.sqrt(a))


def load_json_cache(path):
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                data = json.load(f)
                return data if isinstance(data, dict) else {}
        except Exception:
            return {}
    return {}


def save_json_cache(path, data):
    try:
        with open(path, "w", encoding="utf-8") as f:
            json.dump(data, f)
    except Exception:
        pass


def _clean_loaded_cache(raw_cache):
    """Upgrades old v1 caches by dropping stale legs touching fixed coordinate overrides."""
    if not isinstance(raw_cache, dict):
        return {}
    ver = raw_cache.get("_cache_version", 1)
    out = {}
    for k, v in raw_cache.items():
        if k.startswith("_") or not isinstance(v, dict) or "km" not in v:
            continue
        if ver < CACHE_VERSION and "__" in k:
            a, b = k.split("__", 1)
            if a in STALE_FIX_CODES or b in STALE_FIX_CODES:
                continue
        if float(v.get("km", 0)) > 0:
            out[k] = v
    return out


@st.cache_data(show_spinner=False)
def load_office_master_cached(file_bytes, file_path=None):
    df = pd.read_excel(io.BytesIO(file_bytes)) if file_bytes is not None else pd.read_excel(file_path)
    df.columns = [str(c).strip() for c in df.columns]
    geo_cache = load_json_cache(GEO_CACHE_FILE)
    office_map = {}
    city_fallback = {}
    pincode_coords = {}
    audit_rows = []

    # Pass 1: parse OfficeMaster + rescued DMS + COORD_OVERRIDES
    pending = []
    for _, row in df.iterrows():
        code = str(row.get("OfficeCode", "")).strip().upper()
        if not code or code == "NAN":
            continue
        ro_code = str(row.get("OPSROCode", "")).strip().upper()
        city = str(row.get("CityName", "")).strip()
        city_u = city.upper()
        state = str(row.get("StateName", "")).strip()
        pin = str(row.get("Pincode", "")).split(".")[0].strip()

        if code in COORD_OVERRIDES:
            raw_lat, raw_lng = COORD_OVERRIDES[code]
            status = "Verified Override Fix"
        else:
            raw_lat = _dms_to_decimal(row.get("Latitude"))
            raw_lng = _dms_to_decimal(row.get("Longitude"))
            status = "OK"
            if raw_lat is not None and raw_lng is not None:
                if not _is_valid_india_coord(raw_lat, raw_lng) and _is_valid_india_coord(raw_lng, raw_lat):
                    raw_lat, raw_lng = raw_lng, raw_lat
                    status = "Auto-Swapped Lat/Lng"
                elif not _is_valid_india_coord(raw_lat, raw_lng):
                    raw_lat, raw_lng = None, None
                    status = "Invalid Coords"
            else:
                status = "Missing Coords"

        if raw_lat is not None and raw_lng is not None:
            city_fallback.setdefault(city_u, (raw_lat, raw_lng))
            if pin and len(pin) == 6 and pin.isdigit():
                pincode_coords.setdefault(pin, (raw_lat, raw_lng))

        pending.append((code, ro_code, str(row.get("OfficeName", "")).strip(), city, city_u, state, pin, raw_lat, raw_lng, status))

    # Pass 2: fill blank OM entries instantaneously via BUILTIN_HUB_COORDS / Same-City / GeoCache
    for code, ro_code, name, city, city_u, state, pin, lat, lng, status in pending:
        if lat is None or lng is None:
            if code in BUILTIN_HUB_COORDS:
                lat, lng = BUILTIN_HUB_COORDS[code]
                status = "Built-in City Coords"
            elif city_u in city_fallback:
                lat, lng = city_fallback[city_u]
                status = "Same-City OM Coords"
            elif code in geo_cache and _is_valid_india_coord(geo_cache[code].get("lat"), geo_cache[code].get("lng")):
                lat, lng = geo_cache[code]["lat"], geo_cache[code]["lng"]
                status = "Geo Cache"

        if lat is not None and lng is not None and pin and len(pin) == 6 and pin.isdigit():
            pincode_coords.setdefault(pin, (lat, lng))

        office_map[code] = {
            "ro": ro_code,
            "zone": RO_TO_ZONE_FALLBACK.get(ro_code, "OTHER"),
            "name": name, "city": city, "state": state, "pincode": pin,
            "lat": lat, "lng": lng, "status": status,
        }
        if status != "OK":
            audit_rows.append({
                "OfficeCode": code, "OPSROCode": ro_code, "City": city,
                "Pincode": pin, "Lat": lat, "Lng": lng, "Status": status,
            })

    # Pass 3: add all built-in missing-from-OM hubs (AGRH, BTDH, DELNJH, ZRASF, etc.)
    for code, (lat, lng) in BUILTIN_HUB_COORDS.items():
        if code not in office_map:
            ro_z = DEFAULT_BRANCH_RO_ZONE.get(code, ("UNMAPPED", "UNMAPPED"))
            place = DEFAULT_BRANCH_PLACES.get(code, code)
            st_lbl = "Corridor Approx" if code in CORRIDOR_APPROX_CODES else "Built-in Hub Coords"
            office_map[code] = {
                "ro": ro_z[0], "zone": ro_z[1], "name": place,
                "city": place, "state": "", "pincode": "",
                "lat": lat, "lng": lng, "status": st_lbl,
            }
            if code in CORRIDOR_APPROX_CODES:
                audit_rows.append({
                    "OfficeCode": code, "OPSROCode": ro_z[0], "City": place,
                    "Pincode": "", "Lat": lat, "Lng": lng, "Status": st_lbl,
                })

    return office_map, pincode_coords, pd.DataFrame(audit_rows)


@st.cache_data(show_spinner=False, ttl=86400)
def geocode_place_query_cached(query, provider="osrm", google_api_key=""):
    """Only used for custom free-text cities/pincodes NOT already in OfficeMaster or BUILTIN_HUB_COORDS."""
    q = str(query).strip()
    if not q:
        return None, None
    if "india" not in q.lower():
        q = f"{q}, India"
    if provider == "google" and google_api_key:
        try:
            r = requests.get(
                "https://maps.googleapis.com/maps/api/geocode/json",
                params={"address": q, "key": google_api_key},
                timeout=3.5,
            ).json()
            if r.get("status") == "OK":
                loc = r["results"][0]["geometry"]["location"]
                return float(loc["lat"]), float(loc["lng"])
        except Exception:
            pass
    try:
        r = requests.get(
            "https://nominatim.openstreetmap.org/search",
            params={"q": q, "format": "json", "limit": 1, "countrycodes": "in"},
            headers={"User-Agent": "TrackonFeederFleetTool/2.0 (operations-tool)"},
            timeout=3.5,
        )
        if r.status_code == 200:
            data = r.json()
            if data:
                return float(data[0]["lat"]), float(data[0]["lon"])
    except Exception:
        pass
    return None, None


def parse_route_stops(route_str):
    if pd.isna(route_str):
        return []
    s = str(route_str).upper().strip()
    if s in {"", "NAN", "NONE"}:
        return []
    s = re.sub(r"\([^)]*\)", "", s)
    parts = [p.strip() for p in re.split(r"[-/>|,→]+", s) if p.strip()]
    clean = []
    for p in parts:
        if not clean or clean[-1] != p:
            clean.append(p)
    return clean


def _fetch_leg_km(a, b, c1, c2, provider="osrm", google_api_key="", apps_script_url="", session=None, skip_remote=False):
    lat1, lng1 = c1
    lat2, lng2 = c2
    if abs(lat1 - lat2) < 0.0005 and abs(lng1 - lng2) < 0.0005:
        return a, b, 2.0, "Same-Hub Est"
    if skip_remote:
        return a, b, _haversine_road_est(lat1, lng1, lat2, lng2), f"Est Road (x{ROAD_EST_FACTOR})"

    http = session or requests
    if provider == "apps_script" and apps_script_url:
        try:
            r = http.get(
                apps_script_url.strip(),
                params={"o": f"{lat1},{lng1}", "d": f"{lat2},{lng2}"},
                timeout=12.0,
                allow_redirects=True,
            )
            if r.status_code == 200:
                data = r.json()
                if data.get("ok") and float(data.get("km", 0)) > 0:
                    return a, b, round(float(data["km"]), 2), "Google Maps"
                err_txt = str(data.get("error", "Quota/Error"))[:35]
                return a, b, _haversine_road_est(lat1, lng1, lat2, lng2), f"Script Err ({err_txt})"
        except Exception:
            pass

    if provider == "google" and google_api_key:
        # 1. Google Routes API v2 (new standard replacing legacy Directions API)
        try:
            resp = http.post(
                "https://routes.googleapis.com/directions/v2:computeRoutes",
                headers={
                    "Content-Type": "application/json",
                    "X-Goog-Api-Key": google_api_key,
                    "X-Goog-FieldMask": "routes.distanceMeters",
                },
                json={
                    "origin": {"location": {"latLng": {"latitude": float(lat1), "longitude": float(lng1)}}},
                    "destination": {"location": {"latLng": {"latitude": float(lat2), "longitude": float(lng2)}}},
                    "travelMode": "DRIVE",
                    "routingPreference": "TRAFFIC_UNAWARE",
                    "regionCode": "IN",
                    "units": "METRIC",
                },
                timeout=5.0,
            )
            rj = resp.json()
            if resp.status_code == 200 and rj.get("routes"):
                meters = rj["routes"][0].get("distanceMeters", 0)
                if meters and meters > 0:
                    return a, b, round(meters / 1000.0, 2), "Google Maps"
            routes_err = (rj.get("error") or {}).get("message") or str(resp.status_code)
        except Exception as e:
            routes_err = str(e)

        # 2. Fallback to legacy Directions API (if user enabled legacy key)
        try:
            r = http.get(
                "https://maps.googleapis.com/maps/api/directions/json",
                params={
                    "origin": f"{lat1},{lng1}",
                    "destination": f"{lat2},{lng2}",
                    "mode": "driving",
                    "region": "in",
                    "units": "metric",
                    "key": google_api_key,
                },
                timeout=5.0,
            ).json()
            if r.get("status") == "OK":
                meters = r["routes"][0]["legs"][0]["distance"]["value"]
                return a, b, round(meters / 1000.0, 2), "Google Maps"
            err_msg = routes_err or r.get("error_message") or r.get("status") or "API Error"
            return a, b, _haversine_road_est(lat1, lng1, lat2, lng2), f"Google Err ({str(err_msg)[:35]})"
        except Exception:
            pass

    if provider in {"osrm", "google"}:
        try:
            url = f"http://router.project-osrm.org/route/v1/driving/{lng1},{lat1};{lng2},{lat2}?overview=false"
            r = http.get(url, timeout=2.5)
            if r.status_code == 200:
                data = r.json()
                if data.get("code") == "Ok" and data.get("routes"):
                    return a, b, round(data["routes"][0]["distance"] / 1000.0, 2), "OSRM Road"
        except Exception:
            pass

    return a, b, _haversine_road_est(lat1, lng1, lat2, lng2), f"Est Road (x{ROAD_EST_FACTOR})"


def compute_unique_route_distances(unique_routes, office_map, provider="osrm", google_api_key="", apps_script_url="", external_cache=None, route_overrides=None, progress_cb=None):
    """
    Ultra-fast parallel road KM engine:
    - Uses built-in verified coordinates (0 Nominatim delays)
    - Uses HTTP keep-alive Session + ThreadPoolExecutor(10)
    - Fast circuit breaker: if public OSRM fails/times out repeatedly on Cloud IP,
      instantly fills remaining legs with Haversine x1.28 instead of stalling for minutes.
    """
    cache = _clean_loaded_cache(load_json_cache(CACHE_FILE))
    if external_cache:
        cache.update(_clean_loaded_cache(external_cache))

    parsed_routes = {r: parse_route_stops(r) for r in unique_routes}

    legs_to_fetch = {}
    for stops in parsed_routes.values():
        for i in range(len(stops) - 1):
            a, b = stops[i], stops[i + 1]
            leg_key, rev_key = f"{a}__{b}", f"{b}__{a}"
            cached_entry = cache.get(leg_key) or cache.get(rev_key)
            if cached_entry:
                src = cached_entry.get("source", "")
                if provider in {"google", "apps_script"} and src != "Google Maps":
                    pass
                elif src in {"OSRM Road", "Google Maps", "OSRM", "Same-Hub Est"}:
                    continue
                elif provider == "osrm" and src.startswith("Est Road"):
                    # Keep in-memory estimate for this pass if already fetched as Est
                    continue

            info_a, info_b = office_map.get(a), office_map.get(b)
            if info_a and info_b and info_a["lat"] is not None and info_b["lat"] is not None:
                pair_key = leg_key if a <= b else rev_key
                if pair_key not in legs_to_fetch:
                    legs_to_fetch[pair_key] = (a, b, (info_a["lat"], info_a["lng"]), (info_b["lat"], info_b["lng"]))

    live_hits = 0
    est_fallbacks = 0
    cache_dirty = False
    total_legs = len(legs_to_fetch)

    if total_legs > 0:
        session = _make_http_session()
        leg_items = list(legs_to_fetch.values())
        skip_remote = False

        # Quick probe on up to 3 legs when using free OSRM to detect Streamlit Cloud IP blocking instantly
        if provider == "osrm" and total_legs > 5:
            probe_fail = 0
            for a, b, c1, c2 in leg_items[:3]:
                ra, rb, km, src = _fetch_leg_km(a, b, c1, c2, provider=provider, google_api_key=google_key_safe(google_api_key), apps_script_url=apps_script_url, session=session, skip_remote=False)
                cache[f"{ra}__{rb}"] = {"km": km, "source": src}
                cache_dirty = True
                if src == "OSRM Road" or src == "Same-Hub Est":
                    live_hits += 1
                else:
                    est_fallbacks += 1
                    probe_fail += 1
            if probe_fail == 3:
                skip_remote = True
            leg_items = leg_items[3:]

        if skip_remote:
            # Instantaneous offline fill (0.005 seconds for 1,000+ legs!)
            for a, b, c1, c2 in leg_items:
                ra, rb, km, src = _fetch_leg_km(a, b, c1, c2, provider=provider, skip_remote=True)
                cache[f"{ra}__{rb}"] = {"km": km, "source": src}
                est_fallbacks += 1
            if progress_cb:
                progress_cb(1.0)
        elif provider == "apps_script" and apps_script_url:
            # SUPERFAST Parallel Batch POST to Google Apps Script (6 workers x 15 legs = 90 legs in flight!)
            batch_size = 15
            batches = [leg_items[i : i + batch_size] for i in range(0, len(leg_items), batch_size)]
            done_count = 0

            def _run_batch(batch):
                payload = {
                    "legs": [
                        {"id": f"{a}__{b}", "o": f"{c1[0]},{c1[1]}", "d": f"{c2[0]},{c2[1]}"}
                        for (a, b, c1, c2) in batch
                    ]
                }
                try:
                    resp = session.post(apps_script_url.strip(), json=payload, timeout=22.0, allow_redirects=True)
                    if resp.status_code == 200:
                        rj = resp.json()
                        if rj.get("ok") and isinstance(rj.get("results"), dict):
                            return batch, rj["results"], bool(rj.get("quota_exceeded"))
                except Exception:
                    pass
                return batch, None, False

            with ThreadPoolExecutor(max_workers=6) as ex:
                futs = [ex.submit(_run_batch, b) for b in batches]
                for fut in as_completed(futs):
                    batch, res_map, _qhit = fut.result()
                    if res_map is not None:
                        for a, b, c1, c2 in batch:
                            k = f"{a}__{b}"
                            km_val = res_map.get(k)
                            if km_val is not None and float(km_val) > 0:
                                cache[k] = {"km": round(float(km_val), 2), "source": "Google Maps"}
                                cache_dirty = True
                                live_hits += 1
                            else:
                                _, _, km_fb, src_fb = _fetch_leg_km(a, b, c1, c2, provider="osrm", session=session, skip_remote=True)
                                cache[k] = {"km": km_fb, "source": src_fb}
                                est_fallbacks += 1
                    else:
                        # Instant fallback for failed batch so progress never stalls
                        for a, b, c1, c2 in batch:
                            ra, rb, km_fb, src_fb = _fetch_leg_km(a, b, c1, c2, provider="osrm", session=session, skip_remote=True)
                            cache[f"{ra}__{rb}"] = {"km": km_fb, "source": src_fb}
                            est_fallbacks += 1

                    done_count += len(batch)
                    if progress_cb:
                        progress_cb(min(1.0, done_count / total_legs))
        else:
            max_workers = 10
            done_count = 3 if (provider == "osrm" and total_legs > 5) else 0
            consec_est = 0
            with ThreadPoolExecutor(max_workers=max_workers) as ex:
                futures = [
                    ex.submit(_fetch_leg_km, a, b, c1, c2, provider, google_key_safe(google_api_key), apps_script_url, session, False)
                    for (a, b, c1, c2) in leg_items
                ]
                for fut in as_completed(futures):
                    ra, rb, km, src = fut.result()
                    cache[f"{ra}__{rb}"] = {"km": km, "source": src}
                    if src in {"OSRM Road", "Google Maps"}:
                        cache_dirty = True
                        live_hits += 1
                        consec_est = 0
                    elif src == "Same-Hub Est":
                        cache_dirty = True
                        live_hits += 1
                    else:
                        est_fallbacks += 1
                        consec_est += 1
                    done_count += 1
                    if progress_cb and (done_count % 10 == 0 or done_count == total_legs):
                        progress_cb(done_count / total_legs)

    if cache_dirty:
        save_payload = {"_cache_version": CACHE_VERSION}
        # Persist verified road legs only so future retries can upgrade Est legs
        for k, v in cache.items():
            if v.get("source") in {"OSRM Road", "Google Maps", "OSRM", "Same-Hub Est"}:
                save_payload[k] = v
        save_json_cache(CACHE_FILE, save_payload)

    # Assemble route totals + flag suspicious >500 km consecutive legs (catches MCD typo codes!)
    route_km, route_mapped, audit_rows = {}, {}, []
    route_overrides = route_overrides or {}
    for route, stops in parsed_routes.items():
        if route in route_overrides:
            ov_km = round(float(route_overrides[route]), 2)
            route_km[route], route_mapped[route] = ov_km, ov_km > 0
            audit_rows.append({"Route": route, "Total_KM": ov_km, "Status": "OK", "Missing_Codes": "", "Stops": len(stops), "Source": "Manual Override (Exact)"})
            continue
        if len(stops) < 2:
            route_km[route], route_mapped[route] = 0.0, False
            audit_rows.append({"Route": route, "Total_KM": 0.0, "Status": "Single/Blank Stop", "Missing_Codes": "", "Stops": len(stops), "Source": ""})
            continue
        total_km, missing, sources, max_leg = 0.0, [], set(), 0.0
        for i in range(len(stops) - 1):
            a, b = stops[i], stops[i + 1]
            leg_key, rev_key = f"{a}__{b}", f"{b}__{a}"
            entry = cache.get(leg_key) or cache.get(rev_key)
            if entry:
                km_val = float(entry["km"])
                total_km += km_val
                max_leg = max(max_leg, km_val)
                sources.add(entry["source"])
            else:
                info_a, info_b = office_map.get(a), office_map.get(b)
                if info_a and info_b and info_a["lat"] is not None and info_b["lat"] is not None:
                    km_val = _haversine_road_est(info_a["lat"], info_a["lng"], info_b["lat"], info_b["lng"])
                    total_km += km_val
                    max_leg = max(max_leg, km_val)
                    sources.add(f"Est Road (x{ROAD_EST_FACTOR})")
                else:
                    if not info_a or info_a["lat"] is None:
                        missing.append(a)
                    if not info_b or info_b["lat"] is None:
                        missing.append(b)
        is_ok = (len(missing) == 0) and (total_km > 0)
        if not is_ok:
            status_lbl = "Missing Coords"
        elif max_leg > 650:
            status_lbl = "Check Route Code (>650km leg)"
        else:
            status_lbl = "OK"
        route_km[route], route_mapped[route] = round(total_km, 2), is_ok
        audit_rows.append({
            "Route": route, "Total_KM": round(total_km, 2),
            "Status": status_lbl,
            "Missing_Codes": ", ".join(sorted(set(missing))),
            "Stops": len(stops), "Source": ", ".join(sorted(sources)),
        })

    audit_df = pd.DataFrame(audit_rows)
    if not audit_df.empty:
        audit_df["_ord"] = np.where(audit_df["Status"] == "OK", 1, 0)
        audit_df = audit_df.sort_values(by=["_ord", "Total_KM"], ascending=[True, False]).drop(columns=["_ord"]).reset_index(drop=True)
    stats = {"live_hits": live_hits, "est_fallbacks": est_fallbacks, "total_legs": total_legs}
    return route_km, route_mapped, audit_df, cache, stats


def google_key_safe(k):
    return k or ""


# =========================================================
# 3. VECTORIZED HIGH-SPEED PANDAS + NUMPY FEEDER ENGINE
# =========================================================
def normalize_type_series(series):
    cleaned = series.astype(str).str.upper().str.replace(r"[^A-Z]", "", regex=True)
    return cleaned.map(TYPE_NORMALIZE).fillna("")


def auto_detect_schema(df, mcd_lookup_df=None):
    cols = list(df.columns)
    detected = {
        "date": _find_col(cols, ["Date", "Trip Date", "Manifest Date", "Vehicle Date", "Run Date", "MCD_StartDate"]),
        "vehicle": _find_col(cols, ["Vehicle No", "VehicleNo", "Vehicle Number", "Reg No"]),
        "type": _find_col(cols, ["Type", "Vehicle Type", "Movement Type", "Service Type"]),
        "ref": _find_col(cols, ["RefNumber", "Ref Number", "Ref", "Ref No", "RefNo", "Reference", "MasterCDNo", "MCDNo", "Document No"]),
        "contract_type": _find_col(cols, ["Contract Type", "ContractType", "ContractTypeDesc", "Billing Type", "Rate Type"]),
        "cost": _find_col(cols, ["ContractCost", "Contract Cost", "Cost", "Vehicle Cost", "VehicleCost", "tripcost", "Trip Cost", "Amount", "Freight", "Total Cost", "Rate"]),
        "route": _find_col(cols, ["Route", "Route Name"]),
        "routecode": _find_col(cols, ["RouteCode", "Route Code"]),
        "origin": _find_col(cols, ["Origin", "Origin Branch", "From Branch", "Origin Code", "MCD_FromBranch"]),
        "destination": _find_col(cols, ["Destination", "Dest Branch", "To Branch", "Destination Code", "MCD_ToBranch"]),
        "capacity": _find_col(cols, ["Capacity", "Vehcap", "Vehicle Capacity", "VehicleCapacity", "Cap (Kg)"]),
        "weight": _find_col(cols, ["Carried Weight", "Actual Weight", "Weight", "Total Weight", "Load Weight", "Complete_Route_Wt"]),
        "vendor": _find_col(cols, ["Vendor Name", "VendorName", "Vendor", "Transporter"]),
        "ro": _find_col(cols, ["Origin RO", "MCD_FromRO", "RO", "OPSROCode"]),
        "zone": _find_col(cols, ["Zone", "Origin Zone", "MCD_FromZone", "From Zone"]),
    }
    if not detected["cost"]:
        for c in cols:
            if any(k in str(c).lower() for k in ["cost", "rate", "amt", "amount", "freight", "charge", "hire", "bill"]):
                if pd.to_numeric(df[c].head(50), errors="coerce").notna().sum() > 0:
                    detected["cost"] = c
                    break
    if not detected["ref"] and mcd_lookup_df is not None and not mcd_lookup_df.empty:
        mcd_set = set(mcd_lookup_df["MasterCDNo_Key"].dropna().astype(str))
        best_col, best_hits = None, 0
        sample_df = df.head(3000)
        for c in cols:
            if c in {detected["date"], detected["vehicle"], detected["type"], detected["cost"], detected["vendor"]}:
                continue
            hits = len(set(sample_df[c].dropna().astype(str).str.strip().str.upper()) & mcd_set)
            if hits > best_hits:
                best_hits, best_col = hits, c
        if best_col and best_hits >= 3:
            detected["ref"] = best_col
    return detected


def enrich_with_mcd_lookup(raw_df, col_map, mcd_lookup_df):
    type_clean = normalize_type_series(raw_df[col_map["type"]])
    dt = pd.to_datetime(raw_df[col_map["date"]], errors="coerce", dayfirst=True)
    veh = raw_df[col_map["vehicle"]].astype(str).str.upper().str.replace(r"[^A-Z0-9]", "", regex=True)

    mask = type_clean.isin(TARGET_TYPES) & dt.notna() & (veh != "")
    sub = raw_df.loc[mask]
    if sub.empty:
        return pd.DataFrame(), 0, 0

    df = pd.DataFrame(index=sub.index)
    df["Date"] = dt.loc[mask].dt.date
    df["Month_Key"] = dt.loc[mask].dt.strftime("%Y-%m")
    df["Month_Label"] = dt.loc[mask].dt.strftime("%b-%Y")
    df["Vehicle_No"] = veh.loc[mask]
    df["Type_Clean"] = type_clean.loc[mask]
    df["Ref_Key"] = sub[col_map["ref"]].astype(str).str.strip().str.upper() if col_map.get("ref") else ""
    df["Contract_Type"] = sub[col_map["contract_type"]].astype(str).str.strip().str.upper() if col_map.get("contract_type") else "UNKNOWN"
    df["Raw_Cost"] = pd.to_numeric(sub[col_map["cost"]], errors="coerce").fillna(0.0)
    df["Capacity"] = pd.to_numeric(sub[col_map["capacity"]], errors="coerce").fillna(0.0) if col_map.get("capacity") else 0.0
    df["Carried_Weight"] = pd.to_numeric(sub[col_map["weight"]], errors="coerce").fillna(0.0) if col_map.get("weight") else 0.0
    df["Vendor_Name"] = sub[col_map["vendor"]].astype(str).str.strip() if col_map.get("vendor") else ""

    if col_map.get("route") and col_map["route"] in sub.columns:
        raw_route = sub[col_map["route"]].astype(str).str.strip().str.upper().replace({"NAN": "", "NONE": ""})
    elif col_map.get("origin") and col_map.get("destination"):
        o = sub[col_map["origin"]].astype(str).str.strip().str.upper().replace({"NAN": "", "NONE": ""})
        d = sub[col_map["destination"]].astype(str).str.strip().str.upper().replace({"NAN": "", "NONE": ""})
        raw_route = np.where((o != "") & (d != ""), o + "-" + d, "")
    else:
        raw_route = ""

    df["Raw_Route"] = raw_route
    df["Raw_RouteCode"] = sub[col_map["routecode"]].astype(str).str.strip().str.upper().replace({"NAN": "", "NONE": ""}) if col_map.get("routecode") else ""
    df["Raw_Origin"] = sub[col_map["origin"]].astype(str).str.strip().str.upper().replace({"NAN": "", "NONE": ""}) if col_map.get("origin") else ""
    df["Raw_RO"] = sub[col_map["ro"]].astype(str).str.strip().str.upper().replace({"NAN": "", "NONE": ""}) if col_map.get("ro") else ""
    df["Raw_Zone"] = sub[col_map["zone"]].astype(str).str.strip().str.upper().replace({"NAN": "", "NONE": ""}) if col_map.get("zone") else ""

    matched_count = 0
    mcd_rows_total = int(df["Type_Clean"].isin(MCD_TYPES).sum())
    if mcd_lookup_df is not None and not mcd_lookup_df.empty and col_map.get("ref"):
        df = df.merge(mcd_lookup_df, how="left", left_on="Ref_Key", right_on="MasterCDNo_Key")
        matched_count = int(df["MasterCDNo_Key"].notna().sum())
        df["Route_Str"] = np.where(df["MCD_Route"].fillna("").ne(""), df["MCD_Route"].fillna(""), df["Raw_Route"])
        df["Route_Code"] = np.where(df["MCD_RouteCode"].fillna("").ne(""), df["MCD_RouteCode"].fillna(""), df["Raw_RouteCode"])
        df["Origin_Branch"] = np.where(df["MCD_Branch"].fillna("").ne(""), df["MCD_Branch"].fillna(""), df["Raw_Origin"])
        df["Origin_RO"] = np.where(df["MCD_RO"].fillna("").ne(""), df["MCD_RO"].fillna(""), df["Raw_RO"])
        df["Zone"] = np.where(df["MCD_Zone"].fillna("").ne(""), df["MCD_Zone"].fillna(""), df["Raw_Zone"])
        df = df.drop(columns=["MasterCDNo_Key", "MCD_Route", "MCD_RouteCode", "MCD_Zone", "MCD_RO", "MCD_Branch"], errors="ignore")
    else:
        df["Route_Str"], df["Route_Code"] = df["Raw_Route"], df["Raw_RouteCode"]
        df["Origin_Branch"], df["Origin_RO"], df["Zone"] = df["Raw_Origin"], df["Raw_RO"], df["Raw_Zone"]

    first_stop = df["Route_Str"].astype(str).str.split(r"[-/>|,→]+").str[0].fillna("")
    df["Origin_Branch"] = np.where(df["Origin_Branch"].eq(""), first_stop, df["Origin_Branch"])
    return df, matched_count, mcd_rows_total


def attach_route_kms(df, office_map, branch_map, ro_zone_map, route_km_map, route_mapped_map):
    df = df.copy()
    first_stop = df["Route_Str"].astype(str).str.split(r"[-/>|,→]+").str[0].str.strip().str.upper().replace({"NAN": "", "NONE": ""})
    ob = df["Origin_Branch"].astype(str).str.strip().str.upper()
    df["Origin_Branch"] = np.where(ob.ne("") & ob.ne("NAN") & ob.ne("NONE"), ob, first_stop)

    # Fast dict map (10x faster than lambda!)
    bm_ro_dict = {k: v[0] for k, v in branch_map.items()}
    bm_zone_dict = {k: v[1] for k, v in branch_map.items()}
    om_ro_dict = {k: v.get("ro", "") for k, v in office_map.items()}

    bm_ro = df["Origin_Branch"].map(bm_ro_dict).fillna("")
    bm_zone = df["Origin_Branch"].map(bm_zone_dict).fillna("")
    om_ro = df["Origin_Branch"].map(om_ro_dict).fillna("")

    df["Origin_RO"] = np.where(bm_ro.ne(""), bm_ro, np.where(om_ro.ne(""), om_ro, df["Origin_RO"]))
    df["Origin_RO"] = np.where(df["Origin_RO"].eq(""), "UNMAPPED", df["Origin_RO"])

    ro_z = df["Origin_RO"].map(ro_zone_map).fillna("")
    df["Zone"] = np.where(bm_zone.ne(""), bm_zone, np.where(ro_z.ne(""), ro_z, df["Zone"]))
    df["Zone"] = np.where(df["Zone"].eq(""), "UNMAPPED", df["Zone"])

    is_bhoro = df["Origin_RO"].eq("BHORO") | df["Origin_Branch"].isin(BHORO_BRANCHES)
    df["Origin_RO"] = np.where(is_bhoro, "BHORO", df["Origin_RO"])
    df["Zone"] = np.where(is_bhoro, "WEST", df["Zone"])

    df["Trip_KM"] = df["Route_Str"].map(route_km_map).fillna(0.0)
    df["KM_Mapped"] = df["Route_Str"].map(route_mapped_map).eq(True).astype(int)
    df["MCD_KM"] = np.where(df["Type_Clean"].isin(MCD_TYPES), df["Trip_KM"], 0.0)
    df["OFD_KM"] = np.where(df["Type_Clean"] == "OFD", df["Trip_KM"], 0.0)
    df["PICKUP_KM"] = np.where(df["Type_Clean"] == "PICKUP", df["Trip_KM"], 0.0)
    df["COLOADER_KM"] = np.where(df["Type_Clean"] == "CO-LOADER", df["Trip_KM"], 0.0)
    return df


def _agg_summary_group(day_df, group_cols, extra_first=None, sort_by="Total_Cost", ascending=False):
    agg_dict = {
        "Vehicle_No": "nunique", "Date": "count", "Day_Trips": "sum",
        "Total_KMs": "sum", "Day_Cost": "sum", "Day_Weight": "sum",
        "Day_Capacity": "sum", "MCD_KMs": "sum", "OFD_KMs": "sum",
        "Pickup_KMs": "sum", "CoLoader_KMs": "sum",
    }
    if extra_first:
        for k in extra_first:
            agg_dict[k] = "first"

    g = day_df.groupby(group_cols, as_index=False).agg(agg_dict)
    g = g.rename(columns={"Vehicle_No": "Vehicles", "Date": "Working_Days", "Day_Trips": "Total_Trips", "Day_Cost": "Total_Cost"})
    g["Avg_KM_Per_Day"] = np.where(g["Working_Days"] > 0, g["Total_KMs"] / g["Working_Days"], 0.0).round(1)
    g["Cost_Per_KM"] = np.where(g["Total_KMs"] > 0, g["Total_Cost"] / g["Total_KMs"], 0.0).round(2)
    g["Cost_Per_KG"] = np.where(g["Day_Weight"] > 0, g["Total_Cost"] / g["Day_Weight"], 0.0).round(2)
    g["Utilization_%"] = np.where(g["Day_Capacity"] > 0, (g["Day_Weight"] / g["Day_Capacity"]) * 100.0, 0.0).round(1)
    for c in ["Total_KMs", "Total_Cost", "MCD_KMs", "OFD_KMs", "Pickup_KMs", "CoLoader_KMs"]:
        g[c] = g[c].round(2)
    lead = list(group_cols) + (list(extra_first) if extra_first else [])
    cols = lead + [
        "Vehicles", "Working_Days", "Total_Trips", "Total_KMs", "Avg_KM_Per_Day",
        "Total_Cost", "Cost_Per_KM", "Cost_Per_KG", "Utilization_%",
        "MCD_KMs", "OFD_KMs", "Pickup_KMs", "CoLoader_KMs",
    ]
    return g[cols].sort_values(by=sort_by, ascending=ascending).reset_index(drop=True)


def build_feeder_report(
    trips_df, monthly_divisor=26.0, months_filter=None, zone_filter=None,
    ro_filter=None, contract_filter=None, low_km_limit=50, cpk_limit=5.0,
):
    df = trips_df
    if months_filter:
        df = df[df["Month_Label"].isin(months_filter)]
    if zone_filter:
        df = df[df["Zone"].isin(zone_filter)]
    if ro_filter:
        df = df[df["Origin_RO"].isin(ro_filter)]
    if contract_filter:
        df = df[df["Contract_Type"].isin(contract_filter)]

    if df.empty:
        empty = pd.DataFrame()
        return {}, empty, empty, empty, empty, empty, empty, df

    # 100% vectorized day-level groupby (ZERO slow Python lambdas -> ~10x faster!)
    day_df = (
        df.groupby(["Vehicle_No", "Date"], as_index=False, sort=False)
        .agg(
            Month_Key=("Month_Key", "first"),
            Month=("Month_Label", "first"),
            Zone=("Zone", "first"),
            Origin_RO=("Origin_RO", "first"),
            Origin_Branch=("Origin_Branch", "first"),
            Contract_Type=("Contract_Type", "first"),
            Vendor_Name=("Vendor_Name", "first"),
            Day_Trips=("Trip_KM", "count"),
            Mapped_Trips=("KM_Mapped", "sum"),
            Max_Raw_Cost=("Raw_Cost", "max"),
            Sum_Raw_Cost=("Raw_Cost", "sum"),
            Day_Capacity=("Capacity", "max"),
            Day_Weight=("Carried_Weight", "sum"),
            MCD_KMs=("MCD_KM", "sum"),
            OFD_KMs=("OFD_KM", "sum"),
            Pickup_KMs=("PICKUP_KM", "sum"),
            CoLoader_KMs=("COLOADER_KM", "sum"),
            Total_KMs=("Trip_KM", "sum"),
        )
    )

    ct_upper = day_df["Contract_Type"].astype(str).str.upper()
    is_month = ct_upper.str.contains("MONTH", na=False)
    is_day_or_fixed = ct_upper.str.contains("DAY", na=False) | ct_upper.str.contains("FIXED", na=False)
    day_df["Day_Cost"] = np.where(
        is_month,
        day_df["Max_Raw_Cost"] / float(monthly_divisor),
        np.where(is_day_or_fixed, day_df["Max_Raw_Cost"], day_df["Sum_Raw_Cost"]),
    )
    for c in ["MCD_KMs", "OFD_KMs", "Pickup_KMs", "CoLoader_KMs", "Total_KMs"]:
        day_df[c] = day_df[c].round(2)

    # Vectorized Category classification via crosstab / boolean flags
    vt_pairs = df[["Vehicle_No", "Type_Clean"]].drop_duplicates()
    has_mcd = set(vt_pairs.loc[vt_pairs["Type_Clean"].isin(MCD_TYPES), "Vehicle_No"])
    has_ofd = set(vt_pairs.loc[vt_pairs["Type_Clean"] == "OFD", "Vehicle_No"])
    has_pkp = set(vt_pairs.loc[vt_pairs["Type_Clean"] == "PICKUP", "Vehicle_No"])
    has_col = set(vt_pairs.loc[vt_pairs["Type_Clean"] == "CO-LOADER", "Vehicle_No"])

    types_op_df = vt_pairs.sort_values(["Vehicle_No", "Type_Clean"]).groupby("Vehicle_No", sort=False)["Type_Clean"].agg(", ".join).reset_index()
    types_op_df = types_op_df.rename(columns={"Type_Clean": "Types_Operated"})

    # Fast unique route stats
    nb_routes = df.loc[df["Route_Str"].astype(str).str.strip().ne(""), ["Vehicle_No", "Route_Str", "Route_Code"]]
    if nb_routes.empty:
        veh_route_stats = pd.DataFrame(columns=["Vehicle_No", "Unique_Routes_Count", "All_Routes_Operated", "Primary_Route", "Primary_RouteCode"])
    else:
        ur_pairs = nb_routes[["Vehicle_No", "Route_Str"]].drop_duplicates().sort_values(["Vehicle_No", "Route_Str"])
        ur_cnt = ur_pairs.groupby("Vehicle_No", sort=False)["Route_Str"].count().rename("Unique_Routes_Count")
        ur_str = ur_pairs.groupby("Vehicle_No", sort=False)["Route_Str"].agg(" | ".join).rename("All_Routes_Operated")
        mode_rt = (
            nb_routes.groupby(["Vehicle_No", "Route_Str"], as_index=False, sort=False)
            .agg(cnt=("Route_Code", "count"), rc=("Route_Code", "first"))
            .sort_values(["Vehicle_No", "cnt"], ascending=[True, False])
            .drop_duplicates("Vehicle_No")
            .rename(columns={"Route_Str": "Primary_Route", "rc": "Primary_RouteCode"})[["Vehicle_No", "Primary_Route", "Primary_RouteCode"]]
        )
        veh_route_stats = pd.concat([ur_cnt, ur_str], axis=1).reset_index().merge(mode_rt, on="Vehicle_No", how="left")

    veh_df = (
        day_df.groupby("Vehicle_No", as_index=False, sort=False)
        .agg(
            Zone=("Zone", "first"),
            Origin_RO=("Origin_RO", "first"),
            Origin_Branch=("Origin_Branch", "first"),
            Contract_Type=("Contract_Type", "first"),
            ContractCost=("Max_Raw_Cost", "max"),
            Working_Days=("Date", "nunique"),
            Total_Trips=("Day_Trips", "sum"),
            Mapped_Trips=("Mapped_Trips", "sum"),
            Per_Day_Cost=("Day_Cost", "mean"),
            Total_Cost=("Day_Cost", "sum"),
            MCD_KMs=("MCD_KMs", "sum"),
            OFD_KMs=("OFD_KMs", "sum"),
            Pickup_KMs=("Pickup_KMs", "sum"),
            CoLoader_KMs=("CoLoader_KMs", "sum"),
            Total_KMs=("Total_KMs", "sum"),
            Carried_Weight=("Day_Weight", "sum"),
            Total_Capacity=("Day_Capacity", "sum"),
            Vendor_Name=("Vendor_Name", "first"),
        )
    )

    veh_df = veh_df.merge(veh_route_stats, on="Vehicle_No", how="left").merge(types_op_df, on="Vehicle_No", how="left")
    veh_df["Unique_Routes_Count"] = veh_df["Unique_Routes_Count"].fillna(0).astype(int)
    veh_df["All_Routes_Operated"] = veh_df["All_Routes_Operated"].fillna("")
    veh_df["Primary_Route"] = veh_df["Primary_Route"].fillna("")
    veh_df["Primary_RouteCode"] = veh_df["Primary_RouteCode"].fillna("")
    veh_df["Types_Operated"] = veh_df["Types_Operated"].fillna("")
    veh_df["Route_Pattern"] = np.where(veh_df["Unique_Routes_Count"] > 1, "Multi-Route", "Single Route")

    vm = veh_df["Vehicle_No"].isin(has_mcd)
    vo = veh_df["Vehicle_No"].isin(has_ofd)
    vp = veh_df["Vehicle_No"].isin(has_pkp)
    vc = veh_df["Vehicle_No"].isin(has_col)
    veh_df["Category"] = np.select(
        [
            vm & ~vo & ~vp & ~vc,
            vm,
            vo & ~vp & ~vc,
            vp & ~vo & ~vc,
            vc & ~vo & ~vp,
        ],
        ["Only MCD", "MCD + Mixed", "Only OFD", "Only Pickup", "Only Co-Loader"],
        default="Other Non-MCD Mixed",
    )

    veh_df["Unmapped_Trips"] = (veh_df["Total_Trips"] - veh_df["Mapped_Trips"]).astype(int)
    veh_df["Avg_KM_Per_Day"] = np.where(veh_df["Working_Days"] > 0, veh_df["Total_KMs"] / veh_df["Working_Days"], 0.0).round(1)
    veh_df["Cost_Per_KM"] = np.where(veh_df["Total_KMs"] > 0, veh_df["Total_Cost"] / veh_df["Total_KMs"], 0.0).round(2)
    veh_df["Cost_Per_KG"] = np.where(veh_df["Carried_Weight"] > 0, veh_df["Total_Cost"] / veh_df["Carried_Weight"], 0.0).round(2)
    veh_df["Utilization_%"] = np.where(veh_df["Total_Capacity"] > 0, (veh_df["Carried_Weight"] / veh_df["Total_Capacity"]) * 100.0, 0.0).round(1)

    for c in ["ContractCost", "Per_Day_Cost", "Total_Cost", "MCD_KMs", "OFD_KMs", "Pickup_KMs", "CoLoader_KMs", "Total_KMs"]:
        veh_df[c] = veh_df[c].round(2)
    for c in ["Carried_Weight", "Total_Capacity"]:
        veh_df[c] = veh_df[c].round(1)

    veh_df["Running_Band"] = pd.cut(
        veh_df["Avg_KM_Per_Day"],
        bins=[-1, 0.01, 50, 100, 200, 10000000],
        labels=["0 KM (Check Route)", "< 50 km/day", "50-100 km/day", "100-200 km/day", "200+ km/day"],
    ).astype(str)

    # Vectorized Action_Tag (zero row-wise apply!)
    is_ct_month = veh_df["Contract_Type"].astype(str).str.contains("MONTH", na=False)
    veh_df["Action_Tag"] = np.select(
        [
            veh_df["Total_KMs"] <= 0,
            (veh_df["Avg_KM_Per_Day"] < low_km_limit) & is_ct_month,
            veh_df["Avg_KM_Per_Day"] < low_km_limit,
            veh_df["Cost_Per_KG"] > cpk_limit,
            veh_df["Unique_Routes_Count"] > 1,
        ],
        [
            "0 KM (Fix Route)",
            f"Club with OFD/Pickup (<{low_km_limit} km/d)",
            f"Low Running (<{low_km_limit} km/d)",
            f"High Cost/KG (>₹{cpk_limit:.0f})",
            "Multi-Route",
        ],
        default="Optimal",
    )

    # Chronological Month-wise KMs pivot per vehicle
    ordered_months = day_df[["Month_Key", "Month"]].drop_duplicates().sort_values("Month_Key")["Month"].tolist()
    m_piv = day_df.pivot_table(index="Vehicle_No", columns="Month", values="Total_KMs", aggfunc="sum", fill_value=0.0).round(2)
    month_km_cols = []
    for m in ordered_months:
        col_name = f"{m}_KMs"
        if m in m_piv.columns:
            m_piv = m_piv.rename(columns={m: col_name})
            month_km_cols.append(col_name)
    m_piv = m_piv[month_km_cols].reset_index()
    veh_df = veh_df.merge(m_piv, on="Vehicle_No", how="left")
    for mc in month_km_cols:
        veh_df[mc] = veh_df[mc].fillna(0.0).round(2)

    front_cols = (
        [
            "Vehicle_No", "Zone", "Origin_RO", "Origin_Branch", "Contract_Type", "ContractCost",
            "Working_Days", "Total_Trips", "Unique_Routes_Count", "Route_Pattern",
        ]
        + month_km_cols
        + [
            "MCD_KMs", "OFD_KMs", "Pickup_KMs", "CoLoader_KMs",
            "Total_KMs", "Avg_KM_Per_Day", "Running_Band", "Per_Day_Cost", "Total_Cost",
            "Cost_Per_KM", "Cost_Per_KG", "Utilization_%", "Action_Tag",
        ]
    )
    back_cols = [
        "Primary_Route", "Primary_RouteCode", "All_Routes_Operated",
        "Carried_Weight", "Total_Capacity", "Unmapped_Trips", "Types_Operated",
        "Vendor_Name", "Category",
    ]
    veh_df = veh_df[front_cols + back_cols].sort_values(by=["Total_Cost", "Total_KMs"], ascending=[False, False]).reset_index(drop=True)

    bucket_order = ["Only MCD", "MCD + Mixed", "Only OFD", "Only Pickup", "Only Co-Loader", "Other Non-MCD Mixed"]
    sheets = {}
    for b in bucket_order:
        sub = veh_df[veh_df["Category"] == b].reset_index(drop=True)
        if not sub.empty:
            if b in {"Only MCD", "Only OFD", "Only Pickup", "Only Co-Loader"}:
                sub = sub.drop(columns=["MCD_KMs", "OFD_KMs", "Pickup_KMs", "CoLoader_KMs"], errors="ignore")
            sheets[b] = sub

    cat_rows = []
    for name in bucket_order:
        sub_all = veh_df[veh_df["Category"] == name]
        if sub_all.empty:
            continue
        cost, km, wd = sub_all["Total_Cost"].sum(), sub_all["Total_KMs"].sum(), sub_all["Working_Days"].sum()
        cap, wt = sub_all["Total_Capacity"].sum(), sub_all["Carried_Weight"].sum()
        cat_rows.append({
            "Category": name, "Vehicles": int(len(sub_all)), "Working_Days": int(wd),
            "Total_Trips": int(sub_all["Total_Trips"].sum()), "Total_KMs": round(km, 2),
            "Avg_KM_Per_Day": round(km / wd, 1) if wd > 0 else 0.0, "Total_Cost": round(cost, 2),
            "Cost_Per_KM": round(cost / km, 2) if km > 0 else 0.0,
            "Cost_Per_KG": round(cost / wt, 2) if wt > 0 else 0.0,
            "Utilization_%": round((wt / cap) * 100, 1) if cap > 0 else 0.0,
            "MCD_KMs": round(sub_all["MCD_KMs"].sum(), 2), "OFD_KMs": round(sub_all["OFD_KMs"].sum(), 2),
            "Pickup_KMs": round(sub_all["Pickup_KMs"].sum(), 2), "CoLoader_KMs": round(sub_all["CoLoader_KMs"].sum(), 2),
        })
    cat_summary_df = pd.DataFrame(cat_rows)

    month_df = _agg_summary_group(day_df, ["Month_Key"], extra_first=["Month"], sort_by="Month_Key", ascending=True).drop(columns=["Month_Key"])
    zone_df = _agg_summary_group(day_df, ["Zone"], sort_by="Total_Cost", ascending=False)
    ro_df = _agg_summary_group(day_df, ["Origin_RO"], extra_first=["Zone"], sort_by="Total_Cost", ascending=False)

    return sheets, veh_df, day_df, cat_summary_df, zone_df, ro_df, month_df, df


def add_top_grand_total_row(df, label="GRAND TOTAL"):
    if df.empty:
        return df
    total = {col: (0.0 if pd.api.types.is_numeric_dtype(df[col]) else "") for col in df.columns}
    total[df.columns[0]] = f"{label} ({len(df)})"

    dynamic_km_cols = [c for c in df.columns if str(c).endswith("_KMs")]
    sum_targets = list(dict.fromkeys([
        "Vehicles", "Working_Days", "Total_Trips", "Unique_Routes_Count", "ContractCost", "Total_Cost",
        "MCD_KMs", "OFD_KMs", "Pickup_KMs", "CoLoader_KMs", "Total_KMs",
        "Unmapped_Trips", "Carried_Weight", "Total_Capacity",
    ] + dynamic_km_cols))
    for c in sum_targets:
        if c in df.columns:
            val = float(df[c].sum())
            total[c] = int(round(val)) if pd.api.types.is_integer_dtype(df[c]) else round(val, 2)

    wd, km, wt, cap, cost = (
        float(total.get("Working_Days", 0)), float(total.get("Total_KMs", 0)),
        float(total.get("Carried_Weight", 0)), float(total.get("Total_Capacity", 0)),
        float(total.get("Total_Cost", 0)),
    )
    if "Per_Day_Cost" in df.columns:
        total["Per_Day_Cost"] = round(cost / wd, 2) if wd > 0 else 0.0
    if "Avg_KM_Per_Day" in df.columns:
        total["Avg_KM_Per_Day"] = round(km / wd, 1) if wd > 0 else 0.0
    if "Cost_Per_KM" in df.columns:
        total["Cost_Per_KM"] = round(cost / km, 2) if km > 0 else 0.0
    if "Cost_Per_KG" in df.columns:
        total["Cost_Per_KG"] = round(cost / wt, 2) if wt > 0 else 0.0
    if "Utilization_%" in df.columns:
        total["Utilization_%"] = round((wt / cap) * 100, 1) if cap > 0 else 0.0
    return pd.concat([pd.DataFrame([total]), df], ignore_index=True)


def filter_display_columns(df, show_extra=False, keep_category=False):
    if show_extra or df.empty:
        return df
    hide = set(EXTRA_REF_COLS)
    if keep_category:
        hide.discard("Category")
    return df[[c for c in df.columns if c not in hide]]


def build_unique_routes_table(vehicle_set, trips_df, only_mcd=True):
    """Clean row-wise table: Vehicle_No + Unique Routes ONLY (zero faltu columns)."""
    if not vehicle_set or trips_df.empty:
        return pd.DataFrame(), {}
    sub = trips_df[trips_df["Vehicle_No"].isin(vehicle_set)]
    if only_mcd:
        sub = sub[sub["Type_Clean"].isin(MCD_TYPES)]
    if sub.empty:
        return pd.DataFrame(), {}

    grp = (
        sub.groupby(["Vehicle_No", "Route_Str", "Route_Code"], as_index=False, sort=False)
        .agg(Trips=("Trip_KM", "count"), Per_Trip_KM=("Trip_KM", "mean"), Total_KM=("Trip_KM", "sum"))
    )
    grp["Per_Trip_KM"] = grp["Per_Trip_KM"].round(2)
    grp["Total_KM"] = grp["Total_KM"].round(2)
    grp = grp.sort_values(by=["Vehicle_No", "Total_KM", "Trips"], ascending=[True, False, False]).reset_index(drop=True)
    grp = grp[["Vehicle_No", "Route_Str", "Route_Code", "Trips", "Per_Trip_KM", "Total_KM"]]

    jump_map = {}
    for idx, v in enumerate(grp["Vehicle_No"].astype(str)):
        if v not in jump_map:
            jump_map[v] = idx + 2
    return grp, jump_map


def build_only_mcd_raw_data(sheets_dict, filtered_trips):
    if "Only MCD" not in sheets_dict or filtered_trips.empty:
        return pd.DataFrame()
    only_mcd_vehs = set(sheets_dict["Only MCD"]["Vehicle_No"].astype(str))
    raw_sub = filtered_trips[
        filtered_trips["Vehicle_No"].isin(only_mcd_vehs) & filtered_trips["Type_Clean"].isin(MCD_TYPES)
    ]
    if raw_sub.empty:
        return pd.DataFrame()
    raw_sub = raw_sub.sort_values(by=["Vehicle_No", "Date", "Route_Str", "Ref_Key"]).reset_index(drop=True)
    raw_sub = raw_sub.rename(columns={"Raw_Cost": "ContractCost"})
    keep_cols = [
        "Vehicle_No", "Date", "Month_Label", "Zone", "Origin_RO", "Origin_Branch",
        "Route_Str", "Trip_KM", "Contract_Type", "ContractCost", "Type_Clean",
        "Ref_Key", "Route_Code", "Carried_Weight", "Capacity", "Vendor_Name",
    ]
    return raw_sub[[c for c in keep_cols if c in raw_sub.columns]]


def generate_summary_text(all_veh_df, cat_summary_df, zone_df, month_df, selected_months, cpk_limit=5.0, util_limit=60.0, low_km_limit=50):
    tot_veh = len(all_veh_df)
    tot_cost = all_veh_df["Total_Cost"].sum()
    tot_km = all_veh_df["Total_KMs"].sum()
    tot_wd = int(all_veh_df["Working_Days"].sum())
    avg_km_day = tot_km / max(tot_wd, 1)
    overall_cpkm = tot_cost / tot_km if tot_km > 0 else 0.0
    tot_wt, tot_cap = all_veh_df["Carried_Weight"].sum(), all_veh_df["Total_Capacity"].sum()
    overall_cpkg = tot_cost / tot_wt if tot_wt > 0 else 0.0
    overall_util = (tot_wt / tot_cap * 100) if tot_cap > 0 else 0.0

    period_txt = ", ".join(selected_months) if selected_months else "All Uploaded Months"
    mcd_only = all_veh_df[all_veh_df["Category"] == "Only MCD"]
    mcd_low = mcd_only[(mcd_only["Avg_KM_Per_Day"] > 0) & (mcd_only["Avg_KM_Per_Day"] < low_km_limit)]
    mcd_multi = mcd_only[mcd_only["Unique_Routes_Count"] > 1]

    lines = [
        f"FEEDER FLEET KM & COST SUMMARY ({period_txt})",
        "-" * 58,
        f"1. Overall Fleet: {tot_veh:,} Vehicles | {tot_wd:,} Working Days | Cost: ₹{tot_cost:,.0f} (₹{tot_cost/1e5:.2f} Lakhs)",
        f"   Road Running: {tot_km:,.0f} km | Avg: {avg_km_day:.1f} km/day | Cost/KM: ₹{overall_cpkm:.2f} | Cost/KG: ₹{overall_cpkg:.2f} | Util: {overall_util:.1f}%",
        "",
        "2. Category-wise Split:",
    ]
    for _, r in cat_summary_df.iterrows():
        lines.append(
            f"   - {r['Category']}: {int(r['Vehicles'])} vehicles | {r['Total_KMs']:,.0f} km (Avg {r['Avg_KM_Per_Day']:.1f} km/day) | ₹{r['Total_Cost']:,.0f} (₹{r['Cost_Per_KM']:.2f}/km)"
        )
    lines.append("")
    lines.append("3. Only MCD Key Insights:")
    if not mcd_only.empty:
        lines.append(
            f"   - Total Only MCD: {len(mcd_only)} vehicles | {mcd_only['Total_KMs'].sum():,.0f} km | ₹{mcd_only['Total_Cost'].sum():,.0f} | Multi-Route: {len(mcd_multi)} vehicles"
        )
        if not mcd_low.empty:
            lines.append(
                f"   - Clubbing Opportunity (<{low_km_limit} km/day): {len(mcd_low)} vehicles costing ₹{mcd_low['Total_Cost'].sum():,.0f}"
            )
    if not zone_df.empty:
        z_str = " | ".join(f"{r['Zone']}: {int(r['Vehicles'])} veh, ₹{r['Total_Cost']/1e5:.1f}L" for _, r in zone_df.head(5).iterrows())
        lines.append(f"   - Zone-wise: {z_str}")
    if len(month_df) > 1:
        lines.append("")
        lines.append("4. Month-wise Trend:")
        for _, r in month_df.iterrows():
            lines.append(f"   - {r['Month']}: {int(r['Vehicles'])} vehicles | {r['Total_KMs']:,.0f} km | ₹{r['Total_Cost']:,.0f} | ₹{r['Cost_Per_KM']:.2f}/km")
    return "\n".join(lines)


# =========================================================
# 4. FAST OPENPYXL EXCEL 2013 EXPORTER (ON-DEMAND + BULK RAW)
# =========================================================
THIN_SIDE = Side(border_style="thin", color="D9D9D9")
CELL_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_EXTRA_FILL = PatternFill("solid", fgColor="595959")
TOT_FILL = PatternFill("solid", fgColor="D9E1F2")
ZEBRA_FILL = PatternFill("solid", fgColor="F7F9FC")
RED_FILL = PatternFill("solid", fgColor="FFC7CE")

HDR_FONT = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
TOT_FONT = Font(name="Calibri", size=10, bold=True, color="000000")
DATA_FONT = Font(name="Calibri", size=10, color="000000")
LINK_FONT = Font(name="Calibri", size=10, bold=True, underline="single", color="0563C1")
RED_FONT = Font(name="Calibri", size=10, bold=True, color="9C0006")


def _write_openpyxl_sheet(
    wb, sheet_name, df, add_total=True, cpk_limit=5.0, util_limit=60.0,
    route_jump_map=None, route_sheet_name="Only_MCD_Unique_Routes", fast_raw=False,
):
    safe = sheet_name[:31]
    ws = wb.create_sheet(title=safe)
    out_df = add_top_grand_total_row(df) if add_total else df
    cols = list(out_df.columns)
    n_cols = len(cols)
    n_rows = len(out_df)

    # Row 1: Styled Headers
    ws.row_dimensions[1].height = 24
    for c_idx, col in enumerate(cols, start=1):
        cell = ws.cell(row=1, column=c_idx, value=col)
        is_extra = (col in EXTRA_REF_COLS) and (sheet_name not in {"Summary", "Action_Alerts"})
        cell.fill = HDR_EXTRA_FILL if is_extra else HDR_FILL
        cell.font = HDR_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = CELL_BORDER
        ws.column_dimensions[get_column_letter(c_idx)].width = max(13, min(30, len(str(col)) + 4))

    if fast_raw or n_rows > 8000:
        # Ultra-fast bulk append for large raw sheets (skips 900k per-cell Border objects!)
        for row_vals in out_df.itertuples(index=False, name=None):
            ws.append(["" if pd.isna(v) else v for v in row_vals])
    else:
        u_col_idx = cols.index("Unique_Routes_Count") + 1 if (route_jump_map and "Unique_Routes_Count" in cols and "Vehicle_No" in cols) else None
        v_col_pos = cols.index("Vehicle_No") if "Vehicle_No" in cols else None

        for r_i, row_vals in enumerate(out_df.itertuples(index=False, name=None), start=2):
            is_tot = add_total and (r_i == 2)
            is_zebra = (not is_tot) and (r_i % 2 == 1)
            for c_idx, val in enumerate(row_vals, start=1):
                col_name = cols[c_idx - 1]
                if (not is_tot) and u_col_idx and (c_idx == u_col_idx) and v_col_pos is not None:
                    veh_no = str(row_vals[v_col_pos])
                    if veh_no in route_jump_map:
                        target_row = route_jump_map[veh_no]
                        cnt_val = int(val) if pd.notna(val) else 0
                        formula = '=HYPERLINK("#' + "'" + str(route_sheet_name) + "'" + '!A' + str(target_row) + '", ' + str(cnt_val) + ')'
                        cell = ws.cell(row=r_i, column=c_idx, value=formula)
                        cell.font = LINK_FONT
                        cell.alignment = Alignment(horizontal="center")
                        if is_zebra:
                            cell.fill = ZEBRA_FILL
                        cell.border = CELL_BORDER
                        continue

                clean_val = "" if pd.isna(val) else val
                cell = ws.cell(row=r_i, column=c_idx, value=clean_val)
                cell.font = TOT_FONT if is_tot else DATA_FONT
                if is_tot:
                    cell.fill = TOT_FILL
                elif is_zebra:
                    cell.fill = ZEBRA_FILL
                cell.border = CELL_BORDER

                if isinstance(clean_val, (int, np.integer)):
                    cell.number_format = "#,##0"
                elif isinstance(clean_val, (float, np.floating)):
                    cell.number_format = "#,##0.0" if col_name in {"Avg_KM_Per_Day", "Utilization_%"} else "#,##0.00"

    start_cf = 3 if add_total else 2
    end_cf = n_rows + 1
    if end_cf >= start_cf and not fast_raw and n_rows <= 8000:
        if "Cost_Per_KG" in cols:
            ltr = get_column_letter(cols.index("Cost_Per_KG") + 1)
            ws.conditional_formatting.add(
                f"{ltr}{start_cf}:{ltr}{end_cf}",
                CellIsRule(operator="greaterThan", formula=[str(cpk_limit)], fill=RED_FILL, font=RED_FONT),
            )
        if "Utilization_%" in cols:
            ltr = get_column_letter(cols.index("Utilization_%") + 1)
            ws.conditional_formatting.add(
                f"{ltr}{start_cf}:{ltr}{end_cf}",
                CellIsRule(operator="between", formula=["0.01", str(util_limit)], fill=RED_FILL, font=RED_FONT),
            )

    ws.freeze_panes = "C3" if add_total else "C2"
    ws.auto_filter.ref = f"A1:{get_column_letter(n_cols)}{max(end_cf, 1)}"


def export_complete_excel(
    sheets_dict, all_veh_df, cat_summary_df, zone_df, ro_df, month_df,
    alerts_df, route_audit_df, office_audit_df, filtered_trips, cpk_limit=5.0, util_limit=60.0
):
    wb = Workbook()
    wb.remove(wb.active)

    only_mcd_vehs = set(sheets_dict["Only MCD"]["Vehicle_No"].astype(str)) if "Only MCD" in sheets_dict else set()
    uniq_routes_df, route_jump_map = build_unique_routes_table(only_mcd_vehs, filtered_trips, only_mcd=True)
    only_mcd_raw_df = build_only_mcd_raw_data(sheets_dict, filtered_trips)
    rest_veh_df = all_veh_df[all_veh_df["Category"] != "Only MCD"].reset_index(drop=True)

    if not cat_summary_df.empty:
        _write_openpyxl_sheet(wb, "Summary", cat_summary_df, True, cpk_limit, util_limit)
    if not zone_df.empty:
        _write_openpyxl_sheet(wb, "Zone_Summary", zone_df, True, cpk_limit, util_limit)
    if not ro_df.empty:
        _write_openpyxl_sheet(wb, "RO_Summary", ro_df, True, cpk_limit, util_limit)
    if not month_df.empty:
        _write_openpyxl_sheet(wb, "Month_Trend", month_df, True, cpk_limit, util_limit)
    if "Only MCD" in sheets_dict:
        _write_openpyxl_sheet(
            wb, "Only MCD", sheets_dict["Only MCD"], True, cpk_limit, util_limit,
            route_jump_map=route_jump_map, route_sheet_name="Only_MCD_Unique_Routes",
        )
    if not uniq_routes_df.empty:
        _write_openpyxl_sheet(wb, "Only_MCD_Unique_Routes", uniq_routes_df, False, cpk_limit, util_limit)
    if not rest_veh_df.empty:
        _write_openpyxl_sheet(wb, "Rest_Vehicles", rest_veh_df, True, cpk_limit, util_limit)

    for sheet_name, sdf in sheets_dict.items():
        if sheet_name == "Only MCD":
            continue
        _write_openpyxl_sheet(wb, sheet_name, sdf, True, cpk_limit, util_limit)

    if not alerts_df.empty:
        _write_openpyxl_sheet(wb, "Action_Alerts", alerts_df, True, cpk_limit, util_limit)
    if not only_mcd_raw_df.empty:
        _write_openpyxl_sheet(wb, "Only_MCD_Raw_Data", only_mcd_raw_df, False, cpk_limit, util_limit, fast_raw=True)
    if not route_audit_df.empty:
        _write_openpyxl_sheet(wb, "Route_KM_Audit", route_audit_df, False, cpk_limit, util_limit)
    if not office_audit_df.empty:
        _write_openpyxl_sheet(wb, "Office_Audit", office_audit_df, False, cpk_limit, util_limit)

    if not wb.sheetnames:
        wb.create_sheet("No_Data")
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def export_only_mcd_pack_excel(sheets_dict, all_veh_df, filtered_trips, cpk_limit=5.0, util_limit=60.0):
    wb = Workbook()
    wb.remove(wb.active)

    only_mcd_df = sheets_dict.get("Only MCD", pd.DataFrame())
    only_mcd_vehs = set(only_mcd_df["Vehicle_No"].astype(str)) if not only_mcd_df.empty else set()
    uniq_routes_df, route_jump_map = build_unique_routes_table(only_mcd_vehs, filtered_trips, only_mcd=True)
    only_mcd_raw_df = build_only_mcd_raw_data(sheets_dict, filtered_trips)
    rest_veh_df = all_veh_df[all_veh_df["Category"] != "Only MCD"].reset_index(drop=True)

    if not only_mcd_df.empty:
        _write_openpyxl_sheet(
            wb, "Only MCD", only_mcd_df, True, cpk_limit, util_limit,
            route_jump_map=route_jump_map, route_sheet_name="Only_MCD_Unique_Routes",
        )
    if not uniq_routes_df.empty:
        _write_openpyxl_sheet(wb, "Only_MCD_Unique_Routes", uniq_routes_df, False, cpk_limit, util_limit)
    if not rest_veh_df.empty:
        _write_openpyxl_sheet(wb, "Rest_Vehicles", rest_veh_df, True, cpk_limit, util_limit)
    if not only_mcd_raw_df.empty:
        _write_openpyxl_sheet(wb, "Only_MCD_Raw_Data", only_mcd_raw_df, False, cpk_limit, util_limit, fast_raw=True)

    if not wb.sheetnames:
        wb.create_sheet("No_Data")
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def export_single_vehicle_excel(v_uniq, v_days, v_trips):
    wb = Workbook()
    wb.remove(wb.active)
    if not v_uniq.empty:
        _write_openpyxl_sheet(wb, "Unique_Routes", v_uniq, False)
    if not v_days.empty:
        _write_openpyxl_sheet(wb, "Day_Wise", v_days, False)
    if not v_trips.empty:
        _write_openpyxl_sheet(wb, "Raw_Trips", v_trips, False, fast_raw=True)
    if not wb.sheetnames:
        wb.create_sheet("No_Data")
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


# =========================================================
# 5. UI COMPONENTS
# =========================================================

RUNNING_BAND_ORDER = [
    "0 KM (Check Route)",
    "< 50 km/day",
    "50-100 km/day",
    "100-200 km/day",
    "200+ km/day",
]


def build_column_config(df):
    """Builds clean executive labels, currency/km formatting, progress bars, and pinned lead columns."""
    cfg = {}
    cols = list(df.columns)
    pin_first = cols[0] if cols else None

    for c in cols:
        is_pin = (c == pin_first) or (c in {"Vehicle_No", "Category", "Zone", "Origin_RO", "Month"})
        if c == "Vehicle_No":
            cfg[c] = st.column_config.TextColumn("Vehicle No", pinned=True, width="medium")
        elif c == "Category":
            cfg[c] = st.column_config.TextColumn("Category", pinned=is_pin, width="medium")
        elif c == "Zone":
            cfg[c] = st.column_config.TextColumn("Zone", pinned=(c == pin_first), width="small")
        elif c == "Origin_RO":
            cfg[c] = st.column_config.TextColumn("Origin RO", pinned=(c == pin_first), width="small")
        elif c == "Origin_Branch":
            cfg[c] = st.column_config.TextColumn("Branch", width="small")
        elif c == "Contract_Type":
            cfg[c] = st.column_config.TextColumn("Contract Type", width="medium")
        elif c == "ContractCost":
            cfg[c] = st.column_config.NumberColumn("Contract Cost", format="₹%,.0f", width="small")
        elif c == "Vehicles":
            cfg[c] = st.column_config.NumberColumn("Vehicles", format="%,d", width="small")
        elif c == "Working_Days":
            cfg[c] = st.column_config.NumberColumn("Days", format="%,d", width="small")
        elif c == "Total_Trips":
            cfg[c] = st.column_config.NumberColumn("Trips", format="%,d", width="small")
        elif c == "Unique_Routes_Count":
            cfg[c] = st.column_config.NumberColumn("Unique Routes", format="%,d", width="small")
        elif c == "Route_Pattern":
            cfg[c] = st.column_config.TextColumn("Pattern", width="small")
        elif c == "Total_KMs":
            cfg[c] = st.column_config.NumberColumn("Total KM", format="%,.1f km", width="medium")
        elif c == "Avg_KM_Per_Day":
            cfg[c] = st.column_config.NumberColumn("Avg KM/Day", format="%.1f km", width="small")
        elif c == "Running_Band":
            cfg[c] = st.column_config.TextColumn("KM Band", width="medium")
        elif c == "Types_Operated":
            cfg[c] = st.column_config.TextColumn("Types Operated", width="medium")
        elif c == "Per_Day_Cost":
            cfg[c] = st.column_config.NumberColumn("Cost/Day", format="₹%,.0f", width="small")
        elif c == "Total_Cost":
            cfg[c] = st.column_config.NumberColumn("Total Cost", format="₹%,.0f", width="medium")
        elif c == "Cost_Per_KM":
            cfg[c] = st.column_config.NumberColumn("₹ / KM", format="₹%.2f", width="small")
        elif c == "Cost_Per_KG":
            cfg[c] = st.column_config.NumberColumn("₹ / KG", format="₹%.2f", width="small")
        elif c == "Utilization_%":
            cfg[c] = st.column_config.ProgressColumn("Util %", format="%.1f%%", min_value=0, max_value=100, width="small")
        elif c == "KM_Share_%":
            cfg[c] = st.column_config.ProgressColumn("KM Share", format="%.1f%%", min_value=0, max_value=100, width="small")
        elif c == "Action_Tag":
            cfg[c] = st.column_config.TextColumn("Action / Status", width="medium")
        elif c == "Alert_Reason":
            cfg[c] = st.column_config.TextColumn("Alert Reason", width="large")
        elif c == "Day_Cost":
            cfg[c] = st.column_config.NumberColumn("Day Cost", format="₹%,.0f", width="small")
        elif c == "Trip_KM":
            cfg[c] = st.column_config.NumberColumn("Trip KM", format="%.1f km", width="small")
        elif c == "Per_Trip_KM":
            cfg[c] = st.column_config.NumberColumn("Per Trip KM", format="%.1f km", width="small")
        elif c == "Total_KM":
            cfg[c] = st.column_config.NumberColumn("Total KM", format="%,.1f km", width="small")
        elif c == "Route_Str":
            cfg[c] = st.column_config.TextColumn("Route", width="large")
        elif str(c).endswith("_KMs"):
            lbl = str(c).replace("_KMs", " KM")
            cfg[c] = st.column_config.NumberColumn(lbl, format="%,.0f", width="small")
    return cfg


def style_executive_df(df, has_total_row=True, cpk_limit=5.0, util_limit=60.0):
    """Applies clean visual highlights (Grand Total row, red alerts, status badges) without slowing down."""
    if df.empty or len(df) > 2500:
        return df

    def _row_style(row):
        styles = [""] * len(row)
        if has_total_row and row.name == 0:
            return ["background-color: rgba(31, 78, 120, 0.28); font-weight: 700; border-bottom: 2px solid #4A90E2;"] * len(row)

        for idx, col in enumerate(row.index):
            val = row[col]
            if col == "Cost_Per_KG" and isinstance(val, (int, float, np.number)) and val > cpk_limit:
                styles[idx] = "background-color: rgba(220, 53, 69, 0.25); color: #FF6B6B; font-weight: 700;"
            elif col == "Utilization_%" and isinstance(val, (int, float, np.number)) and 0 < val < util_limit:
                styles[idx] = "background-color: rgba(220, 53, 69, 0.22); color: #FF6B6B; font-weight: 700;"
            elif col == "Action_Tag":
                s = str(val)
                if s == "Optimal":
                    styles[idx] = "background-color: rgba(40, 167, 69, 0.20); color: #4CD964; font-weight: 600;"
                elif "Club" in s or "0 KM" in s or "High Cost" in s:
                    styles[idx] = "background-color: rgba(220, 53, 69, 0.22); color: #FF6B6B; font-weight: 600;"
                elif "Multi-Route" in s or "Low Running" in s:
                    styles[idx] = "background-color: rgba(255, 193, 7, 0.20); color: #FFD166; font-weight: 600;"
            elif col == "Running_Band":
                s = str(val)
                if s == "0 KM (Check Route)":
                    styles[idx] = "color: #FF6B6B; font-weight: 600;"
                elif s == "< 50 km/day":
                    styles[idx] = "color: #FFD166; font-weight: 600;"
                elif s in {"100-200 km/day", "200+ km/day"}:
                    styles[idx] = "color: #4CD964; font-weight: 600;"
        return styles

    return df.style.apply(_row_style, axis=1)


def render_pretty_table(df, has_total_row=True, cpk_limit=5.0, util_limit=60.0, height=None, selectable=False, key=None):
    """Unified executive table renderer for Streamlit."""
    styled = style_executive_df(df, has_total_row=has_total_row, cpk_limit=cpk_limit, util_limit=util_limit)
    cfg = build_column_config(df)
    kwargs = {"width": "stretch", "hide_index": True, "column_config": cfg}
    if height is not None:
        kwargs["height"] = height
    if selectable:
        kwargs["on_select"] = "rerun"
        kwargs["selection_mode"] = "single-row"
    if key is not None:
        kwargs["key"] = key
    return st.dataframe(styled, **kwargs)


def render_story_section(sdf, tab_label, low_km_limit):
    total_v = len(sdf)
    tot_km = sdf["Total_KMs"].sum()
    tot_cost = sdf["Total_Cost"].sum()
    avg_km_day = tot_km / max(sdf["Working_Days"].sum(), 1)
    low_run = sdf[(sdf["Avg_KM_Per_Day"] > 0) & (sdf["Avg_KM_Per_Day"] < low_km_limit)]
    multi_rt = sdf[sdf["Unique_Routes_Count"] > 1]
    zero_km = sdf[sdf["Total_KMs"] == 0]

    c1, c2, c3, c4, c5, c6 = st.columns(6)
    c1.metric(f"{tab_label} Vehicles", f"{total_v:,}")
    c2.metric("Total Cost", f"₹{tot_cost:,.0f}")
    c3.metric("Total KMs", f"{tot_km:,.0f} km")
    c4.metric("Avg KM / Day", f"{avg_km_day:.1f} km")
    c5.metric(f"< {low_km_limit} km/day", f"{len(low_run):,}")
    c6.metric("Multi-Route (2+)", f"{len(multi_rt):,}")

    if len(zero_km) > 0:
        st.warning(f"{len(zero_km)} vehicle(s) have 0 KM (unmapped branch/route). Check 'Route KM Audit' tab.")

    b1, b2 = st.columns([1.15, 1])
    with b1:
        order = ["0 KM (Check Route)", "< 50 km/day", "50-100 km/day", "100-200 km/day", "200+ km/day"]
        band_df = sdf["Running_Band"].value_counts().reindex(order, fill_value=0).rename_axis("Daily_Running").to_frame(name="Vehicles")
        st.caption("Vehicles by Daily Running (KM/Day)")
        st.bar_chart(band_df, height=200)
    with b2:
        st.caption("Top 5 Highest Running Vehicles (Total KMs)")
        top5 = sdf.nlargest(5, "Total_KMs")[["Vehicle_No", "Origin_RO", "Working_Days", "Unique_Routes_Count", "Total_KMs", "Avg_KM_Per_Day"]]
        render_pretty_table(top5, has_total_row=False, height=200)


def render_vehicle_drilldown(vehicle_no, veh_row, day_df, trips_df):
    st.divider()
    st.subheader(f"Vehicle Detail: {vehicle_no} ({veh_row['Category']}) — {int(veh_row['Unique_Routes_Count'])} Unique Route(s)")

    v_trips = trips_df[trips_df["Vehicle_No"] == vehicle_no].sort_values(["Date", "Route_Str", "Ref_Key"])
    v_days = day_df[day_df["Vehicle_No"] == vehicle_no].sort_values("Date", ascending=False).copy()

    # Build Routes_Run & Types_Used on-demand for JUST this 1 vehicle (instant 0.001s!)
    if not v_trips.empty and not v_days.empty:
        r_map = v_trips.groupby("Date")["Route_Str"].agg(lambda s: " | ".join(sorted({x for x in s if x})))
        t_map = v_trips.groupby("Date")["Type_Clean"].agg(lambda s: ", ".join(sorted(set(s))))
        v_days["Routes_Run"] = v_days["Date"].map(r_map).fillna("")
        v_days["Types_Used"] = v_days["Date"].map(t_map).fillna("")

    v_uniq, _ = build_unique_routes_table({vehicle_no}, v_trips, only_mcd=(veh_row.get("Category") == "Only MCD"))

    tot_km = float(veh_row["Total_KMs"])
    st.info(
        f"**{vehicle_no}** ({veh_row['Zone']} / {veh_row['Origin_RO']} / {veh_row['Origin_Branch']}) | "
        f"**{int(veh_row['Working_Days'])} days** ({int(veh_row['Total_Trips'])} trips) | "
        f"Total **{tot_km:,.1f} km** (Avg **{veh_row['Avg_KM_Per_Day']:.1f} km/day**) | "
        f"Cost **₹{veh_row['Total_Cost']:,.0f}** (₹{veh_row['Cost_Per_KM']:.2f}/km | ₹{veh_row['Cost_Per_KG']:.2f}/kg) | "
        f"Status: **{veh_row['Action_Tag']}**"
    )

    t1, t2, t3 = st.tabs(["Unique Routes (Clean)", "Day-wise Running", "All Raw Trips"])
    with t1:
        if not v_uniq.empty:
            v_uniq_show = v_uniq.copy()
            v_uniq_show["KM_Share_%"] = np.where(tot_km > 0, (v_uniq_show["Total_KM"] / tot_km * 100).round(1), 0.0)
            render_pretty_table(v_uniq_show, has_total_row=False)
        else:
            st.info("No mapped routes found for this vehicle.")
    with t2:
        day_cols = ["Date", "Day_Trips", "Total_KMs", "Day_Cost"]
        if "Routes_Run" in v_days.columns:
            day_cols += ["Routes_Run", "Types_Used"]
        if veh_row.get("Category") != "Only MCD":
            day_cols += ["MCD_KMs", "OFD_KMs", "Pickup_KMs", "CoLoader_KMs"]
        render_pretty_table(v_days[day_cols], has_total_row=False)
    with t3:
        v_trips_show = v_trips.rename(columns={"Raw_Cost": "ContractCost"})
        st.dataframe(
            v_trips_show[["Date", "Route_Str", "Trip_KM", "Type_Clean", "Contract_Type", "ContractCost", "Ref_Key", "Route_Code", "Vendor_Name"]],
            width="stretch",
            hide_index=True,
        )
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        st.download_button(
            f"Download {vehicle_no} (.xlsx)",
            data=export_single_vehicle_excel(v_uniq, v_days, v_trips),
            file_name=f"{vehicle_no}_routes_{ts}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key=f"dl_{vehicle_no}",
        )


def _resolve_stop_instant(raw_stop, office_map, pincode_coords, provider="osrm", google_api_key=""):
    """Resolves Hub code, Pincode, or City instantly offline before attempting external geocoding."""
    up = str(raw_stop).upper().strip()
    if not up:
        return None, None, raw_stop, ""

    # 1. Exact office / built-in hub match (0 ms!)
    info = office_map.get(up)
    if info and info["lat"] is not None and info["lng"] is not None:
        pin = str(info.get("pincode", "")).strip()
        city = info.get("city", "")
        lbl = f"{up} ({city})" if city and city.upper() != up else up
        return float(info["lat"]), float(info["lng"]), lbl, pin

    # 2. Direct built-in coordinate match (0 ms!)
    if up in BUILTIN_HUB_COORDS:
        lat, lng = BUILTIN_HUB_COORDS[up]
        place = DEFAULT_BRANCH_PLACES.get(up, up)
        return float(lat), float(lng), f"{up} ({place})", ""

    # 3. Direct 6-digit pincode match from OfficeMaster (0 ms!)
    if len(up) == 6 and up.isdigit() and up in pincode_coords:
        lat, lng = pincode_coords[up]
        return float(lat), float(lng), f"PIN {up}", up

    # 4. City name match inside OfficeMaster (0 ms!)
    for c_info in office_map.values():
        if c_info.get("city", "").strip().upper() == up and c_info["lat"] is not None and c_info["lng"] is not None:
            return float(c_info["lat"]), float(c_info["lng"]), f"{up} ({c_info.get('state', '')})".strip(" ()"), c_info.get("pincode", "")

    # 5. External geocode ONLY for custom unknown city/address
    lat, lng = geocode_place_query_cached(raw_stop, provider=provider, google_api_key=google_key_safe(google_api_key))
    if _is_valid_india_coord(lat, lng):
        return float(lat), float(lng), raw_stop, ""
    return None, None, raw_stop, ""


def render_live_distance_calculator(office_map, pincode_coords, leg_cache, provider="osrm", google_api_key="", apps_script_url=""):
    st.subheader("Live Road Distance Calculator (Hub / City / Pincode)")
    st.caption("All 339 OfficeMaster hubs + 365 branches built-in hain — instant road KM milega (zero 'Not Found').")

    mode = st.radio("Input Mode", ["Pick Hubs (Dropdown)", "Type Any City / Pincode / Route"], horizontal=True, key="live_calc_mode")
    hub_list = sorted(office_map.keys())
    hub_labels = {
        k: f"{k} — {office_map[k]['city']}" + (f" ({office_map[k]['pincode']})" if office_map[k].get("pincode") else "")
        for k in hub_list
    }

    if mode == "Pick Hubs (Dropdown)":
        c1, c2, c3 = st.columns(3)
        o_hub = c1.selectbox(
            "Origin Hub", hub_list,
            index=hub_list.index("DELAP") if "DELAP" in hub_list else 0,
            format_func=lambda x: hub_labels.get(x, x),
            key="lc_o",
        )
        via_hubs = c2.multiselect(
            "Via Hub(s) (Optional)", hub_list,
            format_func=lambda x: hub_labels.get(x, x),
            key="lc_via",
        )
        d_hub = c3.selectbox(
            "Destination Hub", hub_list,
            index=hub_list.index("AGRH") if "AGRH" in hub_list else (1 if len(hub_list) > 1 else 0),
            format_func=lambda x: hub_labels.get(x, x),
            key="lc_d",
        )
        stops_input = [o_hub] + via_hubs + [d_hub]
    else:
        route_text = st.text_input("Enter Route (dash `-` se separate karo — Hub, City, ya Pincode)", value="DELAP - AGRH", key="lc_text")
        stops_input = [p.strip() for p in re.split(r"[-/>|,→]+", route_text) if p.strip()]

    compare_pin = st.checkbox("Also compare Pincode-to-Pincode distance (extra lookup if needed)", value=False, key="lc_pin_cmp")

    if st.button("Calculate Live Road KM", type="primary", key="lc_btn"):
        if len(stops_input) < 2:
            st.warning("Kam se kam 2 locations daalo.")
            return

        session = _make_http_session()
        resolved = []
        pin_resolved = []
        with st.spinner("Calculating distance..."):
            for raw_stop in stops_input:
                lat, lng, label, pin = _resolve_stop_instant(raw_stop, office_map, pincode_coords, provider, google_api_key)
                resolved.append((raw_stop.upper().strip(), label, lat, lng, pin))

                if compare_pin and pin and len(pin) == 6 and pin.isdigit():
                    if pin in pincode_coords:
                        plat, plng = pincode_coords[pin]
                    else:
                        plat, plng = geocode_place_query_cached(f"{pin}, India", provider=provider, google_api_key=google_key_safe(google_api_key))
                    pin_resolved.append((pin, plat, plng))
                else:
                    pin_resolved.append((pin, lat, lng))

            legs, tot_km, tot_pin_km = [], 0.0, 0.0
            for i in range(len(resolved) - 1):
                r1, l1, lat1, lng1, _ = resolved[i]
                r2, l2, lat2, lng2, _ = resolved[i + 1]
                if lat1 is None or lat2 is None:
                    legs.append({"From": l1, "To": l2, "Road_KM": 0.0, "Pincode_KM": None, "Diff_KM": 0.0, "Source": "Unknown Custom Place"})
                    continue

                # Check leg cache first (0 ms!)
                leg_k, rev_k = f"{r1}__{r2}", f"{r2}__{r1}"
                cached_e = (leg_cache or {}).get(leg_k) or (leg_cache or {}).get(rev_k)
                if cached_e and (provider not in {"google", "apps_script"} or cached_e.get("source") == "Google Maps"):
                    km, src = float(cached_e["km"]), f"{cached_e['source']} (Cached)"
                else:
                    _, _, km, src = _fetch_leg_km(r1, r2, (lat1, lng1), (lat2, lng2), provider=provider, google_api_key=google_key_safe(google_api_key), apps_script_url=apps_script_url, session=session)
                    if leg_cache is not None and src in {"OSRM Road", "Google Maps"}:
                        leg_cache[leg_k] = {"km": km, "source": src}
                tot_km += km

                pin_km = None
                diff_km = 0.0
                if compare_pin and pin_resolved[i][1] is not None and pin_resolved[i + 1][1] is not None:
                    _, _, pkm, _ = _fetch_leg_km(f"P_{r1}", f"P_{r2}", (pin_resolved[i][1], pin_resolved[i][2]), (pin_resolved[i + 1][1], pin_resolved[i + 1][2]), provider=provider, google_api_key=google_key_safe(google_api_key), apps_script_url=apps_script_url, session=session)
                    pin_km = pkm
                    tot_pin_km += pkm
                    diff_km = round(km - pkm, 2)

                legs.append({"From": l1, "To": l2, "Road_KM": km, "Pincode_KM": pin_km, "Diff_KM": diff_km, "Source": src})

        gmaps_url = ""
        valid_pts = [f"{r[2]},{r[3]}" for r in resolved if r[2] is not None and r[3] is not None]
        if len(valid_pts) >= 2:
            wp_part = f"&waypoints={'|'.join(valid_pts[1:-1])}" if len(valid_pts) > 2 else ""
            gmaps_url = f"https://www.google.com/maps/dir/?api=1&origin={valid_pts[0]}&destination={valid_pts[-1]}{wp_part}&travelmode=driving"
        st.session_state["live_calc_result"] = (tot_km, tot_pin_km, compare_pin, legs, gmaps_url)

    if "live_calc_result" in st.session_state:
        tot_km, tot_pin_km, cmp_pin, legs, gmaps_url = st.session_state["live_calc_result"]
        m1, m2, m3 = st.columns(3)
        m1.metric("Total Road Distance", f"{tot_km:,.2f} km")
        if cmp_pin and tot_pin_km > 0:
            m2.metric("Pincode-to-Pincode KM", f"{tot_pin_km:,.2f} km")
            m3.metric("Difference (Hub vs Pincode)", f"{tot_km - tot_pin_km:+.2f} km")
        if gmaps_url:
            st.markdown(f"[Verify exact route on Google Maps]({gmaps_url})")
        df_legs = pd.DataFrame(legs)
        if not cmp_pin and "Pincode_KM" in df_legs.columns:
            df_legs = df_legs.drop(columns=["Pincode_KM", "Diff_KM"], errors="ignore")
        st.dataframe(df_legs, width="stretch", hide_index=True)


# =========================================================
# 6. MAIN APP
# =========================================================
def main():
    st.markdown(
        """
        <style>
        div[data-testid="stMetric"] {
            background: linear-gradient(135deg, rgba(31, 78, 120, 0.14), rgba(31, 78, 120, 0.05));
            border: 1px solid rgba(74, 144, 226, 0.28);
            border-radius: 12px;
            padding: 12px 16px;
            box-shadow: 0 2px 6px rgba(0, 0, 0, 0.08);
        }
        div[data-testid="stMetricLabel"] { font-size: 0.84rem; font-weight: 600; opacity: 0.9; }
        div[data-testid="stMetricValue"] { font-size: 1.38rem; font-weight: 700; }
        div[data-testid="stDataFrame"] {
            border: 1px solid rgba(74, 144, 226, 0.25);
            border-radius: 10px;
            overflow: hidden;
            box-shadow: 0 2px 8px rgba(0, 0, 0, 0.08);
        }
        button[data-baseweb="tab"] {
            font-weight: 600;
            padding: 8px 14px;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )
    st.title("Feeder Fleet KM & Cost Report")

    with st.sidebar:
        st.header("1. Upload Files (Excel / CSV / ZIP)")
        data_files = st.file_uploader("ContractVehicle_DetailReport", type=["xlsx", "xls", "csv", "zip"], accept_multiple_files=True)
        mcd_files = st.file_uploader("MCD Data Files (1–4 Months)", type=["xlsx", "xls", "csv", "zip"], accept_multiple_files=True)
        default_office = "OfficeMaster.xlsx" if os.path.exists("OfficeMaster.xlsx") else None
        office_file = st.file_uploader("OfficeMaster.xlsx", type=["xlsx", "xls"])
        ro_branch_file = st.file_uploader("Optional: Ro & Branch list (.xlsx)", type=["xlsx", "xls"])
        cache_file = st.file_uploader("Optional: route_distance_cache.json", type=["json"])

        route_ov_file = st.file_uploader("Optional: Custom Route KM Override (Excel/CSV: Route, Exact_KM)", type=["xlsx", "xls", "csv"])

        st.divider()
        st.header("2. Settings")
        secret_gkey = ""
        secret_script_url = ""
        try:
            secret_gkey = st.secrets.get("GOOGLE_MAPS_API_KEY", "")
            secret_script_url = st.secrets.get("GOOGLE_APPS_SCRIPT_URL", "")
        except Exception:
            secret_gkey = ""
            secret_script_url = ""

        if secret_script_url:
            default_radio_idx = 0
        elif secret_gkey:
            default_radio_idx = 1
        else:
            default_radio_idx = 0

        routing_mode = st.radio(
            "Map Distance Source",
            [
                "Google Maps (Free Apps Script — 0% Variance)",
                "Google Maps API Key (0% Variance)",
                "Free OSRM (No Setup — 5-15% Variance)",
            ],
            index=default_radio_idx,
        )
        google_key = ""
        apps_script_url = ""
        if "Apps Script" in routing_mode:
            provider = "apps_script"
            apps_script_url = st.text_input(
                "Google Apps Script Web App URL",
                value=secret_script_url,
                placeholder="https://script.google.com/macros/s/.../exec",
            )
            if not apps_script_url:
                st.info("Bina card/billing ke exact Google Maps KM ke liye apna Apps Script Web App URL yahan paste karo (ya Streamlit Secrets mein `GOOGLE_APPS_SCRIPT_URL` save karo).")
        elif "API Key" in routing_mode:
            provider = "google"
            google_key = st.text_input("Google Maps API Key", value=secret_gkey, type="password")
            if not google_key:
                st.warning("API Key daalo ya Apps Script option use karo.")
        else:
            provider = "osrm"

        monthly_divisor = st.number_input("Fixed Per Month Divisor", min_value=1, max_value=31, value=26)
        cpk_limit = st.number_input("Red Mark: Cost/KG Above (₹)", min_value=1.0, value=5.0, step=0.5)
        util_limit = st.number_input("Red Mark: Util Below (%)", min_value=10.0, max_value=100.0, value=60.0, step=5.0)
        low_km_limit = st.number_input("Low Running Alert Below (KM/Day)", min_value=10, max_value=200, value=50, step=10)
        show_extra_cols = st.checkbox("Show Extra Reference Columns", value=False)

    if office_file is not None:
        office_map, pincode_coords, office_audit_df = load_office_master_cached(office_file.getvalue(), None)
    elif default_office:
        office_map, pincode_coords, office_audit_df = load_office_master_cached(None, default_office)
    else:
        st.warning("Upload OfficeMaster.xlsx from the left sidebar (or keep it in your repo folder).")
        st.stop()

    default_rb = next((p for p in ["Ro & Branch list (1).xlsx", "Ro & Branch list.xlsx"] if os.path.exists(p)), None)
    if ro_branch_file is not None:
        branch_map, ro_zone_map = load_ro_branch_master_cached(ro_branch_file.getvalue(), None)
    elif default_rb:
        branch_map, ro_zone_map = load_ro_branch_master_cached(None, default_rb)
    else:
        branch_map, ro_zone_map = load_ro_branch_master_cached(None, None)

    st.sidebar.success(f"Hubs Ready (Offline): {len(office_map)} | RO-Branch: {len(branch_map)} (BHORO→WEST)")

    if not data_files:
        st.info("Sidebar se **ContractVehicle_DetailReport** aur **MCD Data** (Excel/CSV/ZIP) upload karo.")
        with st.expander("Live Road Distance Calculator (Bina file upload ke bhi chalega)", expanded=True):
            render_live_distance_calculator(office_map, pincode_coords, load_json_cache(CACHE_FILE), provider=provider, google_api_key=google_key, apps_script_url=apps_script_url)
        st.stop()

    with st.spinner("Unpacking & reading files..."):
        contract_payloads = unpack_uploaded_files(data_files)
        raw_df = read_contract_files_cached(contract_payloads)
        if mcd_files:
            mcd_payloads = unpack_uploaded_files(mcd_files)
            mcd_lookup_df = read_mcd_lookup_cached(mcd_payloads)
            st.sidebar.success(f"MCD Unique MasterCDNo: {len(mcd_lookup_df):,}")
        else:
            mcd_lookup_df = pd.DataFrame()
            st.sidebar.warning("MCD Data upload nahi hui — Route direct Contract file se uthega.")

    if raw_df.empty:
        st.error("Uploaded file mein koi data nahi mila.")
        st.stop()

    detected = auto_detect_schema(raw_df, mcd_lookup_df)
    all_cols = ["(None)"] + list(raw_df.columns)

    with st.expander("Check Column Mapping (Auto-Detected)", expanded=False):
        c1, c2, c3, c4 = st.columns(4)
        col_map = {}
        fields = [
            ("date", "Date *"), ("vehicle", "Vehicle No *"), ("type", "Type *"), ("ref", "Ref (MasterCDNo)"),
            ("contract_type", "Contract Type"), ("cost", "Cost *"), ("route", "Route (Fallback)"), ("routecode", "RouteCode"),
            ("origin", "Origin"), ("destination", "Destination"), ("capacity", "Capacity"), ("weight", "Carried Weight"),
            ("vendor", "Vendor Name"), ("ro", "Origin RO"), ("zone", "Zone"),
        ]
        ui_cols = [c1, c2, c3, c4]
        for i, (k, label) in enumerate(fields):
            default = detected.get(k) or "(None)"
            idx = all_cols.index(default) if default in all_cols else 0
            chosen = ui_cols[i % 4].selectbox(label, all_cols, index=idx, key=f"m_{k}")
            col_map[k] = None if chosen == "(None)" else chosen

    if not all(col_map.get(k) for k in ["date", "vehicle", "type", "cost"]):
        st.error("Date, Vehicle No, Type, aur Cost columns map karna zaroori hai.")
        st.stop()

    ext_cache = json.loads(cache_file.getvalue().decode("utf-8")) if cache_file is not None else None
    route_overrides = {}
    if route_ov_file is not None:
        try:
            ov_df = pd.read_csv(io.BytesIO(route_ov_file.getvalue())) if route_ov_file.name.lower().endswith(".csv") else pd.read_excel(io.BytesIO(route_ov_file.getvalue()))
            rc_col = _find_col(ov_df.columns, ["Route", "Route_Str", "Route Name"])
            km_col = _find_col(ov_df.columns, ["Exact_KM", "Total_KM", "KM", "KMs", "Distance"])
            if rc_col and km_col:
                for rv, kv in zip(ov_df[rc_col], pd.to_numeric(ov_df[km_col], errors="coerce")):
                    if pd.notna(rv) and pd.notna(kv) and kv > 0:
                        route_overrides[str(rv).strip().upper()] = float(kv)
                st.sidebar.success(f"Custom Route KM Overrides: {len(route_overrides):,}")
        except Exception:
            pass
    data_sig = (tuple((n, len(b)) for n, b in contract_payloads), len(mcd_lookup_df), provider, bool(google_key), apps_script_url.strip(), len(route_overrides), col_map["ref"], col_map["route"])
    force_recalc = st.sidebar.button("Recalculate Road KMs")

    if force_recalc or st.session_state.get("data_sig") != data_sig or "trips_df" not in st.session_state:
        with st.spinner("Matching RefNumber → MasterCDNo & Starting Origin → RO/Zone..."):
            enriched_df, matched_cnt, mcd_total = enrich_with_mcd_lookup(raw_df, col_map, mcd_lookup_df)
            if enriched_df.empty:
                st.warning("Selected 5 Feeder Types ke liye koi rows nahi mili.")
                st.stop()
            unique_routes = [r for r in enriched_df["Route_Str"].dropna().unique().tolist() if str(r).strip() != ""]

        pbar = st.progress(0.0, text=f"Calculating road KMs for {len(unique_routes):,} unique routes...")
        route_km_map, route_mapped_map, route_audit_df, updated_cache, km_stats = compute_unique_route_distances(
            unique_routes, office_map, provider=provider, google_api_key=google_key, apps_script_url=apps_script_url,
            external_cache=ext_cache, route_overrides=route_overrides, progress_cb=lambda p: pbar.progress(p, text=f"Calculating road KMs... {int(p * 100)}%"),
        )
        pbar.empty()

        trips_df = attach_route_kms(enriched_df, office_map, branch_map, ro_zone_map, route_km_map, route_mapped_map)
        st.session_state["trips_df"] = trips_df
        st.session_state["route_audit_df"] = route_audit_df
        st.session_state["updated_cache"] = updated_cache
        st.session_state["km_stats"] = km_stats
        st.session_state["mcd_match_info"] = (matched_cnt, mcd_total)
        st.session_state["data_sig"] = data_sig
        # Reset downstream caches on new data
        st.session_state.pop("report_sig", None)
        st.session_state.pop("excel_complete_bytes", None)
        st.session_state.pop("excel_mcd_bytes", None)

    trips_df = st.session_state["trips_df"]
    route_audit_df = st.session_state["route_audit_df"]
    updated_cache = st.session_state["updated_cache"]
    km_stats = st.session_state.get("km_stats", {})
    matched_cnt, mcd_total = st.session_state.get("mcd_match_info", (0, 0))

    info_parts = []
    if mcd_total > 0 and not mcd_lookup_df.empty:
        info_parts.append(f"RefNumber→MasterCDNo Match: **{matched_cnt:,}** rows (MCD rows: {mcd_total:,})")
    if km_stats.get("est_fallbacks", 0) > 0:
        info_parts.append(
            f"Road KM Engine: {km_stats.get('live_hits', 0)} live OSRM/Google legs | "
            f"{km_stats['est_fallbacks']} fast Est Road (×{ROAD_EST_FACTOR}) legs (OSRM rate-limited/slow on Cloud IP — add Google Maps API Key for exact road KM)"
        )
    if info_parts:
        st.caption("  •  ".join(info_parts))

    # Dynamic Top Filter Bar
    month_order = trips_df[["Month_Key", "Month_Label"]].drop_duplicates().sort_values("Month_Key")["Month_Label"].tolist()
    st.divider()
    r1c1, r1c2, r1c3, r1c4, r1c5 = st.columns([1.1, 1.5, 1.1, 1.2, 1.1])
    period_preset = r1c1.selectbox("Period Quick Select", ["All Months", "Last 2 Months", "Last 1 Month", "Custom Months"], index=0)
    if period_preset == "All Months":
        default_months = month_order
    elif period_preset == "Last 2 Months":
        default_months = month_order[-2:] if len(month_order) >= 2 else month_order
    elif period_preset == "Last 1 Month":
        default_months = month_order[-1:]
    else:
        default_months = month_order

    selected_months = r1c2.multiselect("Select Month(s)", options=month_order, default=default_months)
    all_zones = sorted(trips_df["Zone"].dropna().unique().tolist())
    zone_filter = r1c3.multiselect("Zone", options=all_zones)
    ro_pool = trips_df[trips_df["Zone"].isin(zone_filter)] if zone_filter else trips_df
    ro_filter = r1c4.multiselect("Origin RO", options=sorted(ro_pool["Origin_RO"].dropna().unique().tolist()))
    search_veh = r1c5.text_input("Search Vehicle No", "").strip().upper()
    r2c1, r2c2, r2c3 = st.columns([1.0, 1.0, 1.2])
    contract_filter = r2c1.multiselect("Contract Type (Blank = All)", options=sorted(trips_df["Contract_Type"].dropna().unique().tolist()))
    running_band_filter = r2c2.multiselect(
        "Running Band — KM/Day Filter (Blank = All)",
        options=RUNNING_BAND_ORDER,
    )
    all_types_op_opts = sorted(
        trips_df[["Vehicle_No", "Type_Clean"]]
        .drop_duplicates()
        .sort_values(["Vehicle_No", "Type_Clean"])
        .groupby("Vehicle_No", sort=False)["Type_Clean"]
        .agg(", ".join)
        .unique()
        .tolist()
    )
    types_operated_filter = r2c3.multiselect(
        "Types Operated (Blank = All)",
        options=all_types_op_opts,
    )
    st.divider()

    # Memoize report aggregation in session_state so row clicks / radio changes are INSTANT (<0.1s)!
    report_sig = (
        st.session_state.get("data_sig"),
        tuple(selected_months),
        tuple(zone_filter),
        tuple(ro_filter),
        tuple(contract_filter),
        float(monthly_divisor),
        int(low_km_limit),
        float(cpk_limit),
        float(util_limit),
    )
    if st.session_state.get("report_sig") != report_sig:
        sheets_dict, all_veh_df, day_df, cat_summary_df, zone_df, ro_df, month_df, filtered_trips = build_feeder_report(
            trips_df=trips_df, monthly_divisor=monthly_divisor, months_filter=selected_months or None,
            zone_filter=zone_filter or None, ro_filter=ro_filter or None, contract_filter=contract_filter or None,
            low_km_limit=low_km_limit, cpk_limit=cpk_limit,
        )
        alerts_mask = (
            ((all_veh_df["Avg_KM_Per_Day"] > 0) & (all_veh_df["Avg_KM_Per_Day"] < low_km_limit))
            | (all_veh_df["Cost_Per_KG"] > cpk_limit)
            | ((all_veh_df["Utilization_%"] > 0) & (all_veh_df["Utilization_%"] < util_limit))
        ) if not all_veh_df.empty else pd.Series(dtype=bool)
        alerts_df = all_veh_df[alerts_mask].copy().reset_index(drop=True) if not all_veh_df.empty else pd.DataFrame()
        if not alerts_df.empty:
            reasons = pd.Series("", index=alerts_df.index)
            m_low = (alerts_df["Avg_KM_Per_Day"] > 0) & (alerts_df["Avg_KM_Per_Day"] < low_km_limit)
            m_cpk = alerts_df["Cost_Per_KG"] > cpk_limit
            m_utl = (alerts_df["Utilization_%"] > 0) & (alerts_df["Utilization_%"] < util_limit)
            reasons = np.where(m_low, f"Low Run (<{low_km_limit} km/d)", "")
            reasons = pd.Series(reasons, index=alerts_df.index)
            reasons = np.where(m_cpk, np.where(reasons.ne(""), reasons + f" | High Cost/KG (>{cpk_limit})", f"High Cost/KG (>{cpk_limit})"), reasons)
            reasons = pd.Series(reasons, index=alerts_df.index)
            reasons = np.where(m_utl, np.where(reasons.ne(""), reasons + f" | Low Util (<{util_limit}%)", f"Low Util (<{util_limit}%)"), reasons)
            alerts_df["Alert_Reason"] = reasons
            a_front = [
                "Vehicle_No", "Zone", "Origin_RO", "Origin_Branch", "Category", "Alert_Reason",
                "Contract_Type", "ContractCost", "Working_Days", "Total_Trips", "Unique_Routes_Count",
                "Total_KMs", "Avg_KM_Per_Day", "Total_Cost", "Cost_Per_KM", "Cost_Per_KG", "Utilization_%",
            ]
            a_front = [c for c in a_front if c in alerts_df.columns]
            alerts_df = alerts_df[a_front + [c for c in alerts_df.columns if c not in a_front]]

        st.session_state["report_bundle"] = (sheets_dict, all_veh_df, day_df, cat_summary_df, zone_df, ro_df, month_df, filtered_trips, alerts_df)
        st.session_state["report_sig"] = report_sig
        st.session_state.pop("excel_complete_bytes", None)
        st.session_state.pop("excel_mcd_bytes", None)

    sheets_dict, all_veh_df, day_df, cat_summary_df, zone_df, ro_df, month_df, filtered_trips, alerts_df = st.session_state["report_bundle"]

    post_filter_sig = (tuple(running_band_filter), tuple(types_operated_filter))
    if st.session_state.get("last_post_filter") != post_filter_sig:
        st.session_state.pop("excel_complete_bytes", None)
        st.session_state.pop("excel_mcd_bytes", None)
        st.session_state["last_post_filter"] = post_filter_sig

    if running_band_filter and not all_veh_df.empty:
        all_veh_df = all_veh_df[all_veh_df["Running_Band"].isin(running_band_filter)].reset_index(drop=True)
        sheets_dict = {k: v[v["Running_Band"].isin(running_band_filter)].reset_index(drop=True) for k, v in sheets_dict.items()}
        sheets_dict = {k: v for k, v in sheets_dict.items() if not v.empty}
        if not alerts_df.empty and "Running_Band" in alerts_df.columns:
            alerts_df = alerts_df[alerts_df["Running_Band"].isin(running_band_filter)].reset_index(drop=True)

    if types_operated_filter and not all_veh_df.empty:
        all_veh_df = all_veh_df[all_veh_df["Types_Operated"].isin(types_operated_filter)].reset_index(drop=True)
        sheets_dict = {k: v[v["Types_Operated"].isin(types_operated_filter)].reset_index(drop=True) for k, v in sheets_dict.items()}
        sheets_dict = {k: v for k, v in sheets_dict.items() if not v.empty}
        if not alerts_df.empty and "Types_Operated" in alerts_df.columns:
            alerts_df = alerts_df[alerts_df["Types_Operated"].isin(types_operated_filter)].reset_index(drop=True)

    if search_veh and not all_veh_df.empty:
        all_veh_df = all_veh_df[all_veh_df["Vehicle_No"].str.contains(search_veh, na=False)]
        sheets_dict = {k: v[v["Vehicle_No"].str.contains(search_veh, na=False)].reset_index(drop=True) for k, v in sheets_dict.items()}
        sheets_dict = {k: v for k, v in sheets_dict.items() if not v.empty}

    if all_veh_df.empty:
        st.warning("Selected Month / Zone / RO filter mein koi data nahi mila.")
        st.stop()

    # Top KPIs
    tot_cost, tot_km = all_veh_df["Total_Cost"].sum(), all_veh_df["Total_KMs"].sum()
    tot_wd = int(all_veh_df["Working_Days"].sum())
    tot_wt, tot_cap = all_veh_df["Carried_Weight"].sum(), all_veh_df["Total_Capacity"].sum()

    k1, k2, k3, k4, k5, k6 = st.columns(6)
    k1.metric("Total Vehicles", f"{len(all_veh_df):,}")
    k2.metric("Total Cost", f"₹{tot_cost:,.0f}")
    k3.metric("Total KMs", f"{tot_km:,.0f} km")
    k4.metric("Avg KM / Day", f"{tot_km / max(tot_wd, 1):.1f}")
    k5.metric("Cost / KM", f"₹{(tot_cost / tot_km if tot_km > 0 else 0):.2f}")
    k6.metric("Utilization", f"{(tot_wt / tot_cap * 100 if tot_cap > 0 else 0):.1f}%")

    # ON-DEMAND Excel exports (zero delay on row clicks / tab switches!)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    period_tag = "_".join(selected_months) if selected_months and len(selected_months) <= 2 else f"{len(selected_months)}Months"
    d1, d2, d3 = st.columns([1.3, 1.3, 1])

    with d1:
        if "excel_complete_bytes" not in st.session_state:
            if st.button(f"Prepare Complete Excel ({period_tag})", type="primary", key="btn_prep_comp"):
                with st.spinner("Generating Complete Excel 2013 workbook..."):
                    st.session_state["excel_complete_bytes"] = export_complete_excel(
                        sheets_dict, all_veh_df, cat_summary_df, zone_df, ro_df, month_df,
                        alerts_df, route_audit_df, office_audit_df, filtered_trips, cpk_limit, util_limit,
                    )
                    st.rerun()
        else:
            st.download_button(
                f"Download Complete Excel ({period_tag})",
                data=st.session_state["excel_complete_bytes"],
                file_name=f"Feeder_Complete_Report_{period_tag}_{ts}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
            )

    with d2:
        if "excel_mcd_bytes" not in st.session_state:
            if st.button("Prepare Only MCD + Rest Pack (.xlsx)", key="btn_prep_mcd"):
                with st.spinner("Generating Only MCD + Rest Vehicles workbook..."):
                    st.session_state["excel_mcd_bytes"] = export_only_mcd_pack_excel(
                        sheets_dict, all_veh_df, filtered_trips, cpk_limit, util_limit,
                    )
                    st.rerun()
        else:
            st.download_button(
                "Download Only MCD + Rest Pack (.xlsx)",
                data=st.session_state["excel_mcd_bytes"],
                file_name=f"Only_MCD_and_Rest_Vehicles_{period_tag}_{ts}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )

    with d3:
        cache_export = {"_cache_version": CACHE_VERSION}
        for k, v in updated_cache.items():
            if not k.startswith("_") and isinstance(v, dict) and v.get("source") in {"OSRM Road", "Google Maps", "OSRM", "Same-Hub Est"}:
                cache_export[k] = v
        st.download_button(
            "Download Route KM Cache (.json)",
            data=json.dumps(cache_export),
            file_name="route_distance_cache.json",
            mime="application/json",
        )

    # Tabs
    tab_names = ["Overall Summary"] + list(sheets_dict.keys()) + ["Live KM Calculator", "Action Alerts", "Route KM Audit", "Office Audit"]
    tabs = st.tabs(tab_names)

    with tabs[0]:
        st.subheader("Ready-to-Send Summary (Copy for Mail / WhatsApp)")
        st.code(generate_summary_text(all_veh_df, cat_summary_df, zone_df, month_df, selected_months, cpk_limit, util_limit, low_km_limit), language=None)
        st.subheader("1. Category-wise Summary")
        render_pretty_table(add_top_grand_total_row(cat_summary_df, "GRAND TOTAL"), has_total_row=True, cpk_limit=cpk_limit, util_limit=util_limit)
        c_l, c_r = st.columns(2)
        with c_l:
            st.subheader("2. Zone-wise Summary")
            render_pretty_table(add_top_grand_total_row(zone_df, "GRAND TOTAL"), has_total_row=True, cpk_limit=cpk_limit, util_limit=util_limit, height=250)
            st.subheader("3. RO-wise Summary")
            render_pretty_table(add_top_grand_total_row(ro_df, "GRAND TOTAL"), has_total_row=True, cpk_limit=cpk_limit, util_limit=util_limit, height=320)
        with c_r:
            st.subheader("4. Month-wise Trend")
            render_pretty_table(add_top_grand_total_row(month_df, "GRAND TOTAL"), has_total_row=True, cpk_limit=cpk_limit, util_limit=util_limit, height=220)
            if len(month_df) > 1:
                st.caption("Month-wise KM Split")
                st.bar_chart(month_df.set_index("Month")[["MCD_KMs", "OFD_KMs", "Pickup_KMs", "CoLoader_KMs"]], height=260)

    for i, name in enumerate(sheets_dict.keys(), start=1):
        with tabs[i]:
            sdf = sheets_dict[name]
            render_story_section(sdf, name, low_km_limit)

            view_sdf = sdf
            if name == "Only MCD":
                club_df = sdf[(sdf["Avg_KM_Per_Day"] > 0) & (sdf["Avg_KM_Per_Day"] < low_km_limit) & (sdf["Contract_Type"].astype(str).str.contains("MONTH", na=False))]
                if not club_df.empty:
                    st.info(
                        f"**Clubbing Opportunity (Only MCD Fixed Monthly < {low_km_limit} km/day):** "
                        f"**{len(club_df)} vehicles** costing **₹{club_df['Total_Cost'].sum():,.0f}** "
                        f"(₹{club_df['Total_Cost'].sum()/1e5:.2f} Lakhs) — inko OFD/Pickup ke saath club karke cost bacha sakte ho."
                    )

                q_mode = st.radio(
                    "Only MCD Quick View",
                    ["All Only MCD", f"Clubbing Candidates (<{low_km_limit} km/d)", "Multi-Route (2+ Routes)", f"High Cost/KG (>₹{cpk_limit:.0f})", "Optimal"],
                    horizontal=True,
                    key="only_mcd_quick_filter",
                )
                if q_mode.startswith("Clubbing"):
                    view_sdf = sdf[(sdf["Avg_KM_Per_Day"] > 0) & (sdf["Avg_KM_Per_Day"] < low_km_limit)].reset_index(drop=True)
                elif q_mode.startswith("Multi-Route"):
                    view_sdf = sdf[sdf["Unique_Routes_Count"] > 1].reset_index(drop=True)
                elif q_mode.startswith("High Cost"):
                    view_sdf = sdf[sdf["Cost_Per_KG"] > cpk_limit].reset_index(drop=True)
                elif q_mode == "Optimal":
                    view_sdf = sdf[sdf["Action_Tag"] == "Optimal"].reset_index(drop=True)

            st.caption("Click any row in the table (or pick vehicle below) to open its clean Unique Routes & Day-wise breakdown.")
            display_df = add_top_grand_total_row(filter_display_columns(view_sdf, show_extra=show_extra_cols, keep_category=False))

            selected_veh = None
            try:
                event = render_pretty_table(
                    display_df, has_total_row=True, cpk_limit=cpk_limit, util_limit=util_limit,
                    height=470, selectable=True, key=f"tbl_{name}",
                )
                selected_rows = event.selection.rows if event and hasattr(event, "selection") else []
                if selected_rows and selected_rows[0] > 0 and (selected_rows[0] - 1) < len(view_sdf):
                    selected_veh = view_sdf.iloc[selected_rows[0] - 1]["Vehicle_No"]
            except TypeError:
                render_pretty_table(display_df, has_total_row=True, cpk_limit=cpk_limit, util_limit=util_limit, height=470)

            pick_options = ["(Select Vehicle to Open Unique Routes)"] + view_sdf["Vehicle_No"].tolist()
            default_idx = pick_options.index(selected_veh) if selected_veh in pick_options else 0
            picked = st.selectbox("Open Vehicle Unique Routes", pick_options, index=default_idx, key=f"pick_{name}")
            if picked != "(Select Vehicle to Open Unique Routes)":
                veh_row = view_sdf[view_sdf["Vehicle_No"] == picked].iloc[0]
                render_vehicle_drilldown(picked, veh_row, day_df, filtered_trips)

    with tabs[-4]:
        render_live_distance_calculator(office_map, pincode_coords, updated_cache, provider=provider, google_api_key=google_key, apps_script_url=apps_script_url)

    with tabs[-3]:
        st.subheader(f"Vehicles Needing Review ({len(alerts_df):,})")
        if alerts_df.empty:
            st.success("No alert vehicles under current thresholds.")
        else:
            render_pretty_table(add_top_grand_total_row(filter_display_columns(alerts_df, show_extra=show_extra_cols, keep_category=True), "ALERT TOTAL"), has_total_row=True, cpk_limit=cpk_limit, util_limit=util_limit, height=480)

    with tabs[-2]:
        chk_cnt = int(route_audit_df["Status"].str.startswith("Check Route").sum()) if not route_audit_df.empty else 0
        if chk_cnt > 0:
            st.warning(f"{chk_cnt} route(s) mein ek consecutive leg > 650 km mila (possible branch code typo in source data) — upar sort kiya gaya hai.")
        st.dataframe(route_audit_df, width="stretch", hide_index=True, height=480)
    with tabs[-1]:
        st.dataframe(office_audit_df, width="stretch", hide_index=True, height=480)


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        st.error(f"App Error: {type(exc).__name__}: {exc}")
        st.exception(exc)
