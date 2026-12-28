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
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.formatting.rule import CellIsRule
except ImportError as _imp_err:
    st.error(f"Missing Python package: `{_imp_err.name}`. Please ensure `requirements.txt` on GitHub has: streamlit, pandas, numpy, openpyxl, requests.")
    st.stop()

CACHE_FILE = "route_distance_cache.json"
GEO_CACHE_FILE = "office_geocode_cache.json"

TYPE_NORMALIZE = {
    "COLOADER": "CO-LOADER",
    "MCDFEEDER": "MCD-FEEDER",
    "MCDREGIONALLH": "MCD-REGIONAL LH",
    "OFD": "OFD",
    "PICKUP": "PICKUP",
}
TARGET_TYPES = set(TYPE_NORMALIZE.values())
MCD_TYPES = {"MCD-FEEDER", "MCD-REGIONAL LH"}

# Verified Coordinate Fixes for bad entries in OfficeMaster.xlsx
COORD_OVERRIDES = {
    "YNRH": (30.1290, 77.2674),
    "ZKPH": (30.6425, 76.8173),
    "DDNS": (30.3165, 78.0322),
}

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
    "ALPYH": "Alappuzha, Kerala", "ALPZB": "ALAPPUZHA", "ALWH": "ALWAR", "ALYH": "ALWAYE",
    "AMBH": "AMBALA", "AMDH": "AHMEDABAD", "AMDKKH": "KANKARIA", "AMDSAT": "SATELITE",
    "AMVH": "AMRAVATI", "ANDH": "ANAND", "ANGH": "ANGUL", "ANKH": "ANKLESHWAR",
    "AROH": "Aroor, Kerala", "ASNH": "ASANSOL", "ASRH": "AMRITSAR", "ATLH": "ATTINGAL",
    "AZMB": "AZAMGARH", "BAMB": "BERHAMPUR(ORS", "BANDH": "BANDRA", "BARAH": "BARASAT-24 PARGANA",
    "BBSH": "BHUBANESWAR", "BDIH": "BADDI", "BDQH": "BARODA", "BDRKSF": "BHADRAK",
    "BEEDSF": "BEED", "BEHH": "BEHROR", "BGHB": "BAHADURGARH", "BGHH": "RATHI- BAHADURGARH",
    "BGMH": "BELGAUM", "BGPSF": "BHAGALPUR", "BHIWSF1": "BHIWANI", "BHLH": "BHILWARA",
    "BHOH": "BHOPAL", "BHRSFH": "BIHARSHARIF", "BKLH": "BAKROL", "BKNH": "BIKANER",
    "BLPSF": "BOLPUR", "BLR110": "CHAMRAJPET", "BLR111": "CHICKPET", "BLR136": "MALLESHWARAM",
    "BLR202": "MADIWALA", "BLR230": "WHITEFIELD", "BLRDH": "DOMLUR", "BLREH": "ELECTRONIC CITY",
    "BLRH": "BENGALURU", "BLRHBR": "HBR LAYOUT", "BLRNK": "NORTH KARNATAKA", "BLRPYH": "PEENYA",
    "BLRSH": "MAKALI SURFACE", "BLRYNK": "YELAHANKA", "BLSPH": "BILASPUR HP", "BLSRB": "BALESHWAR",
    "BLYH": "BAREILLY", "BMLH": "BAMNOLI", "BMTH": "BARAMATI", "BNSHH": "BANSWARA",
    "BOKH": "BOKARO", "BRGH": "BAGRU", "BRMSF1": "BAHARAMPORE WB", "BSTSF": "BASTI",
    "BTDH": "BHATINDA", "BVNRH": "BHAVNAGAR", "BWDH": "BHIWADI", "BWNB": "BURDWAN",
    "BWNDH": "BHIWANDI", "BWNDLH": "BHIWANDI", "CCUD": "DALHOUSIE KOLKATA", "CCUDUNH": "DUNLOP KOLKATA",
    "CCUGAH": "GARIA KOLKATA", "CCUH": "KOLKATA", "CCUHZH": "HAZRA KOLKATA", "CCUSH": "SALT LAKE KOLKATA",
    "CCUTLH": "TARATALA KOLKATA", "CGSRSF": "CHANGSARI", "CHIAMB": "AMBATTUR CHENNAI", "CHIGUIV": "GUINDY CHENNAI",
    "CHIH": "CHENNAI", "CHIKH": "KILPAUK CHENNAI", "CHIPAR": "PARRYS CHENNAI", "CHIPRG": "PERUNGUDI CHENNAI",
    "CHITHA": "TAMBARAM CHENNAI", "CHITL": "THOUSAND LIGHTS CHENNAI", "CJBCB": "COIMBATORE", "CJBH": "COIMBATORE",
    "CLTH": "CALICUT", "COKAP": "COCHIN AIRPORT", "COKH": "COCHIN", "COKH1": "Kochi, Kerala",
    "COKSF1": "CHERTHALA", "CPNH": "CHIPLUN", "CTKH": "CUTTACK", "DDNS": "DEHRADUN",
    "DDNSQH": "SELAQUI DEHRADUN", "DELAP": "DELHI", "DELAPH": "DELHI AIRPORT", "DELCK": "Chandni Chowk, Delhi",
    "DELCPH": "CONNAUGHT PLACE DELHI", "DELDGP": "DURGAPURI DELHI", "DELGB": "Ghaziabad, Uttar Pradesh", "DELGTK": "AZADPUR DELHI",
    "DELHO": "DELHI", "DELJPH": "JANAKPURI DELHI", "DELJWNH": "JHANDEWALAN DELHI", "DELKAM": "KAMLA NAGAR DELHI",
    "DELNJH": "NAJAFGARH DELHI", "DELNRNB": "NARAINA DELHI", "DELOKH": "OKHLA DELHI", "DELPG": "PAHARGANJ DELHI",
    "DELPV": "PASCHIM VIHAR DELHI", "DELRITH": "ROHINI DELHI", "DELSDH": "SANT NAGAR DELHI", "DELSVN": "SAVITRI NAGAR DELHI",
    "DELTYH": "TRANS YAMUNA DELHI", "DELVKH": "VASANT KUNJ DELHI", "DGLH": "DINDIGUL", "DGPS": "DURGAPUR",
    "DHULE": "DHULE", "DNBH": "DHANBAD", "DVEH": "DAVANGERE", "ECILSF": "ECIL HYDERABAD",
    "ERDH": "ERODE", "FBDH": "FARIDABAD", "FIZSF": "FIROZABAD", "FZBH": "FAIZABAD",
    "GAH": "GAYA", "GAUH": "GUWAHATI", "GCBLB": "GACHIBOWLI HYDERABAD", "GDMH": "GANDHIDHAM",
    "GGNH": "GURUGRAM", "GGNRCH": "RAJIV CHOWK GURUGRAM", "GKPB": "GORAKHPUR", "GNDSF": "GONDA",
    "GNRH": "GANDHINAGAR", "GNTRS": "GUNTUR", "GOAH": "GOA", "GOAMAR": "MARGAON GOA",
    "GWLH": "GWALIOR", "GZBH": "GHAZIABAD", "HALDH": "HALDWANI", "HBLH": "HUBBALLI",
    "HGLDNH": "DANKUNI", "HGLH": "SERAMPORE HOOGHLY", "HLDH": "HALDIA", "HMPS": "HAMIRPUR HP",
    "HNJHV": "Hinjewadi, Pune, Maharashtra", "HOSURH": "HOSUR", "HOWDG": "DHULAGARH", "HOWH": "HOWRAH",
    "HRDH": "HARIDWAR", "HSNH": "HASSAN", "HSRH": "HISAR", "HYDB": "BASHEERBAGH HYDERABAD",
    "HYDBPH": "BEGUMPET HYDERABAD", "HYDH": "HYDERABAD", "HYDHD": "UPPAL HYDERABAD", "HYDHV": "HYDERABAD",
    "HYDM": "MIYAPUR HYDERABAD", "HYDP": "PANJAGUTTA HYDERABAD", "HYDS": "SANATHNAGAR HYDERABAD", "HZBH": "HAZARIBAGH",
    "HZPH": "HAJIPUR", "INDH": "INDORE", "IXCH": "CHANDIGARH", "IXD1": "PRAYAGRAJ",
    "IXJH": "JAMMU", "IXMH": "MADURAI", "IXUH": "AURANGABAD MAHARASHTRA", "IXUWAL": "WALUJ AURANGABAD",
    "JALGH": "JALGAON", "JALNAH": "JALNA", "JBLH": "JABALPUR", "JDPH": "JODHPUR",
    "JHSH": "JHANSI", "JJPRH": "JAJPUR", "JLRH": "JALANDHAR", "JNDSF1": "JIND",
    "JNRH": "JAMNAGAR", "JPRBPH": "GOPALPURA JAIPUR", "JPRH": "JAIPUR", "JPRHV": "Jaipur, Rajasthan",
    "JSRH": "JAMSHEDPUR", "KARADH": "KARAD", "KASH": "KASHIPUR", "KBMH": "KUMBAKONAM",
    "KGPRH": "KHARAGPUR", "KHDH": "KANHANGAD", "KHPH": "KHOPOLI", "KHSH": "KHED SHIVAPUR PUNE",
    "KLCHRH": "KOLENCHERY", "KLKH": "KALKA", "KLMH": "KOLLAM", "KLPH": "KOLHAPUR",
    "KLPTAH": "KALPETTA", "KNDLH": "KHANDALA", "KNDRSF": "KONDAPUR HYDERABAD", "KNLH": "KARNAL",
    "KNP1": "KANPUR", "KNPKNB": "KANPUR", "KNPLYH": "KARUNAGAPPALLY", "KNRH": "KANNUR",
    "KOTH": "KOTA", "KOTTH": "KOTTAYAM", "KRMNB": "KARIMNAGAR", "KRNB": "KRISHNAGAR",
    "KRNLB": "KURNOOL", "KSDH": "KASARGOD", "KTKLH": "KOTTAKKAL", "KTKRAH": "KOTTARAKKARA",
    "KTMGM": "KOTHAMANGALAM", "KTPNAH": "KATTAPPANA", "KYKLMH": "KAYAMKULAM", "LDHH": "LUDHIANA",
    "LKOCB": "LUCKNOW", "LKOH": "LUCKNOW", "LKOTP1": "LUCKNOW", "LKOTPVB": "Transport Nagar, Lucknow",
    "LLGNB": "LALUNGAON GUWAHATI", "LTRH": "LATUR", "MBDH": "MORADABAD", "MCDH": "MECHEDA",
    "MDCLB": "MEDCHAL", "MHLH": "MOHALI", "MLDS": "MALDA", "MLRH": "MANGALURU",
    "MNSRH": "MANESAR", "MRTAS": "MEERUT", "MRTH": "MEERUT", "MSNH": "MEHSANA",
    "MTHB": "MATHURA", "MTHRH": "MOTIHARI", "MUMANDH": "ANDHERI WEST MUMBAI", "MUMBSH": "BOISAR",
    "MUMCHE": "CHEMBUR MUMBAI", "MUMDAH": "DAHISAR MUMBAI", "MUMFORT": "FORT MUMBAI", "MUMGE": "GOREGAON MUMBAI",
    "MUMGTK": "GHATKOPAR MUMBAI", "MUMH": "MUMBAI", "MUMLWP": "LOWER PAREL MUMBAI", "MUMMIDC": "ANDHERI EAST MUMBAI",
    "MUMMLD": "MALAD WEST MUMBAI", "MUMSPD": "SANPADA NAVI MUMBAI", "MUMTCS": "MUMBAI", "MVTPAH": "MUVATTUPUZHA",
    "MVTSF": "KOOTHATTUKULAM", "MYSH": "MYSURU", "MZNH": "MUZAFFARNAGAR", "MZPH": "MUZAFFARPUR",
    "NDAGR": "GREATER NOIDA", "NDAH": "NOIDA", "NDAPH2": "NOIDA PHASE 2", "NDDH": "NANDED",
    "NGPH": "NAGPUR", "NGPLAVA": "NAGPUR", "NGPSAD": "NAGPUR", "NGPWDI": "WADI NAGPUR",
    "NGRCH": "NAGERCOIL", "NSKH": "NASHIK", "PALISF": "PALI RAJASTHAN", "PATBCH": "PATNA",
    "PATCH": "PATNA", "PATH": "PATNA", "PATKBO": "KANKARBAGH PATNA", "PATKP": "PATNA",
    "PATROB": "PATNA", "PATVB": "Patna, Bihar", "PDYH": "PONDICHERRY", "PHGH": "PHAGWARA",
    "PKDH": "PALAKKAD", "PKLH": "PANCHKULA", "PNPH": "PANIPAT", "PNQ72": "MARUNJI PUNE",
    "PNQBH": "BHOSARI PUNE", "PNQCH": "CHAKAN PUNE", "PNQFG": "FURSUNGI PUNE", "PNQH": "PUNE",
    "PNQHWH": "HINJEWADI PUNE", "PNQJH": "JEJURI PUNE", "PNQKK": "KURKUMBH PUNE", "PNQLH": "LONAVALA",
    "PNQMCR": "MANCHAR PUNE", "PNQNH": "NAGAR ROAD PUNE", "PNQP41": "FATIMA NAGAR PUNE", "PNQP42": "SHIVAJINAGAR PUNE",
    "PNQP57": "BANER PUNE", "PNQPB": "PIMPRI PUNE", "PNQRJNH": "RANJANGAON PUNE", "PNQSH": "SWARGATE PUNE",
    "PNQWH": "WAGHOLI PUNE", "PNVLH": "PANVEL", "PRBNH": "PARBHANI", "PRDSSF": "PARADISE SECUNDERABAD",
    "PRNA": "PURNIA", "PRRH": "PORUR CHENNAI", "PTAH": "PATHANAMTHITTA", "PTMB": "PITHAMPUR",
    "PTQH": "PATHANKOT", "PWNH": "PARWANOO", "PYNRH": "PAYYANNUR", "RAIH": "RAIPUR CHHATTISGARH",
    "RBL1": "RAEBARELI", "RJPH": "RAJPURA", "RKLS": "ROURKELA", "RKSH": "RISHIKESH",
    "RKTH": "RAJKOT", "RNC1": "RANCHI", "RRKH": "ROORKEE", "RTQH": "ROHTAK",
    "RUDH": "RUDRAPUR", "RWRH": "REWARI", "RYGH": "RAYAGADA", "SBDH": "SAHIBABAD",
    "SGLH": "SANGLI", "SGNSF": "SRIGANGANAGAR", "SHIRH": "Shirwal, Maharashtra", "SHNRH": "SHORNUR",
    "SIKRH": "SIKAR", "SILSF": "SILVASSA", "SJPB": "SHAHJAHANPUR", "SKPB": "SHEIKHPURA",
    "SLGH": "SILIGURI", "SLMH": "SALEM", "SLPSF": "SULTANPUR", "SMLH": "SHIMLA",
    "SMPHB": "SAMASTIPUR", "SNP2": "KUNDLI SONIPAT", "SNPH": "SONIPAT", "SNTPH": "SHANTIPUR",
    "SODH": "SODEPUR", "SOLH": "SOLAPUR", "SREH": "SAHARANPUR", "SRPH": "SRIPERUMBUDUR",
    "SRTH": "SURAT", "SSBD": "SHAMSHABAD HYDERABAD", "STMH": "SITAMARHI", "STRAH": "SATARA",
    "SXRS": "SRINAGAR", "SXRSH": "SRINAGAR", "TDPAH": "THODUPUZHA", "TDPCH": "CHERUTHONY",
    "THRH": "THRISSUR", "TLYH": "THALASSERY", "TNQH": "THANE", "TNQKLY": "KALYAN",
    "TRPH1": "TIRUPUR", "TRVH": "TRIVANDRUM", "TRYH": "TRICHY", "TVLAH": "THIRUVALLA",
    "TVLH": "TIRUNELVELI", "UDPH": "UDAIPUR", "UDPIH": "UDUPI", "VASAIH": "VASAI",
    "VASAOH": "VASAI", "VJAGN": "VIJAYAWADA", "VJAH": "VIJAYAWADA", "VLRS": "VELLORE",
    "VNS1": "VARANASI", "VNSTPT": "VARANASI", "VPIH": "VAPI", "VPMH": "VILLUPURAM",
    "VTZH": "VISAKHAPATNAM", "WALISP": "ISLAMPUR MAHARASHTRA", "WRGH": "WARANGAL", "WRGLSF": "Warangal, Telangana",
    "YNRH": "YAMUNA NAGAR", "YVMSF": "YAVATMAL", "ZKPH": "ZIRAKPUR", "ZRASF": "ZIRA PUNJAB",
}

EXTRA_REF_COLS = {
    "Running_Band", "Primary_Route", "Primary_RouteCode", "All_Routes_Operated",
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
                for _, r in df.iterrows():
                    z = str(r[c_zone]).strip().upper()
                    ro = str(r[c_ro]).strip().upper()
                    br = str(r[c_br]).strip().upper()
                    if not br or br in {"NAN", "NONE"} or not ro or ro in {"NAN", "NONE"} or z == "GRAND TOTAL":
                        continue
                    if ro == "BHORO" or br in BHORO_BRANCHES:
                        ro, z = "BHORO", "WEST"
                    branch_map[br] = (ro, z)
                    ro_zone_map[ro] = z
        except Exception:
            pass
    ro_zone_map["BHORO"] = "WEST"
    for br in list(branch_map.keys()):
        if branch_map[br][0] == "BHORO" or br in BHORO_BRANCHES:
            branch_map[br] = ("BHORO", "WEST")
    return branch_map, ro_zone_map


@st.cache_data(show_spinner=False)
def read_contract_files_cached(file_payloads, sheet_name="ContractVehicle_DetailReport"):
    frames = []
    for fname, fbytes in file_payloads:
        bio = io.BytesIO(fbytes)
        if fname.lower().endswith(".csv"):
            df = pd.read_csv(bio, low_memory=False)
        else:
            xls = pd.ExcelFile(bio)
            target_sheet = sheet_name if sheet_name in xls.sheet_names else xls.sheet_names[0]
            df = pd.read_excel(xls, sheet_name=target_sheet)
        df["_SourceFile"] = fname
        frames.append(df)
    return pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()


@st.cache_data(show_spinner=False)
def read_mcd_lookup_cached(file_payloads):
    wanted_norm = {"mastercdno", "routecode", "route", "mcdfromzone", "mcdfromro", "mcdfrombranch", "lhtype"}
    frames = []
    for fname, fbytes in file_payloads:
        bio = io.BytesIO(fbytes)
        if fname.lower().endswith(".csv"):
            df = pd.read_csv(
                bio,
                usecols=lambda c: re.sub(r"[^a-z0-9]", "", str(c).lower()) in wanted_norm,
                low_memory=False,
            )
        else:
            df = pd.read_excel(
                bio,
                usecols=lambda c: re.sub(r"[^a-z0-9]", "", str(c).lower()) in wanted_norm,
            )
        if not df.empty:
            frames.append(df)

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
# 2. OFFICE MASTER & VERIFIED ROAD DISTANCE ENGINE
# =========================================================
def _dms_to_decimal(val):
    if pd.isna(val):
        return None
    s = str(val).strip()
    if not s or s.lower() in {"nan", "none", "null", "-"}:
        return None
    try:
        return float(s)
    except ValueError:
        pass
    m = re.match(
        r"""^\s*(\d+(?:\.\d+)?)\s*[°d]\s*(\d+(?:\.\d+)?)?\s*['’m]?\s*(\d+(?:\.\d+)?)?\s*["”s]?\s*([NSEW])?\s*$""",
        s,
        re.IGNORECASE,
    )
    if not m:
        return None
    dec = float(m.group(1)) + float(m.group(2) or 0) / 60.0 + float(m.group(3) or 0) / 3600.0
    if (m.group(4) or "").upper() in {"S", "W"}:
        dec = -dec
    return round(dec, 6)


def _is_valid_india_coord(lat, lng):
    return lat is not None and lng is not None and (6.0 <= lat <= 38.0) and (68.0 <= lng <= 98.0)


def _haversine_road_est(lat1, lon1, lat2, lon2):
    r = 6371.0
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dp = math.radians(lat2 - lat1)
    dl = math.radians(lon2 - lon1)
    a = math.sin(dp / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dl / 2) ** 2
    return round(2 * r * math.asin(math.sqrt(a)) * 1.25, 2)


def load_json_cache(path):
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}
    return {}


def save_json_cache(path, data):
    try:
        with open(path, "w", encoding="utf-8") as f:
            json.dump(data, f, indent=2)
    except Exception:
        pass


@st.cache_data(show_spinner=False)
def load_office_master_cached(file_bytes, file_path=None):
    df = pd.read_excel(io.BytesIO(file_bytes)) if file_bytes is not None else pd.read_excel(file_path)
    df.columns = [str(c).strip() for c in df.columns]
    geo_cache = load_json_cache(GEO_CACHE_FILE)
    office_map = {}
    audit_rows = []

    for _, row in df.iterrows():
        code = str(row.get("OfficeCode", "")).strip().upper()
        if not code or code == "NAN":
            continue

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

            if raw_lat is None and code in geo_cache:
                raw_lat, raw_lng = geo_cache[code]["lat"], geo_cache[code]["lng"]
                status = "Geo Cache"

        ro_code = str(row.get("OPSROCode", "")).strip().upper()
        office_map[code] = {
            "ro": ro_code,
            "zone": RO_TO_ZONE_FALLBACK.get(ro_code, "OTHER"),
            "name": str(row.get("OfficeName", "")).strip(),
            "city": str(row.get("CityName", "")).strip(),
            "state": str(row.get("StateName", "")).strip(),
            "pincode": str(row.get("Pincode", "")).split(".")[0].strip(),
            "lat": raw_lat,
            "lng": raw_lng,
            "status": status,
        }
        if status != "OK":
            audit_rows.append({
                "OfficeCode": code, "OPSROCode": ro_code, "City": office_map[code]["city"],
                "Pincode": office_map[code]["pincode"], "Lat": raw_lat, "Lng": raw_lng, "Status": status,
            })
    return office_map, pd.DataFrame(audit_rows)


def geocode_place_query(query, provider="osrm", google_api_key=""):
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
                timeout=4,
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
            headers={"User-Agent": "FeederRouteTool/1.0"},
            timeout=4,
        ).json()
        if r:
            return float(r[0]["lat"]), float(r[0]["lon"])
    except Exception:
        pass
    return None, None


def geocode_missing_offices(office_map, codes_needed, provider="osrm", google_api_key=""):
    geo_cache = load_json_cache(GEO_CACHE_FILE)
    updated = False
    for code in sorted(set(codes_needed)):
        info = office_map.get(code)
        if info and info["lat"] is not None and info["lng"] is not None:
            continue
        if code in geo_cache and _is_valid_india_coord(geo_cache[code].get("lat"), geo_cache[code].get("lng")):
            lat, lng = geo_cache[code]["lat"], geo_cache[code]["lng"]
            if not info:
                ro, z = DEFAULT_BRANCH_RO_ZONE.get(code, ("UNMAPPED", "UNMAPPED"))
                office_map[code] = {
                    "ro": ro, "zone": z, "name": DEFAULT_BRANCH_PLACES.get(code, code),
                    "city": DEFAULT_BRANCH_PLACES.get(code, code), "state": "", "pincode": "",
                    "lat": lat, "lng": lng, "status": "Geo Cache",
                }
            else:
                info["lat"], info["lng"] = lat, lng
                info["status"] = "Geo Cache"
            continue

        queries = []
        if info:
            pin = str(info.get("pincode", "")).strip()
            city = str(info.get("city", "")).strip()
            state = str(info.get("state", "")).strip()
            if pin and len(pin) == 6 and pin.isdigit():
                queries.append(f"{pin}, {city}, India" if city else f"{pin}, India")
            if city:
                queries.append(f"{city}, {state}, India" if state else f"{city}, India")
        elif code in DEFAULT_BRANCH_PLACES:
            queries.append(f"{DEFAULT_BRANCH_PLACES[code]}, India")

        lat, lng = None, None
        for q in queries:
            lat, lng = geocode_place_query(q, provider=provider, google_api_key=google_api_key)
            if _is_valid_india_coord(lat, lng):
                break
            if provider != "google":
                time.sleep(0.15)

        if _is_valid_india_coord(lat, lng):
            if not info:
                ro, z = DEFAULT_BRANCH_RO_ZONE.get(code, ("UNMAPPED", "UNMAPPED"))
                office_map[code] = {
                    "ro": ro, "zone": z, "name": DEFAULT_BRANCH_PLACES.get(code, code),
                    "city": DEFAULT_BRANCH_PLACES.get(code, code), "state": "", "pincode": "",
                    "lat": lat, "lng": lng, "status": f"Auto-Geocoded ({provider.upper()})",
                }
            else:
                info["lat"], info["lng"] = lat, lng
                info["status"] = f"Pincode/City Geocoded ({provider.upper()})"
            geo_cache[code] = {"lat": lat, "lng": lng}
            updated = True

    if updated:
        save_json_cache(GEO_CACHE_FILE, geo_cache)
    return office_map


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


def _fetch_leg_km(a, b, c1, c2, provider="osrm", google_api_key=""):
    lat1, lng1 = c1
    lat2, lng2 = c2
    if provider == "google" and google_api_key:
        try:
            r = requests.get(
                "https://maps.googleapis.com/maps/api/directions/json",
                params={"origin": f"{lat1},{lng1}", "destination": f"{lat2},{lng2}", "mode": "driving", "key": google_api_key},
                timeout=4,
            ).json()
            if r.get("status") == "OK":
                return a, b, round(r["routes"][0]["legs"][0]["distance"]["value"] / 1000.0, 2), "Google Maps"
        except Exception:
            pass
    if provider in {"osrm", "google"}:
        try:
            url = f"http://router.project-osrm.org/route/v1/driving/{lng1},{lat1};{lng2},{lat2}?overview=false"
            r = requests.get(url, timeout=4).json()
            if r.get("code") == "Ok" and r.get("routes"):
                return a, b, round(r["routes"][0]["distance"] / 1000.0, 2), "OSRM"
        except Exception:
            pass
    return a, b, _haversine_road_est(lat1, lng1, lat2, lng2), "Est (x1.25)"


def compute_unique_route_distances(unique_routes, office_map, provider="osrm", google_api_key="", external_cache=None, progress_cb=None):
    cache = load_json_cache(CACHE_FILE)
    if external_cache:
        cache.update(external_cache)

    all_stops = set()
    parsed_routes = {}
    for r in unique_routes:
        stops = parse_route_stops(r)
        parsed_routes[r] = stops
        all_stops.update(stops)

    missing_coords_stops = [s for s in all_stops if (s not in office_map) or (office_map[s]["lat"] is None)]
    if missing_coords_stops:
        office_map = geocode_missing_offices(office_map, missing_coords_stops, provider=provider, google_api_key=google_api_key)

    legs_to_fetch = {}
    for stops in parsed_routes.values():
        for i in range(len(stops) - 1):
            a, b = stops[i], stops[i + 1]
            leg_key, rev_key = f"{a}__{b}", f"{b}__{a}"
            in_cache = leg_key in cache and (provider != "google" or cache[leg_key].get("source") == "Google Maps")
            rev_in_cache = rev_key in cache and (provider != "google" or cache[rev_key].get("source") == "Google Maps")
            if in_cache or rev_in_cache:
                continue
            info_a, info_b = office_map.get(a), office_map.get(b)
            if info_a and info_b and info_a["lat"] is not None and info_b["lat"] is not None:
                pair_key = leg_key if a <= b else rev_key
                if pair_key not in legs_to_fetch:
                    legs_to_fetch[pair_key] = (a, b, (info_a["lat"], info_a["lng"]), (info_b["lat"], info_b["lng"]))

    cache_dirty = False
    total_legs = len(legs_to_fetch)
    if total_legs > 0:
        max_workers = 8 if provider == "google" else 5
        done_count = 0
        with ThreadPoolExecutor(max_workers=max_workers) as ex:
            futures = [ex.submit(_fetch_leg_km, a, b, c1, c2, provider, google_api_key) for (a, b, c1, c2) in legs_to_fetch.values()]
            for fut in as_completed(futures):
                a, b, km, src = fut.result()
                cache[f"{a}__{b}"] = {"km": km, "source": src}
                cache_dirty = True
                done_count += 1
                if progress_cb and (done_count % 5 == 0 or done_count == total_legs):
                    progress_cb(done_count / total_legs)

    if cache_dirty:
        save_json_cache(CACHE_FILE, cache)

    route_km, route_mapped, audit_rows = {}, {}, []
    for route, stops in parsed_routes.items():
        if len(stops) < 2:
            route_km[route], route_mapped[route] = 0.0, False
            audit_rows.append({"Route": route, "Total_KM": 0.0, "Status": "Single/Blank Stop", "Missing_Codes": "", "Stops": len(stops), "Source": ""})
            continue
        total_km, missing, sources = 0.0, [], set()
        for i in range(len(stops) - 1):
            a, b = stops[i], stops[i + 1]
            leg_key, rev_key = f"{a}__{b}", f"{b}__{a}"
            if leg_key in cache:
                total_km += cache[leg_key]["km"]
                sources.add(cache[leg_key]["source"])
            elif rev_key in cache:
                total_km += cache[rev_key]["km"]
                sources.add(cache[rev_key]["source"])
            else:
                if a not in office_map or office_map[a]["lat"] is None:
                    missing.append(a)
                if b not in office_map or office_map[b]["lat"] is None:
                    missing.append(b)
        is_ok = (len(missing) == 0) and (total_km > 0)
        route_km[route], route_mapped[route] = round(total_km, 2), is_ok
        audit_rows.append({
            "Route": route, "Total_KM": round(total_km, 2),
            "Status": "OK" if is_ok else "Missing Coords",
            "Missing_Codes": ", ".join(sorted(set(missing))),
            "Stops": len(stops), "Source": ", ".join(sorted(sources)),
        })

    audit_df = pd.DataFrame(audit_rows)
    if not audit_df.empty:
        audit_df["_ord"] = np.where(audit_df["Status"] == "OK", 1, 0)
        audit_df = audit_df.sort_values(by=["_ord", "Total_KM"], ascending=[True, False]).drop(columns=["_ord"]).reset_index(drop=True)
    return route_km, route_mapped, audit_df, cache


# =========================================================
# 3. PURE PANDAS + NUMPY FAST FEEDER ENGINE (ZERO DUCKDB)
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
    dt = pd.to_datetime(raw_df[col_map["date"]], errors="coerce")
    veh = raw_df[col_map["vehicle"]].astype(str).str.upper().str.replace(r"[^A-Z0-9]", "", regex=True)

    mask = type_clean.isin(TARGET_TYPES) & dt.notna() & (veh != "")
    sub = raw_df.loc[mask].copy()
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
        df.drop(columns=["MasterCDNo_Key", "MCD_Route", "MCD_RouteCode", "MCD_Zone", "MCD_RO", "MCD_Branch"], inplace=True, errors="ignore")
    else:
        df["Route_Str"], df["Route_Code"] = df["Raw_Route"], df["Raw_RouteCode"]
        df["Origin_Branch"], df["Origin_RO"], df["Zone"] = df["Raw_Origin"], df["Raw_RO"], df["Raw_Zone"]

    first_stop = pd.Series(df["Route_Str"]).str.split(r"[-/>|,→]+").str[0].fillna("")
    df["Origin_Branch"] = np.where(df["Origin_Branch"].eq(""), first_stop, df["Origin_Branch"])
    return df, matched_count, mcd_rows_total


def attach_route_kms(df, office_map, branch_map, ro_zone_map, route_km_map, route_mapped_map):
    df = df.copy()
    first_stop = df["Route_Str"].astype(str).str.split(r"[-/>|,→]+").str[0].str.strip().str.upper().replace({"NAN": "", "NONE": ""})
    df["Origin_Branch"] = np.where(df["Origin_Branch"].astype(str).str.strip().ne(""), df["Origin_Branch"].astype(str).str.strip().str.upper(), first_stop)

    bm_ro = df["Origin_Branch"].map(lambda x: branch_map.get(x, ("", ""))[0])
    bm_zone = df["Origin_Branch"].map(lambda x: branch_map.get(x, ("", ""))[1])
    om_ro = df["Origin_Branch"].map(lambda x: office_map.get(x, {}).get("ro", ""))

    df["Origin_RO"] = np.where(bm_ro.ne(""), bm_ro, np.where(om_ro.ne(""), om_ro, df["Origin_RO"]))
    df["Origin_RO"] = np.where(df["Origin_RO"].eq(""), "UNMAPPED", df["Origin_RO"])

    ro_z = df["Origin_RO"].map(lambda x: ro_zone_map.get(x, ""))
    df["Zone"] = np.where(bm_zone.ne(""), bm_zone, np.where(ro_z.ne(""), ro_z, df["Zone"]))
    df["Zone"] = np.where(df["Zone"].eq(""), "UNMAPPED", df["Zone"])

    is_bhoro = df["Origin_RO"].eq("BHORO") | df["Origin_Branch"].isin(BHORO_BRANCHES)
    df["Origin_RO"] = np.where(is_bhoro, "BHORO", df["Origin_RO"])
    df["Zone"] = np.where(is_bhoro, "WEST", df["Zone"])

    df["Trip_KM"] = df["Route_Str"].map(route_km_map).fillna(0.0)
    df["KM_Mapped"] = df["Route_Str"].map(route_mapped_map).fillna(False).astype(int)
    df["MCD_KM"] = np.where(df["Type_Clean"].isin(MCD_TYPES), df["Trip_KM"], 0.0)
    df["OFD_KM"] = np.where(df["Type_Clean"] == "OFD", df["Trip_KM"], 0.0)
    df["PICKUP_KM"] = np.where(df["Type_Clean"] == "PICKUP", df["Trip_KM"], 0.0)
    df["COLOADER_KM"] = np.where(df["Type_Clean"] == "CO-LOADER", df["Trip_KM"], 0.0)
    return df


def _agg_summary_group(day_df, group_cols, extra_first=None, sort_by="Total_Cost", ascending=False):
    agg_dict = {
        "Vehicle_No": "nunique",
        "Date": "count",
        "Day_Trips": "sum",
        "Total_KMs": "sum",
        "Day_Cost": "sum",
        "Day_Weight": "sum",
        "Day_Capacity": "sum",
        "MCD_KMs": "sum",
        "OFD_KMs": "sum",
        "Pickup_KMs": "sum",
        "CoLoader_KMs": "sum",
    }
    if extra_first:
        for k in extra_first:
            agg_dict[k] = "first"

    g = day_df.groupby(group_cols, as_index=False).agg(agg_dict)
    g.rename(columns={
        "Vehicle_No": "Vehicles",
        "Date": "Working_Days",
        "Day_Trips": "Total_Trips",
        "Day_Cost": "Total_Cost",
    }, inplace=True)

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
    g = g[cols].sort_values(by=sort_by, ascending=ascending).reset_index(drop=True)
    return g


def build_feeder_report(
    trips_df,
    monthly_divisor=26.0,
    months_filter=None,
    zone_filter=None,
    ro_filter=None,
    contract_filter=None,
    low_km_limit=50,
    cpk_limit=5.0,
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

    # 1. Vehicle + Date level (1 unique day = 1 cost, even if vehicle does 2-4+ trips!)
    day_df = (
        df.groupby(["Vehicle_No", "Date"], as_index=False)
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
            Types_Used=("Type_Clean", lambda s: ", ".join(sorted(set(s)))),
            Routes_Run=("Route_Str", lambda s: " | ".join(sorted({x for x in s if x}))),
            Route_Codes=("Route_Code", lambda s: ", ".join(sorted({x for x in s if x}))),
        )
        .sort_values(["Vehicle_No", "Date"])
        .reset_index(drop=True)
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

    # 2. Vehicle-level type flags & unique routes (safe on empty routes)
    non_blank_routes = df[df["Route_Str"].astype(str).str.strip().ne("")]
    if non_blank_routes.empty:
        veh_route_stats = pd.DataFrame(columns=["Vehicle_No", "Unique_Routes_Count", "All_Routes_Operated", "Primary_Route", "Primary_RouteCode"])
    else:
        veh_route_stats = (
            non_blank_routes.groupby("Vehicle_No")
            .agg(
                Unique_Routes_Count=("Route_Str", "nunique"),
                All_Routes_Operated=("Route_Str", lambda s: " | ".join(sorted(set(s)))),
                Primary_Route=("Route_Str", lambda s: s.value_counts().index[0]),
                Primary_RouteCode=("Route_Code", lambda s: s.value_counts().index[0] if len(s.value_counts()) else ""),
            )
            .reset_index()
        )

    veh_type_sets = df.groupby("Vehicle_No")["Type_Clean"].agg(lambda s: set(s)).to_dict()

    veh_df = (
        day_df.groupby("Vehicle_No", as_index=False)
        .agg(
            Zone=("Zone", "first"),
            Origin_RO=("Origin_RO", "first"),
            Origin_Branch=("Origin_Branch", "first"),
            Contract_Type=("Contract_Type", "first"),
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

    veh_df = veh_df.merge(veh_route_stats, on="Vehicle_No", how="left")
    veh_df["Unique_Routes_Count"] = veh_df["Unique_Routes_Count"].fillna(0).astype(int)
    veh_df["All_Routes_Operated"] = veh_df["All_Routes_Operated"].fillna("")
    veh_df["Primary_Route"] = veh_df["Primary_Route"].fillna("")
    veh_df["Primary_RouteCode"] = veh_df["Primary_RouteCode"].fillna("")
    veh_df["Route_Pattern"] = np.where(veh_df["Unique_Routes_Count"] > 1, "Multi-Route", "Single Route")

    def _classify(v):
        ts = veh_type_sets.get(v, set())
        has_mcd = bool(ts & MCD_TYPES)
        non_mcd = ts - MCD_TYPES
        if has_mcd and not non_mcd:
            return "Only MCD"
        if has_mcd:
            return "MCD + Mixed"
        if ts == {"OFD"}:
            return "Only OFD"
        if ts == {"PICKUP"}:
            return "Only Pickup"
        if ts == {"CO-LOADER"}:
            return "Only Co-Loader"
        return "Other Non-MCD Mixed"

    veh_df["Category"] = veh_df["Vehicle_No"].map(_classify)
    veh_df["Types_Operated"] = veh_df["Vehicle_No"].map(lambda v: ", ".join(sorted(veh_type_sets.get(v, set()))))
    veh_df["Unmapped_Trips"] = (veh_df["Total_Trips"] - veh_df["Mapped_Trips"]).astype(int)

    veh_df["Avg_KM_Per_Day"] = np.where(veh_df["Working_Days"] > 0, veh_df["Total_KMs"] / veh_df["Working_Days"], 0.0).round(1)
    veh_df["Cost_Per_KM"] = np.where(veh_df["Total_KMs"] > 0, veh_df["Total_Cost"] / veh_df["Total_KMs"], 0.0).round(2)
    veh_df["Cost_Per_KG"] = np.where(veh_df["Carried_Weight"] > 0, veh_df["Total_Cost"] / veh_df["Carried_Weight"], 0.0).round(2)
    veh_df["Utilization_%"] = np.where(veh_df["Total_Capacity"] > 0, (veh_df["Carried_Weight"] / veh_df["Total_Capacity"]) * 100.0, 0.0).round(1)

    for c in ["Per_Day_Cost", "Total_Cost", "MCD_KMs", "OFD_KMs", "Pickup_KMs", "CoLoader_KMs", "Total_KMs"]:
        veh_df[c] = veh_df[c].round(2)
    for c in ["Carried_Weight", "Total_Capacity"]:
        veh_df[c] = veh_df[c].round(1)

    veh_df["Running_Band"] = pd.cut(
        veh_df["Avg_KM_Per_Day"],
        bins=[-1, 0.01, 50, 100, 200, 1000000],
        labels=["0 KM (Check Route)", "< 50 km/day", "50-100 km/day", "100-200 km/day", "200+ km/day"],
    ).astype(str)

    def _action_tag(r):
        if r["Total_KMs"] <= 0:
            return "0 KM (Fix Route)"
        if r["Avg_KM_Per_Day"] < low_km_limit and "MONTH" in str(r["Contract_Type"]).upper():
            return f"Club with OFD/Pickup (<{low_km_limit} km/d)"
        if r["Avg_KM_Per_Day"] < low_km_limit:
            return f"Low Running (<{low_km_limit} km/d)"
        if r["Cost_Per_KG"] > cpk_limit:
            return f"High Cost/KG (>₹{cpk_limit:.0f})"
        if r["Unique_Routes_Count"] > 1:
            return "Multi-Route"
        return "Optimal"

    veh_df["Action_Tag"] = veh_df.apply(_action_tag, axis=1)

    # Chronological Month-wise KMs pivot per vehicle
    ordered_months = day_df[["Month_Key", "Month"]].drop_duplicates().sort_values("Month_Key")["Month"].tolist()
    m_piv = day_df.pivot_table(index="Vehicle_No", columns="Month", values="Total_KMs", aggfunc="sum", fill_value=0.0).round(2)
    month_km_cols = []
    for m in ordered_months:
        col_name = f"{m}_KMs"
        if m in m_piv.columns:
            m_piv.rename(columns={m: col_name}, inplace=True)
            month_km_cols.append(col_name)
    m_piv = m_piv[month_km_cols].reset_index()
    veh_df = veh_df.merge(m_piv, on="Vehicle_No", how="left")
    for mc in month_km_cols:
        veh_df[mc] = veh_df[mc].fillna(0.0).round(2)

    front_cols = (
        [
            "Vehicle_No", "Zone", "Origin_RO", "Origin_Branch", "Contract_Type",
            "Working_Days", "Total_Trips", "Unique_Routes_Count", "Route_Pattern",
        ]
        + month_km_cols
        + [
            "MCD_KMs", "OFD_KMs", "Pickup_KMs", "CoLoader_KMs",
            "Total_KMs", "Avg_KM_Per_Day", "Per_Day_Cost", "Total_Cost",
            "Cost_Per_KM", "Cost_Per_KG", "Utilization_%", "Action_Tag",
        ]
    )
    back_cols = [
        "Running_Band", "Primary_Route", "Primary_RouteCode", "All_Routes_Operated",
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
        "Vehicles", "Working_Days", "Total_Trips", "Unique_Routes_Count", "Total_Cost",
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
    """
    Ultra-clean row-wise table: Vehicle_No + Unique Routes ONLY (zero faltu columns).
    Sorted logically by Vehicle_No (A-Z) and Total_KM (High-to-Low).
    """
    if not vehicle_set or trips_df.empty:
        return pd.DataFrame(), {}
    sub = trips_df[trips_df["Vehicle_No"].isin(vehicle_set)].copy()
    if only_mcd:
        sub = sub[sub["Type_Clean"].isin(MCD_TYPES)]
    if sub.empty:
        return pd.DataFrame(), {}

    grp = (
        sub.groupby(["Vehicle_No", "Route_Str", "Route_Code"], as_index=False)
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
    ].copy()
    if raw_sub.empty:
        return pd.DataFrame()
    raw_sub = raw_sub.sort_values(by=["Vehicle_No", "Date", "Route_Str", "Ref_Key"]).reset_index(drop=True)
    keep_cols = [
        "Vehicle_No", "Date", "Month_Label", "Zone", "Origin_RO", "Origin_Branch",
        "Route_Str", "Trip_KM", "Contract_Type", "Raw_Cost", "Type_Clean",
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
# 4. PURE OPENPYXL EXCEL 2013 STYLED EXPORTER (ZERO XLSXWRITER)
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
    route_jump_map=None, route_sheet_name="Only_MCD_Unique_Routes",
):
    safe = sheet_name[:31]
    ws = wb.create_sheet(title=safe)
    out_df = add_top_grand_total_row(df) if add_total else df.copy()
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

    # Data rows
    u_col_idx = cols.index("Unique_Routes_Count") + 1 if (route_jump_map and "Unique_Routes_Count" in cols and "Vehicle_No" in cols) else None
    v_col_pos = cols.index("Vehicle_No") if "Vehicle_No" in cols else None

    for r_i, row_vals in enumerate(out_df.itertuples(index=False, name=None), start=2):
        is_tot = add_total and (r_i == 2)
        is_zebra = (not is_tot) and (r_i % 2 == 1)
        for c_idx, val in enumerate(row_vals, start=1):
            col_name = cols[c_idx - 1]
            # Clickable Excel 2013 HYPERLINK on Unique_Routes_Count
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

    # Conditional Formatting (Excel 2013 compatible)
    start_cf = 3 if add_total else 2
    end_cf = n_rows + 1
    if end_cf >= start_cf:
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
        _write_openpyxl_sheet(wb, "Only_MCD_Raw_Data", only_mcd_raw_df, False, cpk_limit, util_limit)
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
        _write_openpyxl_sheet(wb, "Only_MCD_Raw_Data", only_mcd_raw_df, False, cpk_limit, util_limit)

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
        _write_openpyxl_sheet(wb, "Raw_Trips", v_trips, False)
    if not wb.sheetnames:
        wb.create_sheet("No_Data")
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


# =========================================================
# 5. UI COMPONENTS
# =========================================================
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
        st.dataframe(top5, use_container_width=True, hide_index=True, height=200)


def render_vehicle_drilldown(vehicle_no, veh_row, day_df, trips_df):
    st.divider()
    st.subheader(f"Vehicle Detail: {vehicle_no} ({veh_row['Category']}) — {int(veh_row['Unique_Routes_Count'])} Unique Route(s)")

    v_days = day_df[day_df["Vehicle_No"] == vehicle_no].sort_values("Date", ascending=False)
    v_trips = trips_df[trips_df["Vehicle_No"] == vehicle_no].sort_values(["Date", "Route_Str", "Ref_Key"])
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
            st.dataframe(v_uniq_show, use_container_width=True, hide_index=True)
        else:
            st.info("No mapped routes found for this vehicle.")
    with t2:
        day_cols = ["Date", "Day_Trips", "Total_KMs", "Day_Cost", "Routes_Run", "Types_Used"]
        if veh_row.get("Category") != "Only MCD":
            day_cols += ["MCD_KMs", "OFD_KMs", "Pickup_KMs", "CoLoader_KMs"]
        st.dataframe(v_days[day_cols], use_container_width=True, hide_index=True)
    with t3:
        st.dataframe(
            v_trips[["Date", "Route_Str", "Trip_KM", "Type_Clean", "Contract_Type", "Raw_Cost", "Ref_Key", "Route_Code", "Vendor_Name"]],
            use_container_width=True,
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


def render_live_distance_calculator(office_map, provider="osrm", google_api_key=""):
    st.subheader("Live Road Distance Calculator (Hub / City / Pincode)")
    st.caption("Koi bhi 2 ya zyada Hubs, Cities, ya Pincodes daalo — real-time road KM aur Pincode comparison turant milega.")

    mode = st.radio("Input Mode", ["Pick Hubs (Dropdown)", "Type Any City / Pincode / Route"], horizontal=True, key="live_calc_mode")
    hub_list = sorted(set(list(office_map.keys()) + list(DEFAULT_BRANCH_PLACES.keys())))

    if mode == "Pick Hubs (Dropdown)":
        c1, c2, c3 = st.columns(3)
        o_hub = c1.selectbox("Origin Hub", hub_list, index=hub_list.index("DELAP") if "DELAP" in hub_list else 0, key="lc_o")
        via_hubs = c2.multiselect("Via Hub(s) (Optional)", hub_list, key="lc_via")
        d_hub = c3.selectbox("Destination Hub", hub_list, index=hub_list.index("AGRH") if "AGRH" in hub_list else 1, key="lc_d")
        stops_input = [o_hub] + via_hubs + [d_hub]
    else:
        route_text = st.text_input("Enter Route (dash `-` se separate karo)", value="DELAP - AGRH - KNP1", key="lc_text")
        stops_input = [p.strip() for p in re.split(r"[-/>|,→]+", route_text) if p.strip()]

    compare_pin = st.checkbox("Also compare Pincode-to-Pincode distance", value=True, key="lc_pin_cmp")

    if st.button("Calculate Live Road KM", type="primary", key="lc_btn"):
        if len(stops_input) < 2:
            st.warning("Kam se kam 2 locations daalo.")
            return
        resolved, pin_resolved = [], []
        with st.spinner("Fetching coordinates & road distance..."):
            for raw_stop in stops_input:
                up = raw_stop.upper().strip()
                info = office_map.get(up)
                lat, lng, label, pin = None, None, raw_stop, ""
                if info and info["lat"] is not None and info["lng"] is not None:
                    lat, lng = info["lat"], info["lng"]
                    label = f"{up} ({info['city']})" if info.get("city") else up
                    pin = str(info.get("pincode", "")).strip()
                elif up in DEFAULT_BRANCH_PLACES:
                    place = DEFAULT_BRANCH_PLACES[up]
                    lat, lng = geocode_place_query(place, provider=provider, google_api_key=google_api_key)
                    label = f"{up} ({place})"
                else:
                    lat, lng = geocode_place_query(raw_stop, provider=provider, google_api_key=google_api_key)
                resolved.append((raw_stop, label, lat, lng, pin))
                if compare_pin and pin and len(pin) == 6 and pin.isdigit():
                    plat, plng = geocode_place_query(f"{pin}, India", provider=provider, google_api_key=google_api_key)
                    pin_resolved.append((pin, plat, plng))
                else:
                    pin_resolved.append((pin, lat, lng))

            legs, tot_km, tot_pin_km = [], 0.0, 0.0
            for i in range(len(resolved) - 1):
                r1, l1, lat1, lng1, _ = resolved[i]
                r2, l2, lat2, lng2, _ = resolved[i + 1]
                if lat1 is None or lat2 is None:
                    legs.append({"From": l1, "To": l2, "Road_KM": 0.0, "Pincode_KM": 0.0, "Diff_KM": 0.0, "Source": "Not Found"})
                    continue
                _, _, km, src = _fetch_leg_km(r1, r2, (lat1, lng1), (lat2, lng2), provider=provider, google_api_key=google_api_key)
                tot_km += km
                pin_km = 0.0
                if compare_pin and pin_resolved[i][1] is not None and pin_resolved[i + 1][1] is not None:
                    _, _, pin_km, _ = _fetch_leg_km(f"P_{r1}", f"P_{r2}", (pin_resolved[i][1], pin_resolved[i][2]), (pin_resolved[i + 1][1], pin_resolved[i + 1][2]), provider=provider, google_api_key=google_api_key)
                    tot_pin_km += pin_km
                legs.append({"From": l1, "To": l2, "Road_KM": km, "Pincode_KM": pin_km if compare_pin else None, "Diff_KM": round(km - pin_km, 2) if (compare_pin and pin_km > 0) else 0.0, "Source": src})

        m1, m2, m3 = st.columns(3)
        m1.metric("Total Road Distance", f"{tot_km:,.2f} km")
        if compare_pin and tot_pin_km > 0:
            m2.metric("Pincode-to-Pincode KM", f"{tot_pin_km:,.2f} km")
            m3.metric("Difference (Hub vs Pincode)", f"{tot_km - tot_pin_km:+.2f} km")
        st.dataframe(pd.DataFrame(legs), use_container_width=True, hide_index=True)


# =========================================================
# 6. MAIN APP
# =========================================================
def main():
    st.markdown(
        """
        <style>
        div[data-testid="stMetric"] {
            background-color: rgba(31, 78, 120, 0.08);
            border: 1px solid rgba(31, 78, 120, 0.22);
            border-radius: 10px;
            padding: 10px 14px;
        }
        div[data-testid="stMetricLabel"] { font-size: 0.85rem; font-weight: 600; }
        div[data-testid="stMetricValue"] { font-size: 1.35rem; font-weight: 700; }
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

        st.divider()
        st.header("2. Settings")
        routing_mode = st.radio("Map Distance Source", ["Free OSRM (Fast, No Key)", "Google Maps API"])
        provider = "google" if "Google" in routing_mode else "osrm"
        google_key = st.text_input("Google Maps API Key", type="password") if provider == "google" else ""

        monthly_divisor = st.number_input("Fixed Per Month Divisor", min_value=1, max_value=31, value=26)
        cpk_limit = st.number_input("Red Mark: Cost/KG Above (₹)", min_value=1.0, value=5.0, step=0.5)
        util_limit = st.number_input("Red Mark: Util Below (%)", min_value=10.0, max_value=100.0, value=60.0, step=5.0)
        low_km_limit = st.number_input("Low Running Alert Below (KM/Day)", min_value=10, max_value=200, value=50, step=10)
        show_extra_cols = st.checkbox("Show Extra Reference Columns", value=False)

    if office_file is not None:
        office_map, office_audit_df = load_office_master_cached(office_file.getvalue(), None)
    elif default_office:
        office_map, office_audit_df = load_office_master_cached(None, default_office)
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

    st.sidebar.success(f"Offices: {len(office_map)} | RO-Branch Master: {len(branch_map)} (BHORO -> WEST)")

    if not data_files:
        st.info("Sidebar se **ContractVehicle_DetailReport** aur **MCD Data** (Excel/CSV/ZIP) upload karo.")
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
    data_sig = (tuple((n, len(b)) for n, b in contract_payloads), len(mcd_lookup_df), provider, col_map["ref"], col_map["route"])
    force_recalc = st.sidebar.button("Recalculate Road KMs")

    if force_recalc or st.session_state.get("data_sig") != data_sig or "trips_df" not in st.session_state:
        with st.spinner("Matching RefNumber -> MasterCDNo & Starting Origin -> RO/Zone..."):
            enriched_df, matched_cnt, mcd_total = enrich_with_mcd_lookup(raw_df, col_map, mcd_lookup_df)
            if enriched_df.empty:
                st.warning("Selected 5 Feeder Types ke liye koi rows nahi mili.")
                st.stop()
            unique_routes = [r for r in enriched_df["Route_Str"].dropna().unique().tolist() if str(r).strip() != ""]

        pbar = st.progress(0.0, text=f"Calculating road KMs for {len(unique_routes):,} unique routes...")
        route_km_map, route_mapped_map, route_audit_df, updated_cache = compute_unique_route_distances(
            unique_routes, office_map, provider=provider, google_api_key=google_key,
            external_cache=ext_cache, progress_cb=lambda p: pbar.progress(p, text=f"Calculating road KMs... {int(p * 100)}%"),
        )
        pbar.empty()

        trips_df = attach_route_kms(enriched_df, office_map, branch_map, ro_zone_map, route_km_map, route_mapped_map)
        st.session_state["trips_df"] = trips_df
        st.session_state["route_audit_df"] = route_audit_df
        st.session_state["updated_cache"] = updated_cache
        st.session_state["mcd_match_info"] = (matched_cnt, mcd_total)
        st.session_state["data_sig"] = data_sig

    trips_df = st.session_state["trips_df"]
    route_audit_df = st.session_state["route_audit_df"]
    updated_cache = st.session_state["updated_cache"]
    matched_cnt, mcd_total = st.session_state.get("mcd_match_info", (0, 0))

    if mcd_total > 0 and not mcd_lookup_df.empty:
        st.caption(f"RefNumber -> MasterCDNo Match: **{matched_cnt:,}** rows matched (MCD rows: {mcd_total:,})")

    # Dynamic Top Filter Bar (version-safe container)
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
    contract_filter = st.multiselect("Contract Type (Blank = All)", options=sorted(trips_df["Contract_Type"].dropna().unique().tolist()))
    st.divider()

    sheets_dict, all_veh_df, day_df, cat_summary_df, zone_df, ro_df, month_df, filtered_trips = build_feeder_report(
        trips_df=trips_df, monthly_divisor=monthly_divisor, months_filter=selected_months or None,
        zone_filter=zone_filter or None, ro_filter=ro_filter or None, contract_filter=contract_filter or None,
        low_km_limit=low_km_limit, cpk_limit=cpk_limit,
    )

    if search_veh and not all_veh_df.empty:
        all_veh_df = all_veh_df[all_veh_df["Vehicle_No"].str.contains(search_veh, na=False)]
        sheets_dict = {k: v[v["Vehicle_No"].str.contains(search_veh, na=False)].reset_index(drop=True) for k, v in sheets_dict.items()}
        sheets_dict = {k: v for k, v in sheets_dict.items() if not v.empty}

    if all_veh_df.empty:
        st.warning("Selected Month / Zone / RO filter mein koi data nahi mila.")
        st.stop()

    alerts_mask = (
        ((all_veh_df["Avg_KM_Per_Day"] > 0) & (all_veh_df["Avg_KM_Per_Day"] < low_km_limit))
        | (all_veh_df["Cost_Per_KG"] > cpk_limit)
        | ((all_veh_df["Utilization_%"] > 0) & (all_veh_df["Utilization_%"] < util_limit))
    )
    alerts_df = all_veh_df[alerts_mask].copy().reset_index(drop=True)
    if not alerts_df.empty:
        def _flag_reason(r):
            rs = []
            if 0 < r["Avg_KM_Per_Day"] < low_km_limit:
                rs.append(f"Low Run (<{low_km_limit} km/d)")
            if r["Cost_Per_KG"] > cpk_limit:
                rs.append(f"High Cost/KG (>{cpk_limit})")
            if 0 < r["Utilization_%"] < util_limit:
                rs.append(f"Low Util (<{util_limit}%)")
            return " | ".join(rs)
        alerts_df["Alert_Reason"] = alerts_df.apply(_flag_reason, axis=1)
        a_front = [
            "Vehicle_No", "Zone", "Origin_RO", "Origin_Branch", "Category", "Alert_Reason",
            "Contract_Type", "Working_Days", "Total_Trips", "Unique_Routes_Count",
            "Total_KMs", "Avg_KM_Per_Day", "Total_Cost", "Cost_Per_KM", "Cost_Per_KG", "Utilization_%",
        ]
        a_front = [c for c in a_front if c in alerts_df.columns]
        alerts_df = alerts_df[a_front + [c for c in alerts_df.columns if c not in a_front]]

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

    # Downloads
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    period_tag = "_".join(selected_months) if selected_months and len(selected_months) <= 2 else f"{len(selected_months)}Months"
    d1, d2, d3 = st.columns([1.3, 1.3, 1])
    d1.download_button(
        f"Download Complete Excel ({period_tag})",
        data=export_complete_excel(
            sheets_dict, all_veh_df, cat_summary_df, zone_df, ro_df, month_df,
            alerts_df, route_audit_df, office_audit_df, filtered_trips, cpk_limit, util_limit
        ),
        file_name=f"Feeder_Complete_Report_{period_tag}_{ts}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )
    d2.download_button(
        "Download Only MCD + Rest Vehicles Pack (.xlsx)",
        data=export_only_mcd_pack_excel(sheets_dict, all_veh_df, filtered_trips, cpk_limit, util_limit),
        file_name=f"Only_MCD_and_Rest_Vehicles_{period_tag}_{ts}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    d3.download_button(
        "Download Route KM Cache (.json)",
        data=json.dumps(updated_cache, indent=2),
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
        st.dataframe(add_top_grand_total_row(cat_summary_df, "GRAND TOTAL"), use_container_width=True, hide_index=True)
        c_l, c_r = st.columns(2)
        with c_l:
            st.subheader("2. Zone-wise Summary")
            st.dataframe(add_top_grand_total_row(zone_df, "GRAND TOTAL"), use_container_width=True, hide_index=True, height=250)
            st.subheader("3. RO-wise Summary")
            st.dataframe(add_top_grand_total_row(ro_df, "GRAND TOTAL"), use_container_width=True, hide_index=True, height=320)
        with c_r:
            st.subheader("4. Month-wise Trend")
            st.dataframe(add_top_grand_total_row(month_df, "GRAND TOTAL"), use_container_width=True, hide_index=True, height=220)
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
                event = st.dataframe(
                    display_df, use_container_width=True, height=460, hide_index=True,
                    on_select="rerun", selection_mode="single-row", key=f"tbl_{name}",
                )
                selected_rows = event.selection.rows if event and hasattr(event, "selection") else []
                if selected_rows and selected_rows[0] > 0 and (selected_rows[0] - 1) < len(view_sdf):
                    selected_veh = view_sdf.iloc[selected_rows[0] - 1]["Vehicle_No"]
            except TypeError:
                st.dataframe(display_df, use_container_width=True, height=460, hide_index=True)

            pick_options = ["(Select Vehicle to Open Unique Routes)"] + view_sdf["Vehicle_No"].tolist()
            default_idx = pick_options.index(selected_veh) if selected_veh in pick_options else 0
            picked = st.selectbox("Open Vehicle Unique Routes", pick_options, index=default_idx, key=f"pick_{name}")
            if picked != "(Select Vehicle to Open Unique Routes)":
                veh_row = view_sdf[view_sdf["Vehicle_No"] == picked].iloc[0]
                render_vehicle_drilldown(picked, veh_row, day_df, filtered_trips)

    with tabs[-4]:
        render_live_distance_calculator(office_map, provider=provider, google_api_key=google_key)

    with tabs[-3]:
        st.subheader(f"Vehicles Needing Review ({len(alerts_df):,})")
        if alerts_df.empty:
            st.success("No alert vehicles under current thresholds.")
        else:
            st.dataframe(add_top_grand_total_row(filter_display_columns(alerts_df, show_extra=show_extra_cols, keep_category=True), "ALERT TOTAL"), use_container_width=True, hide_index=True, height=480)

    with tabs[-2]:
        st.dataframe(route_audit_df, use_container_width=True, hide_index=True, height=480)
    with tabs[-1]:
        st.dataframe(office_audit_df, use_container_width=True, hide_index=True, height=480)


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        st.error(f"App Error: {type(exc).__name__}: {exc}")
        st.exception(exc)
