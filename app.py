import io
import os
import re
import json
import time
import math
import zipfile
from datetime import datetime
from concurrent.futures import ThreadPoolExecutor, as_completed

import duckdb
import numpy as np
import pandas as pd
import requests
import streamlit as st

st.set_page_config(page_title="Feeder Vehicle KM & Cost Report", layout="wide")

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

# Fallback RO -> Zone mapping if MCD_FromZone is missing for non-MCD trips
RO_TO_ZONE_FALLBACK = {
    "AMDRO": "WEST",
    "BBSRO": "EAST",
    "BHORO": "WEST",
    "BLRRO": "SOUTH",
    "CCURO": "EAST",
    "CHIRO": "SOUTH",
    "COKRO": "SOUTH",
    "DELRO": "NORTH",
    "GAURO": "EAST",
    "HPJRO": "NORTH",
    "HRYRO": "NORTH",
    "HYDRO": "SOUTH",
    "JPRRO": "NORTH",
    "LKORO": "NORTH",
    "MAHRO": "WEST",
    "MUMRO": "WEST",
    "NGPRO": "WEST",
    "PATRO": "EAST",
    "UPWRO": "NORTH",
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
    "BLRH": "BENGALURU", "BLRHBR": "HBR LAYOUT", "BLRNK": "NORTH KARNATAKA & OUT STATION VIRTUAL", "BLRPYH": "PEENYA",
    "BLRSH": "MAKALI SURFACE", "BLRYNK": "YELAHANKA VIRTUAL", "BLSPH": "BILASPUR -HP", "BLSRB": "BALESHWAR",
    "BLYH": "BAREILLY", "BMLH": "BAMNOLI", "BMTH": "BARAMATI", "BNSHH": "BANSWARA",
    "BOKH": "BOKARO", "BRGH": "BAGRU", "BRMSF1": "BAHARAMPORE (WB", "BSTSF": "BASTI",
    "BTDH": "BHATINDA", "BVNRH": "BHAVNAGAR", "BWDH": "BHIWADI", "BWNB": "BURDWAN",
    "BWNDH": "BHIWANDI", "BWNDLH": "BHIWANDI LOGISTIC", "CCUD": "DALHOUSI", "CCUDUNH": "DUNLOP",
    "CCUGAH": "GARIA", "CCUH": "KOLKATA", "CCUHZH": "HAZRA", "CCUSH": "SALT LAKE",
    "CCUTLH": "TARATALA", "CGSRSF": "CHANGSARI", "CHIAMB": "AMBATTUR", "CHIGUIV": "GUINDY VIRTUAL",
    "CHIH": "CHENNAI", "CHIKH": "KILPAUK", "CHIPAR": "PARRYS", "CHIPRG": "PERUNGUDI",
    "CHITHA": "TAMBARAM", "CHITL": "THOUSAND LIGHTS", "CJBCB": "COIMBATORE CITY", "CJBH": "COIMBATORE",
    "CLTH": "CALICUT", "COKAP": "COCHIN AIRPORT", "COKH": "COCHIN", "COKH1": "Kochi, Kerala",
    "COKSF1": "CHERTHALA", "CPNH": "CHIPLUN", "CTKH": "CUTTACK", "DDNS": "DEHRADUN",
    "DDNSQH": "SELAQUI", "DELAP": "DELHI NORTH", "DELAPH": "DELHI AIRPORT", "DELCK": "Chandni Chowk, Delhi",
    "DELCPH": "CONNAUGHT PLACE", "DELDGP": "DURGAPURI", "DELGB": "Ghaziabad, Uttar Pradesh", "DELGTK": "AZADPUR",
    "DELHO": "DELHI HEAD", "DELJPH": "JANAKPURI", "DELJWNH": "JHANDEWALAN", "DELKAM": "KAMLA NAGAR",
    "DELNJH": "NAJAFGARH", "DELNRNB": "NARAINA", "DELOKH": "SOUTH DELHI", "DELPG": "PAHARGANJ",
    "DELPV": "PASCHIM VIHAR", "DELRITH": "ROHINI", "DELSDH": "SANTH NAGAR", "DELSVN": "SAVITRI NAGAR",
    "DELTYH": "TRANS YAMUNA", "DELVKH": "VASANT KUNJ", "DGLH": "DINDIGUL", "DGPS": "DURGAPUR",
    "DHULE": "DHULE", "DNBH": "DHANBAD", "DVEH": "DAVANGERE", "ECILSF": "ECIL",
    "ERDH": "ERODE", "FBDH": "FARIDABAD", "FIZSF": "FIROZABAD", "FZBH": "FAIZABAD",
    "GAH": "GAYA", "GAUH": "GUWAHATI", "GCBLB": "GACHIBOWLI", "GDMH": "GANDHIDHAM",
    "GGNH": "GURUGRAM", "GGNRCH": "RAJIV CHOWK (GURGAON", "GKPB": "GORAKHPUR", "GNDSF": "GONDA",
    "GNRH": "GANDHINAGAR", "GNTRS": "GUNTUR", "GOAH": "GOA", "GOAMAR": "MARGAON",
    "GWLH": "GWALIOR", "GZBH": "GHAZIABAD", "HALDH": "HALDWANI", "HBLH": "HUBBALLI",
    "HGLDNH": "DANKUNI", "HGLH": "SHEERAMPUR (HOOGLY", "HLDH": "HALDIA", "HMPS": "HAMIRPUR (HP",
    "HNJHV": "Hinjewadi, Pune, Maharashtra", "HOSURH": "HOSUR", "HOWDG": "DHULAGARH", "HOWH": "HOWRAH",
    "HRDH": "HARIDWAR", "HSNH": "HASSAN", "HSRH": "HISSAR", "HYDB": "BASHEERBAGH",
    "HYDBPH": "BEGUMPET", "HYDH": "HYDERABAD", "HYDHD": "UPPAL", "HYDHV": "HYDERABAD - TELANGANA VIRTUAL",
    "HYDM": "MIYAPUR", "HYDP": "PANJAGUTTA", "HYDS": "SANATHNAGAR", "HZBH": "HAZARIBAGH",
    "HZPH": "HAJIPUR", "INDH": "INDORE", "IXCH": "CHANDIGARH", "IXD1": "PRAYAGRAJ",
    "IXJH": "JAMMU", "IXMH": "MADURAI", "IXUH": "CHHATRAPATI SAMBHAJINAGAR", "IXUWAL": "WALUJ",
    "JALGH": "JALGAON", "JALNAH": "JALNA", "JBLH": "JABALPUR", "JDPH": "JODHPUR",
    "JHSH": "JHANSI", "JJPRH": "JAJPUR", "JLRH": "JALANDHAR", "JNDSF1": "JIND",
    "JNRH": "JAMNAGAR", "JPRBPH": "GOPALPURA", "JPRH": "JAIPUR", "JPRHV": "Jaipur, Rajasthan",
    "JSRH": "JAMSHEDPUR", "KARADH": "KARAD", "KASH": "KASHIPUR", "KBMH": "KUMBAKONAM",
    "KGPRH": "KHARAGPUR", "KHDH": "KANHANGAD", "KHPH": "KHOPOLI", "KHSH": "KHED SHIVAPUR",
    "KLCHRH": "KOLENCHERY", "KLKH": "KALKA", "KLMH": "KOLLAM", "KLPH": "KOLHAPUR",
    "KLPTAH": "KALPETTA", "KNDLH": "KHANDALA", "KNDRSF": "KONDAPUR", "KNLH": "KARNAL",
    "KNP1": "KANPUR", "KNPKNB": "KANPUR KOYLA NAGAR", "KNPLYH": "KARUNAGAPPALLY", "KNRH": "KANNUR",
    "KOTH": "KOTA", "KOTTH": "KOTTAYAM", "KRMNB": "KARIMNAGAR", "KRNB": "KRISHNAGAR",
    "KRNLB": "KURNOOL", "KSDH": "KASARGOD", "KTKLH": "KOTTAKKAL", "KTKRAH": "KOTTARAKKARA",
    "KTMGM": "KOTHAMANGALAM", "KTPNAH": "KATTAPPANA", "KYKLMH": "KAYAMKULAM", "LDHH": "LUDHIANA",
    "LKOCB": "LUCKNOW CHOWK", "LKOH": "LUCKNOW", "LKOTP1": "LUCKNOW T.P.NAGAR", "LKOTPVB": "Transport Nagar, Lucknow, Uttar Pradesh",
    "LLGNB": "LALUNGAON", "LTRH": "LATUR", "MBDH": "MORADABAD", "MCDH": "MECHADA",
    "MDCLB": "MEDCHAL", "MHLH": "SAHIBZADA AJIT SINGH NAGAR", "MLDS": "MALDA", "MLRH": "MANGALURU",
    "MNSRH": "MANESAR", "MRTAS": "AMAR SHRI-MEERUT CASH COUNTER", "MRTH": "MEERUT", "MSNH": "MEHSANA",
    "MTHB": "MATHURA", "MTHRH": "MOTIHARI", "MUMANDH": "ANDHERI WEST", "MUMBSH": "BOISAR",
    "MUMCHE": "CHEMBUR", "MUMDAH": "DAHISAR", "MUMFORT": "FORT", "MUMGE": "GOREGAON (EAST",
    "MUMGTK": "GHATKOPER", "MUMH": "MUMBAI", "MUMLWP": "LOWER PAREL", "MUMMIDC": "ANDHERI EAST (MIDC",
    "MUMMLD": "MALAD WEST", "MUMSPD": "SANPADA", "MUMTCS": "TCS", "MVTPAH": "MUVATTUPUZHA",
    "MVTSF": "KOOTHATTUKULAM", "MYSH": "MYSURU", "MZNH": "MUZAFFAR NAGAR", "MZPH": "MUZAFFARPUR",
    "NDAGR": "GREATER NOIDA", "NDAH": "NOIDA", "NDAPH2": "NOIDA PHASE 2", "NDDH": "NANDED",
    "NGPH": "NAGPUR", "NGPLAVA": "NAGPUR LAVA", "NGPSAD": "SADAR", "NGPWDI": "WADI",
    "NGRCH": "NAGARCOIL", "NSKH": "NASIK", "PALISF": "PALI", "PATBCH": "BISCOMAN COLONY",
    "PATCH": "PATNA CENTRAL", "PATH": "PATNA", "PATKBO": "KANKARBAGH", "PATKP": "KHAJPURA",
    "PATROB": "PATNA REGIONAL", "PATVB": "Patna, Bihar", "PDYH": "PONDICHERRY", "PHGH": "PHAGWARA",
    "PKDH": "PALAKKAD", "PKLH": "PANCHKULA", "PNPH": "PANIPAT", "PNQ72": "MARUNJI",
    "PNQBH": "BHOSARI", "PNQCH": "CHAKAN", "PNQFG": "FURSUNGI", "PNQH": "PUNE",
    "PNQHWH": "HINJEWADI", "PNQJH": "JEJURI", "PNQKK": "KURKUMBH", "PNQLH": "LONAVLA",
    "PNQMCR": "MANCHAR", "PNQNH": "NAGAR ROAD", "PNQP41": "FATIMANGER", "PNQP42": "SHIVAJINAGER",
    "PNQP57": "BANER", "PNQPB": "PIMPRI", "PNQRJNH": "RANJANGAON", "PNQSH": "SWARGET",
    "PNQWH": "WAGHOLI", "PNVLH": "PANVEL", "PRBNH": "PARBHANI", "PRDSSF": "PARADISE",
    "PRNA": "PURNEA", "PRRH": "PORUR", "PTAH": "PATHANAMTHITTA", "PTMB": "PITHAMPUR",
    "PTQH": "PATHANKOT", "PWNH": "PARWANOO", "PYNRH": "PAYYANNUR", "RAIH": "ATAL NAGAR",
    "RBL1": "RAIBAREILLY", "RJPH": "RAJPURA", "RKLS": "ROURKELA", "RKSH": "RISHIKESH",
    "RKTH": "RAJKOT", "RNC1": "RANCHI", "RRKH": "ROORKEE", "RTQH": "ROHTAK",
    "RUDH": "RUDRAPUR", "RWRH": "REWARI", "RYGH": "RAYAGADA", "SBDH": "SAHIBABAD",
    "SGLH": "SANGLI", "SGNSF": "SRIGANGANAGAR", "SHIRH": "Shirwal, Maharashtra", "SHNRH": "SHORNUR",
    "SIKRH": "SIKAR", "SILSF": "SILVASSA", "SJPB": "SHAHJAHANPUR", "SKPB": "SHAIKHPURA",
    "SLGH": "SILIGURI", "SLMH": "SALEM", "SLPSF": "SULTANPUR", "SMLH": "SHIMLA",
    "SMPHB": "SAMASTIPUR", "SNP2": "KUNDLI", "SNPH": "SONIPAT", "SNTPH": "SHANTIPUR",
    "SODH": "SODEPUR", "SOLH": "SOLAPUR", "SREH": "SAHARANPUR", "SRPH": "SRIPERUMBUDUR",
    "SRTH": "SURAT", "SSBD": "SHAMSHABAD AIRPORT", "STMH": "SITAMARHI", "STRAH": "SATARA",
    "SXRS": "SRINAGAR", "SXRSH": "SRINAGAR", "TDPAH": "THODUPUZHA", "TDPCH": "CHERUTHONY",
    "THRH": "THRISSUR", "TLYH": "THALASSERY", "TNQH": "THANE", "TNQKLY": "KALYAN",
    "TRPH1": "TIRUPUR", "TRVH": "TRIVANDRUM", "TRYH": "TRICHY", "TVLAH": "THIRUVALLA",
    "TVLH": "TIRUNELVELI", "UDPH": "UDAIPUR", "UDPIH": "UDUPI -MANIPAL", "VASAIH": "VASAI",
    "VASAOH": "VASAI AREA", "VJAGN": "VIJAYWADA GANDHINAGAR", "VJAH": "VIJAYAWADA", "VLRS": "VELLORE",
    "VNS1": "VARANASI", "VNSTPT": "VARANASI TPT", "VPIH": "VAPI", "VPMH": "VILLUPURAM",
    "VTZH": "VISAKHAPATNAM", "WALISP": "ISLAMPUR-WALWA", "WRGH": "WARANGAL", "WRGLSF": "Warangal, Telangana",
    "YNRH": "YAMUNA NAGAR", "YVMSF": "YAVATMAL", "ZKPH": "ZIRAKPUR", "ZRASF": "ZAIRA",
}


@st.cache_data(show_spinner=False)
def load_ro_branch_master_cached(file_bytes=None, file_path=None):
    """
    Loads Ro & Branch list (.xlsx/.csv) or falls back to built-in 365-branch master.
    Drops GRAND TOTAL row and strictly forces BHORO + all its branches to WEST.
    """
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
                    # Strict override: BHORO and all its branches ALWAYS in WEST
                    if ro == "BHORO" or br in BHORO_BRANCHES:
                        ro = "BHORO"
                        z = "WEST"
                    branch_map[br] = (ro, z)
                    ro_zone_map[ro] = z
        except Exception:
            pass

    # Final hard guarantee for BHORO -> WEST
    ro_zone_map["BHORO"] = "WEST"
    for br in list(branch_map.keys()):
        if branch_map[br][0] == "BHORO" or br in BHORO_BRANCHES:
            branch_map[br] = ("BHORO", "WEST")

    return branch_map, ro_zone_map



# =========================================================
# 1. ZIP / EXCEL / CSV UNIVERSAL EXTRACTOR
# =========================================================
def unpack_uploaded_files(uploaded_files):
    """Accepts .zip, .xlsx, .xls, .csv and returns tuple of (filename, bytes)."""
    payloads = []
    for f in uploaded_files:
        fname = f.name
        fbytes = f.getvalue()
        if fname.lower().endswith(".zip"):
            with zipfile.ZipFile(io.BytesIO(fbytes)) as zf:
                for info in zf.infolist():
                    if info.is_dir():
                        continue
                    inner_name = os.path.basename(info.filename)
                    if (
                        not inner_name
                        or inner_name.startswith(".")
                        or inner_name.startswith("~$")
                        or "__MACOSX" in info.filename
                    ):
                        continue
                    if inner_name.lower().endswith((".xlsx", ".xls", ".csv")):
                        payloads.append((inner_name, zf.read(info.filename)))
        elif fname.lower().endswith((".xlsx", ".xls", ".csv")):
            payloads.append((fname, fbytes))
    return tuple(payloads)


def _find_col(columns, candidates):
    norm_map = {re.sub(r"[^a-z0-9]", "", str(c).lower()): c for c in columns}
    for cand in candidates:
        key = re.sub(r"[^a-z0-9]", "", cand.lower())
        if key in norm_map:
            return norm_map[key]
    return None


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
    """
    Fast reader for 4-month MCD files (Excel/CSV/ZIP).
    Deduplicates strictly on MasterCDNo and extracts Route, RouteCode, Zone, RO, Branch.
    """
    wanted_norm = {
        "mastercdno", "routecode", "route",
        "mcdfromzone", "mcdfromro", "mcdfrombranch", "lhtype"
    }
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
    # Unique MasterCDNo lookup
    out = out.drop_duplicates(subset=["MasterCDNo_Key"], keep="first").reset_index(drop=True)
    return out


# =========================================================
# 2. OFFICE MASTER & ROAD DISTANCE ENGINE (OSRM + GOOGLE)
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
    match = re.match(
        r"""^\s*(\d+(?:\.\d+)?)\s*[°d]\s*(\d+(?:\.\d+)?)?\s*['’m]?\s*(\d+(?:\.\d+)?)?\s*["”s]?\s*([NSEW])?\s*$""",
        s,
        re.IGNORECASE,
    )
    if not match:
        return None
    deg = float(match.group(1))
    mins = float(match.group(2) or 0)
    secs = float(match.group(3) or 0)
    hemi = (match.group(4) or "").upper()
    dec = deg + mins / 60.0 + secs / 3600.0
    if hemi in {"S", "W"}:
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
            audit_rows.append(
                {
                    "OfficeCode": code,
                    "OPSROCode": ro_code,
                    "City": office_map[code]["city"],
                    "Pincode": office_map[code]["pincode"],
                    "Lat": raw_lat,
                    "Lng": raw_lng,
                    "Status": status,
                }
            )

    return office_map, pd.DataFrame(audit_rows)


def geocode_place_query(query, provider="osrm", google_api_key=""):
    """Geocodes any free-text City / Pincode / Hub name in India."""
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
    """
    Resolves missing coords for BOTH:
    1) Offices in OfficeMaster with blank Lat/Lng (uses Pincode -> City+State)
    2) Branch codes missing from OfficeMaster (uses DEFAULT_BRANCH_PLACES like AGRH -> Agra, BTDH -> Bhatinda)
    """
    geo_cache = load_json_cache(GEO_CACHE_FILE)
    updated = False

    for code in sorted(set(codes_needed)):
        info = office_map.get(code)
        if info and info["lat"] is not None and info["lng"] is not None:
            continue

        # Check geo cache first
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

        # Build prioritized search queries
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
            place = DEFAULT_BRANCH_PLACES[code]
            queries.append(f"{place}, India")

        lat, lng = None, None
        for q in queries:
            lat, lng = geocode_place_query(q, provider=provider, google_api_key=google_api_key)
            if _is_valid_india_coord(lat, lng):
                break
            if provider != "google":
                time.sleep(0.2)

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
                params={
                    "origin": f"{lat1},{lng1}",
                    "destination": f"{lat2},{lng2}",
                    "mode": "driving",
                    "key": google_api_key,
                },
                timeout=4,
            ).json()
            if r.get("status") == "OK":
                meters = r["routes"][0]["legs"][0]["distance"]["value"]
                return a, b, round(meters / 1000.0, 2), "Google Maps"
        except Exception:
            pass

    if provider in {"osrm", "google"}:
        try:
            url = f"http://router.project-osrm.org/route/v1/driving/{lng1},{lat1};{lng2},{lat2}?overview=false"
            r = requests.get(url, timeout=4).json()
            if r.get("code") == "Ok" and r.get("routes"):
                meters = r["routes"][0]["distance"]
                return a, b, round(meters / 1000.0, 2), "OSRM"
        except Exception:
            pass

    return a, b, _haversine_road_est(lat1, lng1, lat2, lng2), "Est (x1.25)"


def compute_unique_route_distances(
    unique_routes,
    office_map,
    provider="osrm",
    google_api_key="",
    external_cache=None,
    progress_cb=None,
):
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
        office_map = geocode_missing_offices(
            office_map, missing_coords_stops, provider=provider, google_api_key=google_api_key
        )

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
                    legs_to_fetch[pair_key] = (
                        a,
                        b,
                        (info_a["lat"], info_a["lng"]),
                        (info_b["lat"], info_b["lng"]),
                    )

    cache_dirty = False
    total_legs = len(legs_to_fetch)
    if total_legs > 0:
        max_workers = 8 if provider == "google" else 5
        done_count = 0
        with ThreadPoolExecutor(max_workers=max_workers) as ex:
            futures = [
                ex.submit(_fetch_leg_km, a, b, c1, c2, provider, google_api_key)
                for (a, b, c1, c2) in legs_to_fetch.values()
            ]
            for fut in as_completed(futures):
                a, b, km, src = fut.result()
                cache[f"{a}__{b}"] = {"km": km, "source": src}
                cache_dirty = True
                done_count += 1
                if progress_cb and (done_count % 5 == 0 or done_count == total_legs):
                    progress_cb(done_count / total_legs)

    if cache_dirty:
        save_json_cache(CACHE_FILE, cache)

    route_km = {}
    route_mapped = {}
    audit_rows = []

    for route, stops in parsed_routes.items():
        if len(stops) < 2:
            route_km[route] = 0.0
            route_mapped[route] = False
            audit_rows.append(
                {"Route": route, "Stops": len(stops), "Total_KM": 0.0, "Status": "Single/Blank Stop", "Source": "", "Missing_Codes": ""}
            )
            continue

        total_km = 0.0
        missing = []
        sources = set()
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
        route_km[route] = round(total_km, 2)
        route_mapped[route] = is_ok
        audit_rows.append(
            {
                "Route": route,
                "Stops": len(stops),
                "Total_KM": round(total_km, 2),
                "Status": "OK" if is_ok else "Missing Coords",
                "Source": ", ".join(sorted(sources)),
                "Missing_Codes": ", ".join(sorted(set(missing))),
            }
        )

    return route_km, route_mapped, pd.DataFrame(audit_rows), cache


# =========================================================
# 3. SCHEMA & DUCKDB FEEDER ENGINE (WITH REF -> MASTERCDNO)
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
        "ref": _find_col(cols, ["RefNumber", "Ref Number", "Ref", "Ref No", "RefNo", "Reference", "ReferenceNo", "Reference No", "MasterCDNo", "MCDNo", "MCD No", "Document No", "Doc No", "TripRef", "Trip Ref", "CDNo"]),
        "contract_type": _find_col(cols, ["Contract Type", "ContractType", "ContractTypeDesc", "Billing Type", "Rate Type"]),
        "cost": _find_col(cols, ["ContractCost", "Contract Cost", "Cost", "Vehicle Cost", "VehicleCost", "tripcost", "Trip Cost", "TripCost", "Amount", "Total Amount", "TotalAmount", "Freight", "Total Cost", "TotalCost", "Rate", "Fixed Cost", "FixedCost", "Hire Cost", "HireCost", "Net Amount", "NetAmount", "Bill Amount", "BillAmount", "Charges", "Total Charges", "Contract Amount", "ContractAmount", "Monthly Cost", "MonthlyCost"]),
        "route": _find_col(cols, ["Route", "Route Name"]),
        "routecode": _find_col(cols, ["RouteCode", "Route Code"]),
        "origin": _find_col(cols, ["Origin", "Origin Branch", "From Branch", "Origin Code", "MCD_FromBranch"]),
        "destination": _find_col(cols, ["Destination", "Dest Branch", "To Branch", "Destination Code", "MCD_ToBranch"]),
        "capacity": _find_col(cols, ["Capacity", "Vehcap", "Vehicle Capacity", "VehicleCapacity", "Cap (Kg)", "Capacity Kg"]),
        "weight": _find_col(cols, ["Carried Weight", "Actual Weight", "Weight", "Total Weight", "Load Weight", "Complete_Route_Wt"]),
        "vendor": _find_col(cols, ["Vendor Name", "VendorName", "Vendor", "Transporter", "Owner Name"]),
        "ro": _find_col(cols, ["Origin RO", "MCD_FromRO", "RO", "OPSROCode", "Region"]),
        "zone": _find_col(cols, ["Zone", "Origin Zone", "MCD_FromZone", "From Zone"]),
    }

    # Fuzzy fallback for Cost if still None
    if not detected["cost"]:
        for c in cols:
            cl = str(c).lower()
            if any(k in cl for k in ["cost", "rate", "amt", "amount", "freight", "charge", "hire", "rent", "bill"]):
                if pd.to_numeric(df[c].head(50), errors="coerce").notna().sum() > 0:
                    detected["cost"] = c
                    break

    # Smart value-based auto-detection for Ref (matches MasterCDNo!)
    if not detected["ref"] and mcd_lookup_df is not None and not mcd_lookup_df.empty:
        mcd_set = set(mcd_lookup_df["MasterCDNo_Key"].dropna().astype(str))
        best_col, best_hits = None, 0
        sample_df = df.head(3000)
        for c in cols:
            if c in {detected["date"], detected["vehicle"], detected["type"], detected["cost"], detected["vendor"]}:
                continue
            vals = set(sample_df[c].dropna().astype(str).str.strip().str.upper())
            hits = len(vals & mcd_set)
            if hits > best_hits:
                best_hits = hits
                best_col = c
        if best_col and best_hits >= 3:
            detected["ref"] = best_col

    return detected


def enrich_with_mcd_lookup(raw_df, col_map, mcd_lookup_df):
    """
    Filters to 5 Feeder Types and maps Ref -> MasterCDNo to pull Route, RouteCode, Zone, RO.
    Returns enriched DataFrame ready for route KM extraction.
    """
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
    df["Ref_Key"] = (
        sub[col_map["ref"]].astype(str).str.strip().str.upper()
        if col_map.get("ref")
        else ""
    )

    df["Contract_Type"] = (
        sub[col_map["contract_type"]].astype(str).str.strip().str.upper()
        if col_map.get("contract_type")
        else "UNKNOWN"
    )
    df["Raw_Cost"] = pd.to_numeric(sub[col_map["cost"]], errors="coerce").fillna(0.0)
    df["Capacity"] = pd.to_numeric(sub[col_map["capacity"]], errors="coerce").fillna(0.0) if col_map.get("capacity") else 0.0
    df["Carried_Weight"] = pd.to_numeric(sub[col_map["weight"]], errors="coerce").fillna(0.0) if col_map.get("weight") else 0.0
    df["Vendor_Name"] = sub[col_map["vendor"]].astype(str).str.strip() if col_map.get("vendor") else ""

    # Raw fallback Route / RouteCode / Origin / RO / Zone
    if col_map.get("route") and col_map["route"] in sub.columns:
        raw_route = sub[col_map["route"]].astype(str).str.strip().str.upper().replace({"NAN": "", "NONE": ""})
    elif col_map.get("origin") and col_map.get("destination"):
        o = sub[col_map["origin"]].astype(str).str.strip().str.upper().replace({"NAN": "", "NONE": ""})
        d = sub[col_map["destination"]].astype(str).str.strip().str.upper().replace({"NAN": "", "NONE": ""})
        raw_route = np.where((o != "") & (d != ""), o + "-" + d, "")
    else:
        raw_route = ""

    df["Raw_Route"] = raw_route
    df["Raw_RouteCode"] = (
        sub[col_map["routecode"]].astype(str).str.strip().str.upper().replace({"NAN": "", "NONE": ""})
        if col_map.get("routecode")
        else ""
    )
    df["Raw_Origin"] = (
        sub[col_map["origin"]].astype(str).str.strip().str.upper().replace({"NAN": "", "NONE": ""})
        if col_map.get("origin")
        else ""
    )
    df["Raw_RO"] = (
        sub[col_map["ro"]].astype(str).str.strip().str.upper().replace({"NAN": "", "NONE": ""})
        if col_map.get("ro")
        else ""
    )
    df["Raw_Zone"] = (
        sub[col_map["zone"]].astype(str).str.strip().str.upper().replace({"NAN": "", "NONE": ""})
        if col_map.get("zone")
        else ""
    )

    # Join with unique MasterCDNo lookup from 4-month MCD files
    matched_count = 0
    mcd_rows_total = int(df["Type_Clean"].isin(MCD_TYPES).sum())
    if mcd_lookup_df is not None and not mcd_lookup_df.empty and col_map.get("ref"):
        df = df.merge(
            mcd_lookup_df,
            how="left",
            left_on="Ref_Key",
            right_on="MasterCDNo_Key",
        )
        matched_count = int(df["MasterCDNo_Key"].notna().sum())
        df["Route_Str"] = np.where(df["MCD_Route"].fillna("").ne(""), df["MCD_Route"].fillna(""), df["Raw_Route"])
        df["Route_Code"] = np.where(df["MCD_RouteCode"].fillna("").ne(""), df["MCD_RouteCode"].fillna(""), df["Raw_RouteCode"])
        df["Origin_Branch"] = np.where(df["MCD_Branch"].fillna("").ne(""), df["MCD_Branch"].fillna(""), df["Raw_Origin"])
        df["Origin_RO"] = np.where(df["MCD_RO"].fillna("").ne(""), df["MCD_RO"].fillna(""), df["Raw_RO"])
        df["Zone"] = np.where(df["MCD_Zone"].fillna("").ne(""), df["MCD_Zone"].fillna(""), df["Raw_Zone"])
        df.drop(columns=["MasterCDNo_Key", "MCD_Route", "MCD_RouteCode", "MCD_Zone", "MCD_RO", "MCD_Branch"], inplace=True, errors="ignore")
    else:
        df["Route_Str"] = df["Raw_Route"]
        df["Route_Code"] = df["Raw_RouteCode"]
        df["Origin_Branch"] = df["Raw_Origin"]
        df["Origin_RO"] = df["Raw_RO"]
        df["Zone"] = df["Raw_Zone"]

    # Fill missing Origin_Branch from first stop of Route_Str
    first_stop = pd.Series(df["Route_Str"]).str.split(r"[-/>|,→]+").str[0].fillna("")
    df["Origin_Branch"] = np.where(df["Origin_Branch"].eq(""), first_stop, df["Origin_Branch"])

    return df, matched_count, mcd_rows_total


def attach_route_kms(df, office_map, branch_map, ro_zone_map, route_km_map, route_mapped_map):
    df = df.copy()
    # Always extract Starting Origin from Route_Str first if Origin_Branch is blank
    first_stop = df["Route_Str"].astype(str).str.split(r"[-/>|,→]+").str[0].str.strip().str.upper().replace({"NAN": "", "NONE": ""})
    df["Origin_Branch"] = np.where(df["Origin_Branch"].astype(str).str.strip().ne(""), df["Origin_Branch"].astype(str).str.strip().str.upper(), first_stop)

    # 1. Exact VLOOKUP: Starting Origin -> Ro & Branch Master (highest priority)
    bm_ro = df["Origin_Branch"].map(lambda x: branch_map.get(x, ("", ""))[0])
    bm_zone = df["Origin_Branch"].map(lambda x: branch_map.get(x, ("", ""))[1])

    # Fallback RO from OfficeMaster -> MCD -> Raw
    om_ro = df["Origin_Branch"].map(lambda x: office_map.get(x, {}).get("ro", ""))
    df["Origin_RO"] = np.where(bm_ro.ne(""), bm_ro, np.where(om_ro.ne(""), om_ro, df["Origin_RO"]))
    df["Origin_RO"] = np.where(df["Origin_RO"].eq(""), "UNMAPPED", df["Origin_RO"])

    # Zone from Ro & Branch Master VLOOKUP -> RO map -> MCD/Raw
    ro_z = df["Origin_RO"].map(lambda x: ro_zone_map.get(x, ""))
    df["Zone"] = np.where(bm_zone.ne(""), bm_zone, np.where(ro_z.ne(""), ro_z, df["Zone"]))
    df["Zone"] = np.where(df["Zone"].eq(""), "UNMAPPED", df["Zone"])

    # Strict Business Rule: BHORO and all its branches ALWAYS belong to WEST (overrides CENTRAL/NORTH)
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


def build_feeder_report(
    trips_df,
    monthly_divisor=26.0,
    months_filter=None,
    zone_filter=None,
    ro_filter=None,
    contract_filter=None,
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

    con = duckdb.connect()
    con.register("trips", df)

    # 1. Vehicle + Date level (1 unique day = 1 cost, even on multi-trip days)
    day_df = con.execute(
        f"""
        SELECT
            Vehicle_No,
            Date,
            FIRST(Month_Key) AS Month_Key,
            FIRST(Month_Label) AS Month,
            FIRST(Zone) AS Zone,
            FIRST(Origin_RO) AS Origin_RO,
            FIRST(Origin_Branch) AS Origin_Branch,
            FIRST(Contract_Type) AS Contract_Type,
            FIRST(Vendor_Name) AS Vendor_Name,
            COUNT(*) AS Day_Trips,
            SUM(KM_Mapped) AS Mapped_Trips,
            CASE
                WHEN UPPER(FIRST(Contract_Type)) LIKE '%MONTH%' THEN MAX(Raw_Cost) / {float(monthly_divisor)}
                WHEN UPPER(FIRST(Contract_Type)) LIKE '%DAY%' OR UPPER(FIRST(Contract_Type)) LIKE '%FIXED%' THEN MAX(Raw_Cost)
                ELSE SUM(Raw_Cost)
            END AS Day_Cost,
            MAX(Capacity) AS Day_Capacity,
            SUM(Carried_Weight) AS Day_Weight,
            ROUND(SUM(MCD_KM), 2) AS MCD_KMs,
            ROUND(SUM(OFD_KM), 2) AS OFD_KMs,
            ROUND(SUM(PICKUP_KM), 2) AS Pickup_KMs,
            ROUND(SUM(COLOADER_KM), 2) AS CoLoader_KMs,
            ROUND(SUM(Trip_KM), 2) AS Total_KMs,
            STRING_AGG(DISTINCT Type_Clean, ', ') AS Types_Used,
            STRING_AGG(DISTINCT Route_Str, ' | ') AS Routes_Run,
            STRING_AGG(DISTINCT Route_Code, ', ') AS Route_Codes
        FROM trips
        GROUP BY Vehicle_No, Date
        ORDER BY Vehicle_No, Date
        """
    ).df()

    # 2. Vehicle-level summary with strict Only MCD bucketing
    con.register("day_agg", day_df)
    veh_df = con.execute(
        """
        WITH type_flags AS (
            SELECT
                Vehicle_No,
                MAX(CASE WHEN Type_Clean IN ('MCD-FEEDER', 'MCD-REGIONAL LH') THEN 1 ELSE 0 END) AS has_mcd,
                MAX(CASE WHEN Type_Clean = 'OFD' THEN 1 ELSE 0 END) AS has_ofd,
                MAX(CASE WHEN Type_Clean = 'PICKUP' THEN 1 ELSE 0 END) AS has_pickup,
                MAX(CASE WHEN Type_Clean = 'CO-LOADER' THEN 1 ELSE 0 END) AS has_coloader,
                CAST(COUNT(DISTINCT NULLIF(TRIM(Route_Str), '')) AS BIGINT) AS Unique_Routes_Count,
                STRING_AGG(DISTINCT NULLIF(TRIM(Route_Str), ''), ' | ' ORDER BY NULLIF(TRIM(Route_Str), '')) AS All_Routes_Operated,
                STRING_AGG(DISTINCT Type_Clean, ', ' ORDER BY Type_Clean) AS Types_Operated,
                MODE(Route_Str) AS Primary_Route,
                MODE(Route_Code) AS Primary_RouteCode
            FROM trips
            GROUP BY Vehicle_No
        )
        SELECT
            d.Vehicle_No,
            FIRST(d.Zone) AS Zone,
            FIRST(d.Origin_RO) AS Origin_RO,
            FIRST(d.Origin_Branch) AS Origin_Branch,
            CASE
                WHEN f.has_mcd = 1 AND f.has_ofd = 0 AND f.has_pickup = 0 AND f.has_coloader = 0 THEN 'Only MCD'
                WHEN f.has_mcd = 1 THEN 'MCD + Mixed'
                WHEN f.has_ofd = 1 AND f.has_pickup = 0 AND f.has_coloader = 0 THEN 'Only OFD'
                WHEN f.has_pickup = 1 AND f.has_ofd = 0 AND f.has_coloader = 0 THEN 'Only Pickup'
                WHEN f.has_coloader = 1 AND f.has_ofd = 0 AND f.has_pickup = 0 THEN 'Only Co-Loader'
                ELSE 'Other Non-MCD Mixed'
            END AS Category,
            FIRST(d.Contract_Type) AS Contract_Type,
            CAST(COUNT(DISTINCT d.Date) AS BIGINT) AS Working_Days,
            CAST(SUM(d.Day_Trips) AS BIGINT) AS Total_Trips,
            f.Unique_Routes_Count,
            CASE WHEN f.Unique_Routes_Count > 1 THEN 'Multi-Route' ELSE 'Single Route' END AS Route_Pattern,
            ROUND(AVG(d.Day_Cost), 2) AS Per_Day_Cost,
            ROUND(SUM(d.Day_Cost), 2) AS Total_Cost,
            ROUND(SUM(d.MCD_KMs), 2) AS MCD_KMs,
            ROUND(SUM(d.OFD_KMs), 2) AS OFD_KMs,
            ROUND(SUM(d.Pickup_KMs), 2) AS Pickup_KMs,
            ROUND(SUM(d.CoLoader_KMs), 2) AS CoLoader_KMs,
            ROUND(SUM(d.Total_KMs), 2) AS Total_KMs,
            ROUND(CASE WHEN COUNT(DISTINCT d.Date) > 0 THEN SUM(d.Total_KMs) / COUNT(DISTINCT d.Date) ELSE 0 END, 1) AS Avg_KM_Per_Day,
            ROUND(CASE WHEN SUM(d.Total_KMs) > 0 THEN SUM(d.Day_Cost) / SUM(d.Total_KMs) ELSE 0 END, 2) AS Cost_Per_KM,
            ROUND(CASE WHEN SUM(d.Day_Weight) > 0 THEN SUM(d.Day_Cost) / SUM(d.Day_Weight) ELSE 0 END, 2) AS Cost_Per_KG,
            ROUND(CASE WHEN SUM(d.Day_Capacity) > 0 THEN (SUM(d.Day_Weight) / SUM(d.Day_Capacity)) * 100 ELSE 0 END, 1) AS "Utilization_%",
            CAST(SUM(d.Day_Trips) - SUM(d.Mapped_Trips) AS BIGINT) AS Unmapped_Trips,
            ROUND(SUM(d.Day_Weight), 1) AS Carried_Weight,
            ROUND(SUM(d.Day_Capacity), 1) AS Total_Capacity,
            f.Types_Operated,
            f.Primary_RouteCode,
            f.Primary_Route,
            COALESCE(f.All_Routes_Operated, '') AS All_Routes_Operated,
            FIRST(d.Vendor_Name) AS Vendor_Name
        FROM day_agg d
        JOIN type_flags f ON d.Vehicle_No = f.Vehicle_No
        GROUP BY d.Vehicle_No, f.has_mcd, f.has_ofd, f.has_pickup, f.has_coloader, f.Unique_Routes_Count, f.All_Routes_Operated, f.Types_Operated, f.Primary_RouteCode, f.Primary_Route
        ORDER BY Total_Cost DESC, Total_KMs DESC
        """
    ).df()

    # 3. Month-wise Trend
    month_df = con.execute(
        """
        SELECT
            Month_Key,
            FIRST(Month) AS Month,
            CAST(COUNT(DISTINCT Vehicle_No) AS BIGINT) AS Vehicles,
            CAST(COUNT(*) AS BIGINT) AS Working_Days,
            CAST(SUM(Day_Trips) AS BIGINT) AS Total_Trips,
            ROUND(SUM(Day_Cost), 2) AS Total_Cost,
            ROUND(SUM(MCD_KMs), 2) AS MCD_KMs,
            ROUND(SUM(OFD_KMs), 2) AS OFD_KMs,
            ROUND(SUM(Pickup_KMs), 2) AS Pickup_KMs,
            ROUND(SUM(CoLoader_KMs), 2) AS CoLoader_KMs,
            ROUND(SUM(Total_KMs), 2) AS Total_KMs,
            ROUND(CASE WHEN COUNT(*) > 0 THEN SUM(Total_KMs) / COUNT(*) ELSE 0 END, 1) AS Avg_KM_Per_Day,
            ROUND(CASE WHEN SUM(Total_KMs) > 0 THEN SUM(Day_Cost) / SUM(Total_KMs) ELSE 0 END, 2) AS Cost_Per_KM,
            ROUND(CASE WHEN SUM(Day_Weight) > 0 THEN SUM(Day_Cost) / SUM(Day_Weight) ELSE 0 END, 2) AS Cost_Per_KG,
            ROUND(CASE WHEN SUM(Day_Capacity) > 0 THEN (SUM(Day_Weight) / SUM(Day_Capacity)) * 100 ELSE 0 END, 1) AS "Utilization_%"
        FROM day_agg
        GROUP BY Month_Key
        ORDER BY Month_Key
        """
    ).df().drop(columns=["Month_Key"])

    # 4. Zone-wise Summary
    zone_df = con.execute(
        """
        SELECT
            Zone,
            CAST(COUNT(DISTINCT Vehicle_No) AS BIGINT) AS Vehicles,
            CAST(COUNT(*) AS BIGINT) AS Working_Days,
            CAST(SUM(Day_Trips) AS BIGINT) AS Total_Trips,
            ROUND(SUM(Day_Cost), 2) AS Total_Cost,
            ROUND(SUM(MCD_KMs), 2) AS MCD_KMs,
            ROUND(SUM(OFD_KMs), 2) AS OFD_KMs,
            ROUND(SUM(Pickup_KMs), 2) AS Pickup_KMs,
            ROUND(SUM(CoLoader_KMs), 2) AS CoLoader_KMs,
            ROUND(SUM(Total_KMs), 2) AS Total_KMs,
            ROUND(CASE WHEN COUNT(*) > 0 THEN SUM(Total_KMs) / COUNT(*) ELSE 0 END, 1) AS Avg_KM_Per_Day,
            ROUND(CASE WHEN SUM(Total_KMs) > 0 THEN SUM(Day_Cost) / SUM(Total_KMs) ELSE 0 END, 2) AS Cost_Per_KM,
            ROUND(CASE WHEN SUM(Day_Weight) > 0 THEN SUM(Day_Cost) / SUM(Day_Weight) ELSE 0 END, 2) AS Cost_Per_KG,
            ROUND(CASE WHEN SUM(Day_Capacity) > 0 THEN (SUM(Day_Weight) / SUM(Day_Capacity)) * 100 ELSE 0 END, 1) AS "Utilization_%"
        FROM day_agg
        GROUP BY Zone
        ORDER BY Total_Cost DESC
        """
    ).df()

    # 5. RO-wise Summary
    ro_df = con.execute(
        """
        SELECT
            Origin_RO,
            FIRST(Zone) AS Zone,
            CAST(COUNT(DISTINCT Vehicle_No) AS BIGINT) AS Vehicles,
            CAST(COUNT(*) AS BIGINT) AS Working_Days,
            CAST(SUM(Day_Trips) AS BIGINT) AS Total_Trips,
            ROUND(SUM(Day_Cost), 2) AS Total_Cost,
            ROUND(SUM(MCD_KMs), 2) AS MCD_KMs,
            ROUND(SUM(OFD_KMs), 2) AS OFD_KMs,
            ROUND(SUM(Pickup_KMs), 2) AS Pickup_KMs,
            ROUND(SUM(CoLoader_KMs), 2) AS CoLoader_KMs,
            ROUND(SUM(Total_KMs), 2) AS Total_KMs,
            ROUND(CASE WHEN COUNT(*) > 0 THEN SUM(Total_KMs) / COUNT(*) ELSE 0 END, 1) AS Avg_KM_Per_Day,
            ROUND(CASE WHEN SUM(Total_KMs) > 0 THEN SUM(Day_Cost) / SUM(Total_KMs) ELSE 0 END, 2) AS Cost_Per_KM,
            ROUND(CASE WHEN SUM(Day_Weight) > 0 THEN SUM(Day_Cost) / SUM(Day_Weight) ELSE 0 END, 2) AS Cost_Per_KG,
            ROUND(CASE WHEN SUM(Day_Capacity) > 0 THEN (SUM(Day_Weight) / SUM(Day_Capacity)) * 100 ELSE 0 END, 1) AS "Utilization_%"
        FROM day_agg
        GROUP BY Origin_RO
        ORDER BY Total_Cost DESC
        """
    ).df()
    con.close()

    veh_df["Running_Band"] = pd.cut(
        veh_df["Avg_KM_Per_Day"],
        bins=[-1, 0.01, 50, 100, 200, 1000000],
        labels=["0 KM (Check Route)", "< 50 km/day", "50-100 km/day", "100-200 km/day", "200+ km/day"],
    ).astype(str)

    # Month-wise KMs pivot per vehicle (ordered chronologically)
    ordered_months = (
        day_df[["Month_Key", "Month"]]
        .drop_duplicates()
        .sort_values("Month_Key")["Month"]
        .tolist()
    )
    m_piv = (
        day_df.pivot_table(index="Vehicle_No", columns="Month", values="Total_KMs", aggfunc="sum", fill_value=0.0)
        .round(2)
    )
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
            "Vehicle_No",
            "Zone",
            "Origin_RO",
            "Origin_Branch",
            "Category",
            "Contract_Type",
            "Working_Days",
            "Total_Trips",
            "Unique_Routes_Count",
            "Route_Pattern",
            "Per_Day_Cost",
            "Total_Cost",
            "MCD_KMs",
            "OFD_KMs",
            "Pickup_KMs",
            "CoLoader_KMs",
        ]
        + month_km_cols
        + [
            "Total_KMs",
            "Avg_KM_Per_Day",
            "Cost_Per_KM",
            "Cost_Per_KG",
            "Utilization_%",
            "Running_Band",
        ]
    )
    back_cols = [
        "Unmapped_Trips",
        "Carried_Weight",
        "Total_Capacity",
        "Types_Operated",
        "Primary_RouteCode",
        "Primary_Route",
        "All_Routes_Operated",
        "Vendor_Name",
    ]
    veh_df = veh_df[front_cols + back_cols]

    bucket_order = [
        "Only MCD",
        "MCD + Mixed",
        "Only OFD",
        "Only Pickup",
        "Only Co-Loader",
        "Other Non-MCD Mixed",
    ]
    sheets = {}
    for b in bucket_order:
        sub = veh_df[veh_df["Category"] == b].reset_index(drop=True)
        if not sub.empty:
            # Strict cleanup: Only MCD sheet has ZERO OFD / Pickup / Co-Loader columns
            if b == "Only MCD":
                sub = sub.drop(columns=["OFD_KMs", "Pickup_KMs", "CoLoader_KMs"], errors="ignore")
            sheets[b] = sub

    cat_rows = []
    for name, sdf in sheets.items():
        cost = sdf["Total_Cost"].sum()
        km = sdf["Total_KMs"].sum()
        wd = sdf["Working_Days"].sum()
        cap = sdf["Total_Capacity"].sum()
        wt = sdf["Carried_Weight"].sum()
        cat_rows.append(
            {
                "Category": name,
                "Vehicles": int(len(sdf)),
                "Working_Days": int(wd),
                "Total_Trips": int(sdf["Total_Trips"].sum()),
                "Total_Cost": round(cost, 2),
                "MCD_KMs": round(sdf["MCD_KMs"].sum(), 2),
                "OFD_KMs": round(sdf["OFD_KMs"].sum(), 2) if "OFD_KMs" in sdf.columns else 0.0,
                "Pickup_KMs": round(sdf["Pickup_KMs"].sum(), 2) if "Pickup_KMs" in sdf.columns else 0.0,
                "CoLoader_KMs": round(sdf["CoLoader_KMs"].sum(), 2) if "CoLoader_KMs" in sdf.columns else 0.0,
                "Total_KMs": round(km, 2),
                "Avg_KM_Per_Day": round(km / wd, 1) if wd > 0 else 0.0,
                "Cost_Per_KM": round(cost / km, 2) if km > 0 else 0.0,
                "Cost_Per_KG": round(cost / wt, 2) if wt > 0 else 0.0,
                "Utilization_%": round((wt / cap) * 100, 1) if cap > 0 else 0.0,
            }
        )
    cat_summary_df = pd.DataFrame(cat_rows)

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

    wd = float(total.get("Working_Days", 0))
    km = float(total.get("Total_KMs", 0))
    wt = float(total.get("Carried_Weight", 0))
    cap = float(total.get("Total_Capacity", 0))
    cost = float(total.get("Total_Cost", 0))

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


def generate_summary_text(all_veh_df, cat_summary_df, zone_df, month_df, selected_months, cpk_limit=5.0, util_limit=60.0, low_km_limit=50):
    tot_veh = len(all_veh_df)
    tot_cost = all_veh_df["Total_Cost"].sum()
    tot_km = all_veh_df["Total_KMs"].sum()
    tot_wd = int(all_veh_df["Working_Days"].sum())
    avg_km_day = tot_km / max(tot_wd, 1)
    overall_cpkm = tot_cost / tot_km if tot_km > 0 else 0.0
    tot_wt = all_veh_df["Carried_Weight"].sum()
    tot_cap = all_veh_df["Total_Capacity"].sum()
    overall_cpkg = tot_cost / tot_wt if tot_wt > 0 else 0.0
    overall_util = (tot_wt / tot_cap * 100) if tot_cap > 0 else 0.0

    period_txt = ", ".join(selected_months) if selected_months else "All Uploaded Months"
    mcd_only = all_veh_df[all_veh_df["Category"] == "Only MCD"]
    mcd_low = mcd_only[(mcd_only["Avg_KM_Per_Day"] > 0) & (mcd_only["Avg_KM_Per_Day"] < low_km_limit)]
    all_low = all_veh_df[(all_veh_df["Avg_KM_Per_Day"] > 0) & (all_veh_df["Avg_KM_Per_Day"] < low_km_limit)]
    high_cpkg = all_veh_df[all_veh_df["Cost_Per_KG"] > cpk_limit]
    low_util = all_veh_df[(all_veh_df["Utilization_%"] > 0) & (all_veh_df["Utilization_%"] < util_limit)]
    zero_km = all_veh_df[all_veh_df["Total_KMs"] == 0]

    lines = [
        f"FEEDER FLEET KM & COST SUMMARY ({period_txt})",
        "-" * 58,
        f"1. Overall Fleet: {tot_veh:,} Vehicles | {tot_wd:,} Working Days | Total Cost: ₹{tot_cost:,.0f} (₹{tot_cost/1e5:.2f} Lakhs)",
        f"   Road Running: {tot_km:,.0f} km | Avg: {avg_km_day:.1f} km/day | Cost/KM: ₹{overall_cpkm:.2f} | Cost/KG: ₹{overall_cpkg:.2f} | Util: {overall_util:.1f}%",
        "",
        "2. Category-wise Split:",
    ]
    for _, r in cat_summary_df.iterrows():
        lines.append(
            f"   - {r['Category']}: {int(r['Vehicles'])} vehicles | ₹{r['Total_Cost']:,.0f} | {r['Total_KMs']:,.0f} km "
            f"(Avg {r['Avg_KM_Per_Day']:.1f} km/day | ₹{r['Cost_Per_KM']:.2f}/km)"
        )

    lines.append("")
    lines.append("3. Key Review Points:")
    if not mcd_only.empty:
        lines.append(
            f"   - Only MCD: {len(mcd_only)} vehicles | {mcd_only['Total_KMs'].sum():,.0f} km | ₹{mcd_only['Total_Cost'].sum():,.0f} "
            f"(Avg {mcd_only['Total_KMs'].sum()/max(mcd_only['Working_Days'].sum(),1):.1f} km/day)."
        )
        if not mcd_low.empty:
            lines.append(
                f"   - Only MCD Low Running (<{low_km_limit} km/day): {len(mcd_low)} vehicles costing ₹{mcd_low['Total_Cost'].sum():,.0f} — clubbing candidate."
            )
    if not all_low.empty:
        lines.append(f"   - Total Low Running (<{low_km_limit} km/day): {len(all_low)} vehicles (Cost: ₹{all_low['Total_Cost'].sum():,.0f}).")
    if not high_cpkg.empty:
        lines.append(f"   - High Cost/KG (> ₹{cpk_limit:.1f}): {len(high_cpkg)} vehicles.")
    if not low_util.empty:
        lines.append(f"   - Low Utilization (< {util_limit:.0f}%): {len(low_util)} vehicles.")
    if not zero_km.empty:
        lines.append(f"   - 0 KM Vehicles (Check Route Audit): {len(zero_km)} vehicles.")

    if not zone_df.empty:
        z_str = " | ".join(
            f"{r['Zone']}: {int(r['Vehicles'])} veh, ₹{r['Total_Cost']/1e5:.1f}L" for _, r in zone_df.head(5).iterrows()
        )
        lines.append(f"   - Zone-wise: {z_str}")

    if len(month_df) > 1:
        lines.append("")
        lines.append("4. Month-wise Trend:")
        for _, r in month_df.iterrows():
            lines.append(
                f"   - {r['Month']}: {int(r['Vehicles'])} vehicles | ₹{r['Total_Cost']:,.0f} | {r['Total_KMs']:,.0f} km | ₹{r['Cost_Per_KM']:.2f}/km"
            )

    return "\n".join(lines)


def _write_styled_sheet(
    writer,
    wb,
    sheet_name,
    df,
    add_total=True,
    cpk_limit=5.0,
    util_limit=60.0,
    raw_jump_map=None,
    raw_sheet_name="Only_MCD_Raw_Data",
):
    hdr_fmt = wb.add_format({"bold": True, "bg_color": "#1F4E78", "font_color": "white", "border": 1, "align": "center"})
    tot_fmt = wb.add_format({"bold": True, "bg_color": "#D9E1F2", "border": 1, "num_format": "#,##0.00"})
    tot_txt = wb.add_format({"bold": True, "bg_color": "#D9E1F2", "border": 1})
    red_fmt = wb.add_format({"bg_color": "#FFC7CE", "font_color": "#9C0006", "bold": True, "border": 1})
    link_fmt = wb.add_format({"font_color": "#0563C1", "underline": 1, "bold": True, "align": "center"})

    safe = sheet_name[:31]
    out_df = add_top_grand_total_row(df) if add_total else df.copy()
    out_df.to_excel(writer, sheet_name=safe, index=False, startrow=1, header=False)
    ws = writer.sheets[safe]

    for i, col in enumerate(out_df.columns):
        ws.write(0, i, col, hdr_fmt)
        ws.set_column(i, i, max(13, len(str(col)) + 3))

    if add_total and not out_df.empty:
        for i, val in enumerate(out_df.iloc[0]):
            ws.write(1, i, val, tot_txt if isinstance(val, str) else tot_fmt)

    # Excel 2013 Clickable Hyperlink on Unique_Routes_Count -> jumps to that vehicle's first row in Raw Data
    if raw_jump_map and "Unique_Routes_Count" in out_df.columns and "Vehicle_No" in out_df.columns:
        u_col = out_df.columns.get_loc("Unique_Routes_Count")
        start_idx = 1 if add_total else 0
        for r_i in range(start_idx, len(out_df)):
            veh_no = str(out_df.iloc[r_i]["Vehicle_No"])
            cnt_val = int(out_df.iloc[r_i]["Unique_Routes_Count"])
            if veh_no in raw_jump_map:
                target_excel_row = raw_jump_map[veh_no]
                formula = f'=HYPERLINK("#' + raw_sheet_name + f'!A{target_excel_row}", {cnt_val})'
                ws.write_formula(r_i + 1, u_col, formula, link_fmt, cnt_val)

    n_rows = len(out_df)
    start_cf = 2 if add_total else 1
    if n_rows > 1:
        if "Cost_Per_KG" in out_df.columns:
            c_idx = out_df.columns.get_loc("Cost_Per_KG")
            ws.conditional_format(start_cf, c_idx, n_rows, c_idx, {"type": "cell", "criteria": ">", "value": cpk_limit, "format": red_fmt})
        if "Utilization_%" in out_df.columns:
            u_idx = out_df.columns.get_loc("Utilization_%")
            ws.conditional_format(start_cf, u_idx, n_rows, u_idx, {"type": "cell", "criteria": "between", "minimum": 0.01, "maximum": util_limit, "format": red_fmt})

    ws.freeze_panes(2 if add_total else 1, 2)
    ws.autofilter(0, 0, n_rows, len(out_df.columns) - 1)


def build_only_mcd_raw_data(sheets_dict, filtered_trips):
    """Logically sorted Raw Data for Only MCD vehicles: Vehicle_No -> Date -> Route_Str -> Ref_Key."""
    if "Only MCD" not in sheets_dict or filtered_trips.empty:
        return pd.DataFrame(), {}
    only_mcd_vehs = set(sheets_dict["Only MCD"]["Vehicle_No"].astype(str))
    raw_sub = filtered_trips[
        filtered_trips["Vehicle_No"].isin(only_mcd_vehs)
        & filtered_trips["Type_Clean"].isin(MCD_TYPES)
    ].copy()
    if raw_sub.empty:
        return pd.DataFrame(), {}

    raw_sub = raw_sub.sort_values(
        by=["Vehicle_No", "Date", "Route_Str", "Ref_Key"],
        ascending=[True, True, True, True],
    ).reset_index(drop=True)

    keep_cols = [
        "Vehicle_No",
        "Date",
        "Month_Label",
        "Zone",
        "Origin_RO",
        "Origin_Branch",
        "Type_Clean",
        "Ref_Key",
        "Route_Code",
        "Route_Str",
        "Trip_KM",
        "Contract_Type",
        "Raw_Cost",
        "Carried_Weight",
        "Capacity",
        "Vendor_Name",
    ]
    keep_cols = [c for c in keep_cols if c in raw_sub.columns]
    raw_sub = raw_sub[keep_cols]

    # Map each Vehicle_No to its first Excel row (1-based header = row 1, so data starts at row 2)
    jump_map = {}
    for idx, v in enumerate(raw_sub["Vehicle_No"].astype(str)):
        if v not in jump_map:
            jump_map[v] = idx + 2
    return raw_sub, jump_map


def export_excel_report(
    sheets_dict,
    cat_summary_df,
    zone_df,
    ro_df,
    month_df,
    alerts_df,
    route_audit_df,
    office_audit_df,
    filtered_trips,
    cpk_limit=5.0,
    util_limit=60.0,
):
    output = io.BytesIO()
    only_mcd_raw_df, raw_jump_map = build_only_mcd_raw_data(sheets_dict, filtered_trips)

    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        wb = writer.book
        if not cat_summary_df.empty:
            _write_styled_sheet(writer, wb, "Summary", cat_summary_df, True, cpk_limit, util_limit)
        if not zone_df.empty:
            _write_styled_sheet(writer, wb, "Zone_Summary", zone_df, True, cpk_limit, util_limit)
        if not ro_df.empty:
            _write_styled_sheet(writer, wb, "RO_Summary", ro_df, True, cpk_limit, util_limit)
        if not month_df.empty:
            _write_styled_sheet(writer, wb, "Month_Trend", month_df, True, cpk_limit, util_limit)
        if not alerts_df.empty:
            _write_styled_sheet(writer, wb, "Action_Alerts", alerts_df, True, cpk_limit, util_limit)

        for sheet_name, sdf in sheets_dict.items():
            _write_styled_sheet(
                writer,
                wb,
                sheet_name,
                sdf,
                True,
                cpk_limit,
                util_limit,
                raw_jump_map=raw_jump_map if sheet_name == "Only MCD" else None,
                raw_sheet_name="Only_MCD_Raw_Data",
            )

        if not only_mcd_raw_df.empty:
            _write_styled_sheet(writer, wb, "Only_MCD_Raw_Data", only_mcd_raw_df, False, cpk_limit, util_limit)

        if not route_audit_df.empty:
            route_audit_df.to_excel(writer, sheet_name="Route_KM_Audit", index=False)
        if not office_audit_df.empty:
            office_audit_df.to_excel(writer, sheet_name="Office_Audit", index=False)

    return output.getvalue()


def export_single_vehicle_excel(v_days, v_trips):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        v_days.to_excel(writer, sheet_name="Day_Wise", index=False)
        v_trips.to_excel(writer, sheet_name="Raw_Trips", index=False)
    return output.getvalue()


# =========================================================
# 4. UI HELPERS
# =========================================================
def render_story_section(sdf, tab_label, low_km_limit):
    total_v = len(sdf)
    tot_km = sdf["Total_KMs"].sum()
    tot_cost = sdf["Total_Cost"].sum()
    avg_km_day = tot_km / max(sdf["Working_Days"].sum(), 1)
    low_run = sdf[(sdf["Avg_KM_Per_Day"] > 0) & (sdf["Avg_KM_Per_Day"] < low_km_limit)]
    high_run = sdf[sdf["Avg_KM_Per_Day"] >= 150]
    zero_km = sdf[sdf["Total_KMs"] == 0]

    c1, c2, c3, c4, c5, c6 = st.columns(6)
    c1.metric(f"{tab_label} Vehicles", f"{total_v:,}")
    c2.metric("Total Cost", f"₹{tot_cost:,.0f}")
    c3.metric("Total KMs", f"{tot_km:,.0f} km")
    c4.metric("Avg KM / Day", f"{avg_km_day:.1f} km")
    c5.metric(f"< {low_km_limit} km/day", f"{len(low_run):,}")
    c6.metric("150+ km/day", f"{len(high_run):,}")

    if len(zero_km) > 0:
        st.warning(f"{len(zero_km)} vehicle(s) have 0 KM (unmapped branch/route). Check 'Route KM Audit' tab.")

    b1, b2 = st.columns([1.15, 1])
    with b1:
        order = ["0 KM (Check Route)", "< 50 km/day", "50-100 km/day", "100-200 km/day", "200+ km/day"]
        band_df = (
            sdf["Running_Band"]
            .value_counts()
            .reindex(order, fill_value=0)
            .rename_axis("Daily_Running")
            .to_frame(name="Vehicles")
        )
        st.caption("Vehicles by Daily Running (KM/Day)")
        st.bar_chart(band_df, height=210)
    with b2:
        st.caption("Top 5 Highest Running Vehicles (Total KMs)")
        top5 = sdf.nlargest(5, "Total_KMs")[["Vehicle_No", "Origin_RO", "Working_Days", "Total_KMs", "Avg_KM_Per_Day", "Cost_Per_KM"]]
        st.dataframe(top5, use_container_width=True, hide_index=True, height=210)


def render_vehicle_drilldown(vehicle_no, veh_row, day_df, trips_df):
    st.divider()
    st.subheader(f"Vehicle Detail: {vehicle_no} ({veh_row['Category']})")

    v_days = day_df[day_df["Vehicle_No"] == vehicle_no].sort_values("Date", ascending=False)
    v_trips = trips_df[trips_df["Vehicle_No"] == vehicle_no].sort_values(["Date", "Route_Str", "Ref_Key"], ascending=[True, True, True])

    tot_km = float(veh_row["Total_KMs"])
    mcd_pct = (float(veh_row.get("MCD_KMs", 0.0)) / tot_km * 100) if tot_km > 0 else 0
    ofd_pct = (float(veh_row.get("OFD_KMs", 0.0)) / tot_km * 100) if tot_km > 0 else 0
    pkp_pct = (float(veh_row.get("Pickup_KMs", 0.0)) / tot_km * 100) if tot_km > 0 else 0
    col_pct = (float(veh_row.get("CoLoader_KMs", 0.0)) / tot_km * 100) if tot_km > 0 else 0

    st.info(
        f"**{vehicle_no}** ({veh_row['Zone']} / {veh_row['Origin_RO']} / {veh_row['Origin_Branch']}) ran **{int(veh_row['Working_Days'])} days** "
        f"({int(veh_row['Total_Trips'])} trips) — Total **{tot_km:,.1f} km** "
        f"(Avg **{veh_row['Avg_KM_Per_Day']:.1f} km/day**), Total Cost **₹{veh_row['Total_Cost']:,.0f}** "
        f"(Cost/KM **₹{veh_row['Cost_Per_KM']:.2f}** | Cost/KG **₹{veh_row['Cost_Per_KG']:.2f}**). "
        f"KM Split: MCD {mcd_pct:.0f}% | OFD {ofd_pct:.0f}% | Pickup {pkp_pct:.0f}% | Co-Loader {col_pct:.0f}%."
    )

    t1, t2, t3 = st.tabs(["Day-wise Running", "Route-wise Split", "All Raw Trips"])
    with t1:
        st.dataframe(
            v_days[["Date", "Day_Trips", "Types_Used", "MCD_KMs", "OFD_KMs", "Pickup_KMs", "CoLoader_KMs", "Total_KMs", "Day_Cost", "Route_Codes", "Routes_Run"]],
            use_container_width=True,
            hide_index=True,
        )
    with t2:
        r_sum = (
            v_trips.groupby(["Type_Clean", "Route_Code", "Route_Str"], as_index=False)
            .agg(Trips=("Trip_KM", "count"), Total_KM=("Trip_KM", "sum"), Avg_KM=("Trip_KM", "mean"))
            .sort_values("Total_KM", ascending=False)
        )
        st.dataframe(r_sum, use_container_width=True, hide_index=True)
    with t3:
        st.dataframe(
            v_trips[["Date", "Ref_Key", "Type_Clean", "Route_Code", "Route_Str", "Trip_KM", "Contract_Type", "Raw_Cost", "Carried_Weight", "Capacity", "Vendor_Name"]],
            use_container_width=True,
            hide_index=True,
        )
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        st.download_button(
            f"Download {vehicle_no} Details (.xlsx)",
            data=export_single_vehicle_excel(v_days, v_trips),
            file_name=f"{vehicle_no}_details_{ts}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key=f"dl_{vehicle_no}",
        )



def render_live_distance_calculator(office_map, provider="osrm", google_api_key=""):
    """Interactive Hub / City / Pincode real-time distance calculator & Pincode comparison."""
    st.subheader("Live Road Distance Calculator (Hub / City / Pincode)")
    st.caption("Koi bhi 2 ya zyada Hubs, Cities, ya Pincodes daalo — real-time road KM aur Pincode comparison turant milega.")

    mode = st.radio(
        "Input Mode",
        ["Pick Hubs (Dropdown)", "Type Any City / Pincode / Route"],
        horizontal=True,
        key="live_calc_mode",
    )

    hub_list = sorted(set(list(office_map.keys()) + list(DEFAULT_BRANCH_PLACES.keys())))
    stops_input = []

    if mode == "Pick Hubs (Dropdown)":
        c1, c2, c3 = st.columns(3)
        o_hub = c1.selectbox("Origin Hub", hub_list, index=hub_list.index("DELAP") if "DELAP" in hub_list else 0, key="lc_o")
        via_hubs = c2.multiselect("Via Hub(s) (Optional)", hub_list, key="lc_via")
        d_hub = c3.selectbox("Destination Hub", hub_list, index=hub_list.index("AGRH") if "AGRH" in hub_list else 1, key="lc_d")
        stops_input = [o_hub] + via_hubs + [d_hub]
    else:
        c1, c2 = st.columns([2, 1])
        route_text = c1.text_input(
            "Enter Route (dash `-` se separate karo — Hub, City, ya Pincode kuch bhi chalega)",
            value="DELAP - AGRH - KNP1",
            help="Examples: `DELAP - AGRH` | `Agra - Bathinda` | `110028 - 151001`",
            key="lc_text",
        )
        stops_input = [p.strip() for p in re.split(r"[-/>|,→]+", route_text) if p.strip()]

    compare_pin = st.checkbox("Also compare Pincode-to-Pincode distance (if Pincode available in OfficeMaster)", value=True, key="lc_pin_cmp")

    if st.button("Calculate Live Road KM", type="primary", key="lc_btn"):
        if len(stops_input) < 2:
            st.warning("Kam se kam 2 locations (Origin aur Destination) daalo.")
            return

        resolved = []
        pin_resolved = []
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
                    label = raw_stop

                resolved.append((raw_stop, label, lat, lng, pin))

                if compare_pin and pin and len(pin) == 6 and pin.isdigit():
                    plat, plng = geocode_place_query(f"{pin}, India", provider=provider, google_api_key=google_api_key)
                    pin_resolved.append((pin, plat, plng))
                else:
                    pin_resolved.append((pin, lat, lng))

            legs = []
            tot_km = 0.0
            tot_pin_km = 0.0
            for i in range(len(resolved) - 1):
                r1, l1, lat1, lng1, p1 = resolved[i]
                r2, l2, lat2, lng2, p2 = resolved[i + 1]
                if lat1 is None or lat2 is None:
                    legs.append({"From": l1, "To": l2, "Road_KM": 0.0, "Pincode_KM": 0.0, "Diff_KM": 0.0, "Source": "Location Not Found"})
                    continue

                _, _, km, src = _fetch_leg_km(r1, r2, (lat1, lng1), (lat2, lng2), provider=provider, google_api_key=google_api_key)
                tot_km += km

                pin_km = 0.0
                if compare_pin and pin_resolved[i][1] is not None and pin_resolved[i + 1][1] is not None:
                    _, _, pin_km, _ = _fetch_leg_km(
                        f"P_{r1}", f"P_{r2}",
                        (pin_resolved[i][1], pin_resolved[i][2]),
                        (pin_resolved[i + 1][1], pin_resolved[i + 1][2]),
                        provider=provider,
                        google_api_key=google_api_key,
                    )
                    tot_pin_km += pin_km

                legs.append({
                    "From": l1,
                    "To": l2,
                    "Road_KM": km,
                    "Pincode_KM": pin_km if compare_pin else None,
                    "Diff_KM": round(km - pin_km, 2) if (compare_pin and pin_km > 0) else 0.0,
                    "Source": src,
                })

        m1, m2, m3 = st.columns(3)
        m1.metric("Total Road Distance", f"{tot_km:,.2f} km")
        if compare_pin and tot_pin_km > 0:
            m2.metric("Pincode-to-Pincode KM", f"{tot_pin_km:,.2f} km")
            m3.metric("Difference (Hub vs Pincode)", f"{tot_km - tot_pin_km:+.2f} km")
        st.dataframe(pd.DataFrame(legs), use_container_width=True, hide_index=True)


# =========================================================
# 5. MAIN APP
# =========================================================
st.title("Feeder Vehicle KM & Cost Report")

with st.sidebar:
    st.header("1. Upload Files (Excel / CSV / ZIP)")
    data_files = st.file_uploader(
        "ContractVehicle_DetailReport (Excel / CSV / ZIP)",
        type=["xlsx", "xls", "csv", "zip"],
        accept_multiple_files=True,
    )
    mcd_files = st.file_uploader(
        "MCD Data Files — 1 to 4 Months (Excel / CSV / ZIP)",
        type=["xlsx", "xls", "csv", "zip"],
        accept_multiple_files=True,
    )
    default_office = "OfficeMaster.xlsx" if os.path.exists("OfficeMaster.xlsx") else None
    office_file = st.file_uploader("OfficeMaster.xlsx", type=["xlsx", "xls"])
    ro_branch_file = st.file_uploader("Optional: Ro & Branch list (.xlsx — Built-in Included)", type=["xlsx", "xls"])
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

# OfficeMaster load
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
    st.info("Sidebar se **ContractVehicle_DetailReport** (Excel/CSV/ZIP) aur **MCD Data** (4 months Excel/ZIP) upload karo.")
    st.stop()

# Unpack ZIP / Excel / CSV
with st.spinner("Unpacking & reading files..."):
    contract_payloads = unpack_uploaded_files(data_files)
    raw_df = read_contract_files_cached(contract_payloads)

    if mcd_files:
        mcd_payloads = unpack_uploaded_files(mcd_files)
        mcd_lookup_df = read_mcd_lookup_cached(mcd_payloads)
        st.sidebar.success(f"MCD Unique MasterCDNo: {len(mcd_lookup_df):,}")
    else:
        mcd_lookup_df = pd.DataFrame()
        st.sidebar.warning("MCD Data files upload nahi hui — Route direct Contract file se uthega.")

if raw_df.empty:
    st.error("Uploaded file mein koi data nahi mila.")
    st.stop()

detected = auto_detect_schema(raw_df, mcd_lookup_df)
all_cols = ["(None)"] + list(raw_df.columns)

with st.expander("Check Column Mapping (Auto-Detected)", expanded=False):
    c1, c2, c3, c4 = st.columns(4)
    col_map = {}
    fields = [
        ("date", "Date *"),
        ("vehicle", "Vehicle No *"),
        ("type", "Type *"),
        ("ref", "Ref (Matches MasterCDNo)"),
        ("contract_type", "Contract Type"),
        ("cost", "Cost *"),
        ("route", "Route (Fallback)"),
        ("routecode", "RouteCode (Fallback)"),
        ("origin", "Origin"),
        ("destination", "Destination"),
        ("capacity", "Capacity"),
        ("weight", "Carried Weight"),
        ("vendor", "Vendor Name"),
        ("ro", "Origin RO"),
        ("zone", "Zone"),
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

# Build signature so re-uploading files cleanly prompts recalculation
data_sig = (
    tuple((n, len(b)) for n, b in contract_payloads),
    len(mcd_lookup_df),
    provider,
    col_map["ref"],
    col_map["route"],
)

force_recalc = st.sidebar.button("Recalculate Road KMs")

if force_recalc or st.session_state.get("data_sig") != data_sig or "trips_df" not in st.session_state:
    with st.spinner("Auto-matching RefNumber -> MasterCDNo & Starting Origin -> RO/Zone..."):
        enriched_df, matched_cnt, mcd_total = enrich_with_mcd_lookup(raw_df, col_map, mcd_lookup_df)
        if enriched_df.empty:
            st.warning("Selected 5 Feeder Types ke liye koi rows nahi mili.")
            st.stop()
        unique_routes = [r for r in enriched_df["Route_Str"].dropna().unique().tolist() if str(r).strip() != ""]

    pbar = st.progress(0.0, text=f"Calculating road KMs for {len(unique_routes):,} unique routes...")
    route_km_map, route_mapped_map, route_audit_df, updated_cache = compute_unique_route_distances(
        unique_routes,
        office_map,
        provider=provider,
        google_api_key=google_key,
        external_cache=ext_cache,
        progress_cb=lambda p: pbar.progress(p, text=f"Calculating road KMs... {int(p * 100)}%"),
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
    st.caption(f"Ref -> MasterCDNo Match: **{matched_cnt:,}** rows matched (MCD rows in file: {mcd_total:,})")

# =========================================================
# TOP DYNAMIC FILTER BAR (AUTO-REFRESH ON EVERY CHANGE)
# =========================================================
month_order = (
    trips_df[["Month_Key", "Month_Label"]]
    .drop_duplicates()
    .sort_values("Month_Key")["Month_Label"]
    .tolist()
)

with st.container(border=True):
    r1c1, r1c2, r1c3, r1c4, r1c5 = st.columns([1.1, 1.5, 1.1, 1.2, 1.1])

    period_preset = r1c1.selectbox(
        "Period Quick Select",
        ["All Months", "Last 2 Months", "Last 1 Month", "Custom Months"],
        index=0,
    )
    if period_preset == "All Months":
        default_months = month_order
    elif period_preset == "Last 2 Months":
        default_months = month_order[-2:] if len(month_order) >= 2 else month_order
    elif period_preset == "Last 1 Month":
        default_months = month_order[-1:]
    else:
        default_months = month_order

    selected_months = r1c2.multiselect(
        "Select Month(s)",
        options=month_order,
        default=default_months,
    )

    all_zones = sorted(trips_df["Zone"].dropna().unique().tolist())
    zone_filter = r1c3.multiselect("Zone", options=all_zones)

    # Dynamic RO list based on selected Zone
    ro_pool = trips_df[trips_df["Zone"].isin(zone_filter)] if zone_filter else trips_df
    all_ros = sorted(ro_pool["Origin_RO"].dropna().unique().tolist())
    ro_filter = r1c4.multiselect("Origin RO", options=all_ros)

    search_veh = r1c5.text_input("Search Vehicle No", "").strip().upper()

    # Optional Contract Type filter in compact row
    all_ct = sorted(trips_df["Contract_Type"].dropna().unique().tolist())
    contract_filter = st.multiselect("Contract Type (Blank = All)", options=all_ct)

# Instant DuckDB Auto-Refresh
sheets_dict, all_veh_df, day_df, cat_summary_df, zone_df, ro_df, month_df, filtered_trips = build_feeder_report(
    trips_df=trips_df,
    monthly_divisor=monthly_divisor,
    months_filter=selected_months or None,
    zone_filter=zone_filter or None,
    ro_filter=ro_filter or None,
    contract_filter=contract_filter or None,
)

if search_veh and not all_veh_df.empty:
    all_veh_df = all_veh_df[all_veh_df["Vehicle_No"].str.contains(search_veh, na=False)]
    sheets_dict = {
        k: v[v["Vehicle_No"].str.contains(search_veh, na=False)].reset_index(drop=True)
        for k, v in sheets_dict.items()
    }
    sheets_dict = {k: v for k, v in sheets_dict.items() if not v.empty}

if all_veh_df.empty:
    st.warning("Selected Month / Zone / RO filter mein koi data nahi mila.")
    st.stop()

# Action Alerts
alerts_mask = (
    ((all_veh_df["Avg_KM_Per_Day"] > 0) & (all_veh_df["Avg_KM_Per_Day"] < low_km_limit))
    | (all_veh_df["Cost_Per_KG"] > cpk_limit)
    | ((all_veh_df["Utilization_%"] > 0) & (all_veh_df["Utilization_%"] < util_limit))
)
alerts_df = all_veh_df[alerts_mask].copy().reset_index(drop=True)
if not alerts_df.empty:
    def _flag_reason(r):
        reasons = []
        if 0 < r["Avg_KM_Per_Day"] < low_km_limit:
            reasons.append(f"Low Run (<{low_km_limit} km/d)")
        if r["Cost_Per_KG"] > cpk_limit:
            reasons.append(f"High Cost/KG (>{cpk_limit})")
        if 0 < r["Utilization_%"] < util_limit:
            reasons.append(f"Low Util (<{util_limit}%)")
        return " | ".join(reasons)
    alerts_df.insert(5, "Alert_Reason", alerts_df.apply(_flag_reason, axis=1))

# Top KPIs + Instant Filtered Excel Download
tot_cost = all_veh_df["Total_Cost"].sum()
tot_km = all_veh_df["Total_KMs"].sum()
tot_wd = int(all_veh_df["Working_Days"].sum())
avg_cpkm = tot_cost / tot_km if tot_km > 0 else 0.0
tot_wt = all_veh_df["Carried_Weight"].sum()
tot_cap = all_veh_df["Total_Capacity"].sum()
overall_util = (tot_wt / tot_cap * 100) if tot_cap > 0 else 0.0

k1, k2, k3, k4, k5, k6 = st.columns(6)
k1.metric("Total Vehicles", f"{len(all_veh_df):,}")
k2.metric("Total Cost", f"₹{tot_cost:,.0f}")
k3.metric("Total KMs", f"{tot_km:,.0f} km")
k4.metric("Avg KM / Day", f"{tot_km / max(tot_wd, 1):.1f}")
k5.metric("Cost / KM", f"₹{avg_cpkm:.2f}")
k6.metric("Utilization", f"{overall_util:.1f}%")

d1, d2 = st.columns(2)
ts = datetime.now().strftime("%Y%m%d_%H%M%S")
period_tag = "_".join(selected_months) if selected_months and len(selected_months) <= 2 else f"{len(selected_months)}Months"
excel_bytes = export_excel_report(
    sheets_dict, cat_summary_df, zone_df, ro_df, month_df, alerts_df, route_audit_df, office_audit_df, filtered_trips, cpk_limit=cpk_limit, util_limit=util_limit
)
d1.download_button(
    f"Download Filtered Excel Report ({period_tag})",
    data=excel_bytes,
    file_name=f"Feeder_Report_{period_tag}_{ts}.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    type="primary",
)
d2.download_button(
    "Download Route KM Cache (JSON)",
    data=json.dumps(updated_cache, indent=2),
    file_name="route_distance_cache.json",
    mime="application/json",
)

# =========================================================
# TABS
# =========================================================
tab_names = ["Overall Summary"] + list(sheets_dict.keys()) + ["Live KM Calculator", "Action Alerts", "Route KM Audit", "Office Audit"]
tabs = st.tabs(tab_names)

with tabs[0]:
    st.subheader("Ready-to-Send Summary (Copy for Mail / WhatsApp)")
    st.code(
        generate_summary_text(
            all_veh_df, cat_summary_df, zone_df, month_df, selected_months, cpk_limit, util_limit, low_km_limit
        ),
        language=None,
    )

    st.subheader("1. Category-wise Summary (Exact Vehicle Counts & KMs)")
    st.dataframe(add_top_grand_total_row(cat_summary_df, "GRAND TOTAL"), use_container_width=True, hide_index=True)

    c_l, c_r = st.columns(2)
    with c_l:
        st.subheader("2. Zone-wise Summary")
        st.dataframe(add_top_grand_total_row(zone_df, "GRAND TOTAL"), use_container_width=True, hide_index=True, height=260)
        st.subheader("3. RO-wise Summary")
        st.dataframe(add_top_grand_total_row(ro_df, "GRAND TOTAL"), use_container_width=True, hide_index=True, height=320)
    with c_r:
        st.subheader("4. Month-wise Trend")
        st.dataframe(add_top_grand_total_row(month_df, "GRAND TOTAL"), use_container_width=True, hide_index=True, height=220)
        if len(month_df) > 1:
            st.caption("Month-wise KM Split (MCD / OFD / Pickup / Co-Loader)")
            st.bar_chart(month_df.set_index("Month")[["MCD_KMs", "OFD_KMs", "Pickup_KMs", "CoLoader_KMs"]], height=260)

for i, name in enumerate(sheets_dict.keys(), start=1):
    with tabs[i]:
        sdf = sheets_dict[name]
        render_story_section(sdf, name, low_km_limit)

        st.caption("Click any row in the table (or pick vehicle below) to open day-wise & trip-wise details.")
        display_df = add_top_grand_total_row(sdf)

        selected_veh = None
        try:
            event = st.dataframe(
                display_df,
                use_container_width=True,
                height=460,
                hide_index=True,
                on_select="rerun",
                selection_mode="single-row",
                key=f"tbl_{name}",
            )
            selected_rows = event.selection.rows if event and hasattr(event, "selection") else []
            if selected_rows and selected_rows[0] > 0:
                selected_veh = sdf.iloc[selected_rows[0] - 1]["Vehicle_No"]
        except TypeError:
            st.dataframe(display_df, use_container_width=True, height=460, hide_index=True)

        pick_options = ["(Select Vehicle to Open Details)"] + sdf["Vehicle_No"].tolist()
        default_idx = pick_options.index(selected_veh) if selected_veh in pick_options else 0
        picked = st.selectbox("Open Vehicle Detail", pick_options, index=default_idx, key=f"pick_{name}")
        if picked != "(Select Vehicle to Open Details)":
            veh_row = sdf[sdf["Vehicle_No"] == picked].iloc[0]
            render_vehicle_drilldown(picked, veh_row, day_df, filtered_trips)

with tabs[-4]:
    render_live_distance_calculator(office_map, provider=provider, google_api_key=google_key)

with tabs[-3]:
    st.subheader(f"Vehicles Needing Review ({len(alerts_df):,})")
    st.caption(f"Flags: Running < {low_km_limit} km/day, Cost/KG > ₹{cpk_limit}, or Utilization < {util_limit}%.")
    if alerts_df.empty:
        st.success("No alert vehicles under current thresholds.")
    else:
        st.dataframe(add_top_grand_total_row(alerts_df, "ALERT TOTAL"), use_container_width=True, hide_index=True, height=480)

with tabs[-2]:
    st.dataframe(route_audit_df, use_container_width=True, hide_index=True, height=480)
with tabs[-1]:
    st.dataframe(office_audit_df, use_container_width=True, hide_index=True, height=480)
