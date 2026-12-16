import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import csv
import copy
import re

# ==========================================
# 0. PERMANENT EMBEDDED DATABASES (76 Letters & 13 Accents)
# ==========================================
LETTER_DB = [
    {'SlNo': 1, 'Variant': None, 'Letter': 'a', 'LetterName': 'a-kaara', 'AksharaGadyam': 'saMvRuta kaNThOtthita  saMvArA Kya bAhyaprayatna sahita nAdadhvanijanita |  attyupasaMhRuta kalpahanu sthAna attyupasaMhRuta kalpahanu tathABUtauShTha  karaNa saMvRuta prayatna vAyudEvatAka brAhmaNa  jAtika '},
    {'SlNo': 2, 'Variant': None, 'Letter': 'A', 'LetterName': 'A-kaara', 'AksharaGadyam': 'saMvRuta kaNThOtthita  saMvArA Kya bAhyaprayatna sahita nAdadhvanijanita |  vyasta kalpa hanu sthAna vyasta kalpa hanusthAna tathABUtauShTha  karaNa vivRuta prayatna vAyudEvatAka brAhmaNa  jAtika '},
    {'SlNo': 3, 'Variant': None, 'Letter': 'i', 'LetterName': 'i-kaara', 'AksharaGadyam': 'saMvRuta kaNThOtthita  saMvArA Kya bAhyaprayatna sahita nAdadhvanijanita |  tAlu sthAna tAlusthAnA&tyupasaMhRuta kalpauShTha sahita jihvA madhya  karaNa vivRuta prayatna agnidEvatAka brAhmaNa  jAtika '},
    {'SlNo': 4, 'Variant': None, 'Letter': 'I', 'LetterName': 'I-kaara', 'AksharaGadyam': 'saMvRuta kaNThOtthita  saMvArA Kya bAhyaprayatna sahita nAdadhvanijanita |  tAlu sthAna tAlusthAnA&tyupasaMhRuta kalpauShTha sahita jihvA madhya  karaNa vivRuta prayatna agnidEvatAka brAhmaNa  jAtika '},
    {'SlNo': 5, 'Variant': None, 'Letter': 'u', 'LetterName': 'u-kaara', 'AksharaGadyam': 'saMvRuta kaNThOtthita  saMvArA Kya bAhyaprayatna sahita nAdadhvanijanita |  dIrGOnnatOpasaMhRutOttarOShTha sthAna dIrGOnnatOpasaMhRutAdharOShTha  karaNa vivRuta prayatna BUmidEvatAka brAhmaNa  jAtika '},
    {'SlNo': 6, 'Variant': None, 'Letter': 'U', 'LetterName': 'U-kaara', 'AksharaGadyam': 'saMvRuta kaNThOtthita  saMvArA Kya bAhyaprayatna sahita nAdadhvanijanita |  dIrGOnnatOpasaMhRutOttarOShTha sthAna dIrGOnnatOpasaMhRutAdharOShTha  karaNa vivRuta prayatna BUmidEvatAka brAhmaNa  jAtika '},
    {'SlNo': 7, 'Variant': None, 'Letter': 'Ru', 'LetterName': 'Ru-kaara', 'AksharaGadyam': 'saMvRuta kaNThOtthita  saMvArA Kya bAhyaprayatna sahita nAdadhvanijanita |  upasaMhRutatara hanu sahita barsva sthAna atyupasaMhRuta kalpauShTha sahita jihvAgra  karaNa vivRuta prayatna candradEvatAka brAhmaNa  jAtika '},
    {'SlNo': 8, 'Variant': None, 'Letter': 'RU', 'LetterName': 'RU-kaara', 'AksharaGadyam': 'saMvRuta kaNThOtthita  saMvArA Kya bAhyaprayatna sahita nAdadhvanijanita |  upasaMhRutatara hanu sahita barsva sthAna atyupasaMhRuta kalpauShTha sahita jihvAgra  karaNa vivRuta prayatna candradEvatAka brAhmaNa  jAtika '},
    {'SlNo': 9, 'Variant': None, 'Letter': '~lu', 'LetterName': '~lu-kaara', 'AksharaGadyam': 'saMvRuta kaNThOtthita  saMvArA Kya bAhyaprayatna sahita nAdadhvanijanita |  upasaMhRutatara hanu sahita barsva sthAna atyupasaMhRuta kalpauShTha sahita jihvAgra  karaNa vivRuta prayatna sUryadEvatAka brAhmaNa  jAtika '},
    {'SlNo': 10, 'Variant': None, 'Letter': 'E', 'LetterName': 'E-kaara', 'AksharaGadyam': 'saMvRuta kaNThOtthita  saMvArA Kya bAhyaprayatna sahita nAdadhvanijanita |  upasaMhRutatara hanu sahita talUttara jamBya sthAna IShatsaMnikRuShTauShTha sahita jihvAmadhya pArSva BAga  karaNa vivRuta prayatna vAyudEvatAka brAhmaNa  jAtika '},
    {'SlNo': 11, 'Variant': "E after consonant", 'Letter': 'E', 'LetterName': 'savya~jjana E-kaara', 'AksharaGadyam': 'saMvRuta kaNThOtthita  saMvArA Kya bAhyaprayatna sahita nAdadhvanijanita |  upasaMhRutatara hanu sahita talUttara jamBya sthAna IShatsaMnikRuShTauShTha sahita jihvAmadhya  karaNa vivRuta prayatna vAyudEvatAka brAhmaNa  jAtika '},
    {'SlNo': 12, 'Variant': None, 'Letter': 'ai', 'LetterName': 'ai-kaara', 'AksharaGadyam': 'saMvRuta kaNThOtthita  saMvArA Kya bAhyaprayatna sahita nAdadhvanijanita |  atyupasaMhRuta kalpa hanu sthAna atyupasaMhRutauShTTha saMvRutaprayatnA&rdhamAtrikA&&dyaMSa BUta akAra tAdRuSadhvani janita tAlusthAna jihvAmadhya vivRuta prayatnA&dhyArdhamAtrika uttarAMSa Buta ’i’ kAra uByAMSa  karaNa vivRuta prayatna agnidEvatAka brAhmaNa  jAtika '},
    {'SlNo': 13, 'Variant': None, 'Letter': 'O', 'LetterName': 'O-kaara', 'AksharaGadyam': 'saMvRuta kaNThOtthita  saMvArA Kya bAhyaprayatna sahita nAdadhvanijanita |  ativyastta kalpa hanu sahita dIrGOnnatOpasaMhRutOttarOShTha sthAna dIrGOnnatOpasaMhRutAdharOShTha  karaNa vivRuta prayatna BUmidEvatAka brAhmaNa  jAtika '},
    {'SlNo': 14, 'Variant': None, 'Letter': 'au', 'LetterName': 'au-kaara', 'AksharaGadyam': 'saMvRuta kaNThOtthita  saMvArA Kya bAhyaprayatna sahita nAdadhvanijanita |  atyupasaMhRuta kalpa hanu sthAna tathA BUtauShTha karaNa saMvRutaprayatnA&rdhamAtrikA&&dyaMSa BUtA akAra tAdRuSadhvani janita dIrGOnnatOpasaMhRutOttarOShTha sthAna tathA BUta adharOShTha karaNa vivRuta prayatnA adhyardhamAtrikottarAMSaBUta ukAra uBayAMSa sthAna dIrGOnnatOpasaMhRutAdharOShTha  karaNa vivRuta prayatna candradEvatAka brAhmaNa  jAtika '},
    {'SlNo': 15, 'Variant': None, 'Letter': 'k', 'LetterName': 'ka-kaara', 'AksharaGadyam': 'vivRuta kaNThOtthita  vivArA aGOSha alpaprANAKya bAhyaprayatna viSiShTa SvAsadhvanijanita |  hanumUla sthAna jihvAmUla  karaNa spRuShTa prayatna vAyudEvatAka brAhmaNa  jAtika '},
    {'SlNo': 16, 'Variant': "NasalityMarker '~M'", 'Letter': '~Mk', 'LetterName': 'prathama yama - ka-kaara', 'AksharaGadyam': 'vivRuta kaNThOtthita  vivArA aGOSha alpaprANAKya bAhyaprayatna viSiShTa SvAsadhvanijanita |  saMvRuta nAsikahanumUla sthAna jihvAmUla  karaNa spRuShTa prayatna vAyudEvatAka brAhmaNa  jAtika '},
    {'SlNo': 17, 'Variant': None, 'Letter': 'K', 'LetterName': 'Ka-kaara', 'AksharaGadyam': 'vivRuta kaNThOtthita  vivArA  aGOSha  mahAprANAKya bAhyaprayatna viSiShTa SvAsadhvanijanita |  hanumUla sthAna jihvAmUla  karaNa spRuShTa prayatna agnidEvatAka brAhmaNa  jAtika '},
    {'SlNo': 18, 'Variant': "NasalityMarker '~M'", 'Letter': '~MK', 'LetterName': 'dwitIya yama - Ka-kaara', 'AksharaGadyam': 'vivRuta kaNThOtthita  vivArA  aGOSha  mahAprANAKya bAhyaprayatna viSiShTa SvAsadhvanijanita |  saMvRuta nAsikahanumUla sthAna jihvAmUla  karaNa spRuShTa prayatna agnidEvatAka brAhmaNa  jAtika '},
    {'SlNo': 19, 'Variant': None, 'Letter': 'g', 'LetterName': 'ga-kaara', 'AksharaGadyam': 'saMvRuta kaNThOtthita  saMvArA GOSha alpaprANAKya bAhyaprayatna sahita nAdadhvanijanita |  hanumUla sthAna jihvAmUla  karaNa spRuShTa prayatna BUmidEvatAka kShatriya  jAtika '},
    {'SlNo': 20, 'Variant': "NasalityMarker '~M'", 'Letter': '~Mg', 'LetterName': 'tRutIya yama - ga-kaara', 'AksharaGadyam': 'saMvRuta kaNThOtthita  saMvArA GOSha alpaprANAKya bAhyaprayatna sahita nAdadhvanijanita |  saMvRuta nAsikahanumUla sthAna jihvAmUla  karaNa spRuShTa prayatna BUmidEvatAka kShatriya  jAtika '},
    {'SlNo': 21, 'Variant': None, 'Letter': 'G', 'LetterName': 'Ga-kaara', 'AksharaGadyam': 'madhya kaNThOtthita  saMvArA  GOSha  mahAprANAKya bAhyaprayatna sahita hakAradhvanijanita |  hanumUla sthAna jihvAmUla  karaNa spRuShTa prayatna candradEvatAka kShatriya  jAtika '},
    {'SlNo': 22, 'Variant': "NasalityMarker '~M'", 'Letter': '~MG', 'LetterName': 'turIya yama  - Ga-kaara', 'AksharaGadyam': 'madhya kaNThOtthita  saMvArA  GOSha  mahAprANAKya bAhyaprayatna sahita hakAradhvanijanita |  saMvRuta nAsikahanumUla sthAna jihvAmUla  karaNa spRuShTa prayatna candradEvatAka kShatriya  jAtika '},
    {'SlNo': 23, 'Variant': None, 'Letter': '~g', 'LetterName': '~ga-kaara', 'AksharaGadyam': 'saMvRuta kaNThOtthita  saMvArA GOSha alpaprANAKya bAhyaprayatna sahita nAdadhvanijanita |  vivRuta nAsikahanumUla sthAna jihvAmUla  karaNa spRuShTa prayatna sUryadEvatAka vaiSya  jAtika '},
    {'SlNo': 24, 'Variant': None, 'Letter': 'c', 'LetterName': 'ca-kaara', 'AksharaGadyam': 'vivRuta kaNThOtthita  vivArA aGOSha alpaprANAKya bAhyaprayatna viSiShTa SvAsadhvanijanita |  tAlu sthAna jihvAmadhya  karaNa spRuShTa prayatna vAyudEvatAka brAhmaNa  jAtika '},
    {'SlNo': 25, 'Variant': "NasalityMarker '~M'", 'Letter': '~Mc', 'LetterName': 'prathama yama - ca-kaara', 'AksharaGadyam': 'vivRuta kaNThOtthita  vivArA aGOSha alpaprANAKya bAhyaprayatna viSiShTa SvAsadhvanijanita |  saMvRuta nAsikatAlu sthAna jihvAmadhya  karaNa spRuShTa prayatna vAyudEvatAka brAhmaNa  jAtika '},
    {'SlNo': 26, 'Variant': None, 'Letter': 'C', 'LetterName': 'Ca-kaara', 'AksharaGadyam': 'vivRuta kaNThOtthita  vivArA  aGOSha  mahAprANAKya bAhyaprayatna viSiShTa SvAsadhvanijanita |  tAlu sthAna jihvAmadhya  karaNa spRuShTa prayatna agnidEvatAka brAhmaNa  jAtika '},
    {'SlNo': 27, 'Variant': "NasalityMarker '~M'", 'Letter': '~MC', 'LetterName': 'dwitIya yama - Ca-kaara', 'AksharaGadyam': 'vivRuta kaNThOtthita  vivArA  aGOSha  mahAprANAKya bAhyaprayatna viSiShTa SvAsadhvanijanita |  saMvRuta nAsikatAlu sthAna jihvAmadhya  karaNa spRuShTa prayatna agnidEvatAka brAhmaNa  jAtika '},
    {'SlNo': 28, 'Variant': None, 'Letter': 'j', 'LetterName': 'ja-kaara', 'AksharaGadyam': 'saMvRuta kaNThOtthita  saMvArA GOSha alpaprANAKya bAhyaprayatna sahita nAdadhvanijanita |  tAlu sthAna jihvAmadhya  karaNa spRuShTa prayatna BUmidEvatAka kShatriya  jAtika '},
    {'SlNo': 29, 'Variant': "NasalityMarker '~M'", 'Letter': '~Mj', 'LetterName': 'tRutIya yama - ja-kaara', 'AksharaGadyam': 'saMvRuta kaNThOtthita  saMvArA GOSha alpaprANAKya bAhyaprayatna sahita nAdadhvanijanita |  saMvRuta nAsikatAlu sthAna jihvAmadhya  karaNa spRuShTa prayatna BUmidEvatAka kShatriya  jAtika '},
    {'SlNo': 30, 'Variant': None, 'Letter': 'J', 'LetterName': 'Ja-kaara', 'AksharaGadyam': 'madhya kaNThOtthita  saMvArA  GOSha  mahAprANAKya bAhyaprayatna sahita hakAradhvanijanita |  tAlu sthAna jihvAmadhya  karaNa spRuShTa prayatna candradEvatAka kShatriya  jAtika '},
    {'SlNo': 31, 'Variant': "NasalityMarker '~M'", 'Letter': '~MJ', 'LetterName': 'turIya yama  - Ja-kaara', 'AksharaGadyam': 'madhya kaNThOtthita  saMvArA  GOSha  mahAprANAKya bAhyaprayatna sahita hakAradhvanijanita |  saMvRuta nAsikatAlu sthAna jihvAmadhya  karaNa spRuShTa prayatna candradEvatAka kShatriya  jAtika '},
    {'SlNo': 32, 'Variant': None, 'Letter': '~j', 'LetterName': '~ja-kaara', 'AksharaGadyam': 'saMvRuta kaNThOtthita  saMvArA GOSha alpaprANAKya bAhyaprayatna sahita nAdadhvanijanita |  tAlu sthAna jihvAmadhya  karaNa spRuShTa prayatna sUryadEvatAka vaiSya  jAtika '},
    {'SlNo': 33, 'Variant': None, 'Letter': 'T', 'LetterName': 'Ta-kaara', 'AksharaGadyam': 'vivRuta kaNThOtthita  vivArA aGOSha alpaprANAKya bAhyaprayatna viSiShTa SvAsadhvanijanita |  mUrdha sthAna prativEShTita jihvAgra  karaNa spRuShTa prayatna vAyudEvatAka brAhmaNa  jAtika '},
    {'SlNo': 34, 'Variant': "NasalityMarker '~M'", 'Letter': '~MT', 'LetterName': 'prathama yama - Ta-kaara', 'AksharaGadyam': 'vivRuta kaNThOtthita  vivArA aGOSha alpaprANAKya bAhyaprayatna viSiShTa SvAsadhvanijanita |  saMvRuta nAsikamUrdha sthAna prativEShTita jihvAgra  karaNa spRuShTa prayatna vAyudEvatAka brAhmaNa  jAtika '},
    {'SlNo': 35, 'Variant': None, 'Letter': 'Th', 'LetterName': 'Tha-kaara', 'AksharaGadyam': 'vivRuta kaNThOtthita  vivArA  aGOSha  mahAprANAKya bAhyaprayatna viSiShTa SvAsadhvanijanita |  mUrdha sthAna prativEShTita jihvAgra  karaNa spRuShTa prayatna agnidEvatAka brAhmaNa  jAtika '},
    {'SlNo': 36, 'Variant': "NasalityMarker '~M'", 'Letter': '~MTh', 'LetterName': 'dwitIya yama - Tha-kaara', 'AksharaGadyam': 'vivRuta kaNThOtthita  vivArA  aGOSha  mahAprANAKya bAhyaprayatna viSiShTa SvAsadhvanijanita |  saMvRuta nAsikamUrdha sthAna prativEShTita jihvAgra  karaNa spRuShTa prayatna agnidEvatAka brAhmaNa  jAtika '},
    {'SlNo': 37, 'Variant': None, 'Letter': 'D', 'LetterName': 'Da-kaara', 'AksharaGadyam': 'saMvRuta kaNThOtthita  saMvArA GOSha alpaprANAKya bAhyaprayatna sahita nAdadhvanijanita |  mUrdha sthAna prativEShTita jihvAgra  karaNa spRuShTa prayatna BUmidEvatAka kShatriya  jAtika '},
    {'SlNo': 38, 'Variant': "NasalityMarker '~M'", 'Letter': '~MD', 'LetterName': 'tRutIya yama - Da-kaara', 'AksharaGadyam': 'saMvRuta kaNThOtthita  saMvArA GOSha alpaprANAKya bAhyaprayatna sahita nAdadhvanijanita |  saMvRuta nAsikamUrdha sthAna prativEShTita jihvAgra  karaNa spRuShTa prayatna BUmidEvatAka kShatriya  jAtika '},
    {'SlNo': 39, 'Variant': None, 'Letter': 'Dh', 'LetterName': 'Dha-kaara', 'AksharaGadyam': 'madhya kaNThOtthita  saMvArA  GOSha  mahAprANAKya bAhyaprayatna sahita hakAradhvanijanita |  mUrdha sthAna prativEShTita jihvAgra  karaNa spRuShTa prayatna candradEvatAka kShatriya  jAtika '},
    {'SlNo': 40, 'Variant': "NasalityMarker '~M'", 'Letter': '~MDh', 'LetterName': 'turIya yama  - Dha-kaara', 'AksharaGadyam': 'madhya kaNThOtthita  saMvArA  GOSha  mahAprANAKya bAhyaprayatna sahita hakAradhvanijanita |  saMvRuta nAsikamUrdha sthAna prativEShTita jihvAgra  karaNa spRuShTa prayatna candradEvatAka kShatriya  jAtika '},
    {'SlNo': 41, 'Variant': None, 'Letter': 'N', 'LetterName': 'Na-kaara', 'AksharaGadyam': 'saMvRuta kaNThOtthita  saMvArA GOSha alpaprANAKya bAhyaprayatna sahita nAdadhvanijanita |  vivRuta nAsikamUrdha sthAna prativEShTita jihvAgra  karaNa spRuShTa prayatna sUryadEvatAka vaiSya  jAtika '},
    {'SlNo': 42, 'Variant': None, 'Letter': 't', 'LetterName': 'ta-kaara', 'AksharaGadyam': 'vivRuta kaNThOtthita  vivArA aGOSha alpaprANAKya bAhyaprayatna viSiShTa SvAsadhvanijanita |  uttara danta mUlA&dhOBAga sthAna jihvAgra  karaNa spRuShTa prayatna vAyudEvatAka brAhmaNa  jAtika '},
    {'SlNo': 43, 'Variant': "NasalityMarker '~M'", 'Letter': '~Mt', 'LetterName': 'prathama yama - ta-kaara', 'AksharaGadyam': 'vivRuta kaNThOtthita  vivArA aGOSha alpaprANAKya bAhyaprayatna viSiShTa SvAsadhvanijanita |  saMvRuta nAsika uttara danta mUlA&dhOBAga sthAna jihvAgra  karaNa spRuShTa prayatna vAyudEvatAka brAhmaNa  jAtika '},
    {'SlNo': 44, 'Variant': None, 'Letter': 'th', 'LetterName': 'tha-kaara', 'AksharaGadyam': 'vivRuta kaNThOtthita  vivArA  aGOSha  mahAprANAKya bAhyaprayatna viSiShTa SvAsadhvanijanita |  uttara danta mUlA&dhOBAga sthAna jihvAgra  karaNa spRuShTa prayatna agnidEvatAka brAhmaNa  jAtika '},
    {'SlNo': 45, 'Variant': "NasalityMarker '~M'", 'Letter': '~Mth', 'LetterName': 'dwitIya yama - tha-kaara', 'AksharaGadyam': 'vivRuta kaNThOtthita  vivArA  aGOSha  mahAprANAKya bAhyaprayatna viSiShTa SvAsadhvanijanita |  saMvRuta nAsika uttara danta mUlA&dhOBAga sthAna jihvAgra  karaNa spRuShTa prayatna agnidEvatAka brAhmaNa  jAtika '},
    {'SlNo': 46, 'Variant': None, 'Letter': 'd', 'LetterName': 'da-kaara', 'AksharaGadyam': 'saMvRuta kaNThOtthita  saMvArA GOSha alpaprANAKya bAhyaprayatna sahita nAdadhvanijanita |  uttara danta mUlA&dhOBAga sthAna jihvAgra  karaNa spRuShTa prayatna BUmidEvatAka kShatriya  jAtika '},
    {'SlNo': 47, 'Variant': "NasalityMarker '~M'", 'Letter': '~Md', 'LetterName': 'tRutIya yama - da-kaara', 'AksharaGadyam': 'saMvRuta kaNThOtthita  saMvArA GOSha alpaprANAKya bAhyaprayatna sahita nAdadhvanijanita |  saMvRuta nAsika uttara danta mUlA&dhOBAga sthAna jihvAgra  karaNa spRuShTa prayatna BUmidEvatAka kShatriya  jAtika '},
    {'SlNo': 48, 'Variant': None, 'Letter': 'dh', 'LetterName': 'dha-kaara', 'AksharaGadyam': 'madhya kaNThOtthita  saMvArA  GOSha  mahAprANAKya bAhyaprayatna sahita hakAradhvanijanita |  uttara danta mUlA&dhOBAga sthAna jihvAgra  karaNa spRuShTa prayatna candradEvatAka kShatriya  jAtika '},
    {'SlNo': 49, 'Variant': "NasalityMarker '~M'", 'Letter': '~Mdh', 'LetterName': 'turIya yama  - dha-kaara', 'AksharaGadyam': 'madhya kaNThOtthita  saMvArA  GOSha  mahAprANAKya bAhyaprayatna sahita hakAradhvanijanita |  saMvRuta nAsika uttara danta mUlA&dhOBAga sthAna jihvAgra  karaNa spRuShTa prayatna candradEvatAka kShatriya  jAtika '},
    {'SlNo': 50, 'Variant': None, 'Letter': 'n', 'LetterName': 'na-kaara', 'AksharaGadyam': 'saMvRuta kaNThOtthita  saMvArA GOSha alpaprANAKya bAhyaprayatna sahita nAdadhvanijanita |  vivRuta nAsika uttara danta mUlA&dhOBAga sthAna jihvAgra  karaNa spRuShTa prayatna sUryadEvatAka vaiSya  jAtika '},
    {'SlNo': 51, 'Variant': None, 'Letter': 'p', 'LetterName': 'pa-kaara', 'AksharaGadyam': 'vivRuta kaNThOtthita  vivArA aGOSha alpaprANAKya bAhyaprayatna viSiShTa SvAsadhvanijanita |  uttarOShTha sthAna adharOShTha  karaNa spRuShTa prayatna vAyudEvatAka brAhmaNa  jAtika '},
    {'SlNo': 52, 'Variant': "NasalityMarker '~M'", 'Letter': '~Mp', 'LetterName': 'prathama yama - pa-kaara', 'AksharaGadyam': 'vivRuta kaNThOtthita  vivArA aGOSha alpaprANAKya bAhyaprayatna viSiShTa SvAsadhvanijanita |  saMvRuta nAsika uttarOShTha sthAna adharOShTha  karaNa spRuShTa prayatna vAyudEvatAka brAhmaNa  jAtika '},
    {'SlNo': 53, 'Variant': None, 'Letter': 'P', 'LetterName': 'Pa-kaara', 'AksharaGadyam': 'vivRuta kaNThOtthita  vivArA  aGOSha  mahAprANAKya bAhyaprayatna viSiShTa SvAsadhvanijanita |  uttarOShTha sthAna adharOShTha  karaNa spRuShTa prayatna agnidEvatAka brAhmaNa  jAtika '},
    {'SlNo': 54, 'Variant': "NasalityMarker '~M'", 'Letter': '~MP', 'LetterName': 'dwitIya yama - Pa-kaara', 'AksharaGadyam': 'vivRuta kaNThOtthita  vivArA  aGOSha  mahAprANAKya bAhyaprayatna viSiShTa SvAsadhvanijanita |  saMvRuta nAsika uttarOShTha sthAna adharOShTha  karaNa spRuShTa prayatna agnidEvatAka brAhmaNa  jAtika '},
    {'SlNo': 55, 'Variant': None, 'Letter': 'b', 'LetterName': 'ba-kaara', 'AksharaGadyam': 'saMvRuta kaNThOtthita  saMvArA GOSha alpaprANAKya bAhyaprayatna sahita nAdadhvanijanita |  uttarOShTha sthAna adharOShTha  karaNa spRuShTa prayatna BUmidEvatAka kShatriya  jAtika '},
    {'SlNo': 56, 'Variant': "NasalityMarker '~M'", 'Letter': '~Mb', 'LetterName': 'tRutIya yama - ba-kaara', 'AksharaGadyam': 'saMvRuta kaNThOtthita  saMvArA GOSha alpaprANAKya bAhyaprayatna sahita nAdadhvanijanita |  saMvRuta nAsika uttarOShTha sthAna adharOShTha  karaNa spRuShTa prayatna BUmidEvatAka kShatriya  jAtika '},
    {'SlNo': 57, 'Variant': None, 'Letter': 'B', 'LetterName': 'Ba-kaara', 'AksharaGadyam': 'madhya kaNThOtthita  saMvArA  GOSha  mahAprANAKya bAhyaprayatna sahita hakAradhvanijanita |  uttarOShTha sthAna adharOShTha  karaNa spRuShTa prayatna candradEvatAka kShatriya  jAtika '},
    {'SlNo': 58, 'Variant': "NasalityMarker '~M'", 'Letter': '~MB', 'LetterName': 'turIya yama  - Ba-kaara', 'AksharaGadyam': 'madhya kaNThOtthita  saMvArA  GOSha  mahAprANAKya bAhyaprayatna sahita hakAradhvanijanita |  saMvRuta nAsika uttarOShTha sthAna adharOShTha  karaNa spRuShTa prayatna candradEvatAka kShatriya  jAtika '},
    {'SlNo': 59, 'Variant': None, 'Letter': 'm', 'LetterName': 'ma-kaara', 'AksharaGadyam': 'saMvRuta kaNThOtthita  saMvArA GOSha alpaprANAKya bAhyaprayatna sahita nAdadhvanijanita |  vivRuta nAsika uttarOShTha sthAna adharOShTha  karaNa spRuShTa prayatna sUryadEvatAka vaiSya  jAtika '},
    {'SlNo': 60, 'Variant': None, 'Letter': 'y', 'LetterName': 'ya-kaara', 'AksharaGadyam': 'saMvRuta kaNThOtthita  saMvArA GOSha alpaprANAKya bAhyaprayatna sahita nAdadhvanijanita |  tAlu sthAna jihvA madhya pArSvaBAga  karaNa IShatspRuShTa prayatna vAyudEvatAka vaiSya  jAtika '},
    {'SlNo': 61, 'Variant': None, 'Letter': 'r', 'LetterName': 'rePa', 'AksharaGadyam': 'saMvRuta kaNThOtthita  saMvArA GOSha alpaprANAKya bAhyaprayatna sahita nAdadhvanijanita |  uttara danta mUlapratyagBAga sthAna jihvAgra madhya  karaNa IShatspRuShTa prayatna agnidEvatAka vaiSya  jAtika '},
    {'SlNo': 62, 'Variant': None, 'Letter': 'l', 'LetterName': 'la-kaara', 'AksharaGadyam': 'saMvRuta kaNThOtthita  saMvArA GOSha alpaprANAKya bAhyaprayatna sahita nAdadhvanijanita |  uttara danta mUla sthAna jihvA madhya  karaNa IShatspRuShTa prayatna BUmidEvatAka vaiSya  jAtika '},
    {'SlNo': 63, 'Variant': None, 'Letter': 'v', 'LetterName': 'antarOShTha va-kaara', 'AksharaGadyam': 'saMvRuta kaNThOtthita  saMvArA GOSha alpaprANAKya bAhyaprayatna sahita nAdadhvanijanita |  uttara dantAgra sthAna antarOShThAnta  karaNa IShatspRuShTa prayatna candradEvatAka vaiSya  jAtika '},
    {'SlNo': 64, 'Variant': "v' after 'u' or 'U'", 'Letter': 'v', 'LetterName': 'bahirOShTha va-kaara', 'AksharaGadyam': 'saMvRuta kaNThOtthita  saMvArA GOSha alpaprANAKya bAhyaprayatna sahita nAdadhvanijanita |  uttara dantAgra sthAna bahirOShThAnta  karaNa IShatspRuShTa prayatna candradEvatAka vaiSya  jAtika '},
    {'SlNo': 65, 'Variant': None, 'Letter': 'S', 'LetterName': 'Sa-kaara', 'AksharaGadyam': 'vivRuta kaNThOtthita  vivArA  aGOSha  mahAprANAKya bAhyaprayatna viSiShTa SvAsadhvanijanita |  tAlu sthAna vivRuta jihvA madhya  karaNa vivRuta prayatna vAyudEvatAka SUdra  jAtika '},
    {'SlNo': 66, 'Variant': None, 'Letter': 'Sh', 'LetterName': 'Sha-kaara', 'AksharaGadyam': 'vivRuta kaNThOtthita  vivArA  aGOSha  mahAprANAKya bAhyaprayatna viSiShTa SvAsadhvanijanita |  mUrdha sthAna vivRuta madhya prativEShTita jihvAgra  karaNa vivRuta prayatna agnidEvatAka SUdra  jAtika '},
    {'SlNo': 67, 'Variant': None, 'Letter': 's', 'LetterName': 'sa-kaara', 'AksharaGadyam': 'vivRuta kaNThOtthita  vivArA  aGOSha  mahAprANAKya bAhyaprayatna viSiShTa SvAsadhvanijanita |  uttara danta mUlA&dhOBAga sthAna vivRuta madhya jihvAgra  karaNa vivRuta prayatna BUmidEvatAka SUdra  jAtika '},
    {'SlNo': 68, 'Variant': None, 'Letter': 'h', 'LetterName': 'kanThya ha-kaara', 'AksharaGadyam': 'madhya kaNThOtthita  saMvArA  GOSha  mahAprANAKya bAhyaprayatna sahita hakAradhvanijanita |  kaNThOpari BAga sthAna kaNTha adhOBAga  karaNa vivRuta prayatna candradEvatAka SUdra  jAtika '},
    {'SlNo': 69, 'Variant': "h' after 'y', 'r', 'l' or 'v'", 'Letter': 'h', 'LetterName': 'ura ha-kaara', 'AksharaGadyam': 'madhya kaNThOtthita  saMvArA  GOSha  mahAprANAKya bAhyaprayatna sahita hakAradhvanijanita |  urOpari BAga sthAna ura adhOBAga  karaNa vivRuta prayatna candradEvatAka SUdra  jAtika '},
    {'SlNo': 70, 'Variant': "NasalityMarker '~M'", 'Letter': '~Mh', 'LetterName': 'pa~jcama yama naasikya ha-kaara ', 'AksharaGadyam': 'madhya kaNThOtthita  saMvArA  GOSha  mahAprANAKya bAhyaprayatna sahita hakAradhvanijanita |  nAsikOpari BAga sthAna nAsika adhOBAga  karaNa vivRuta prayatna candradEvatAka SUdra  jAtika '},
    {'SlNo': 71, 'Variant': None, 'Letter': 'H', 'LetterName': 'visarjanIya', 'AksharaGadyam': 'vivRuta kaNThOtthita  vivArA  aGOSha  mahAprANAKya bAhyaprayatna viSiShTa SvAsadhvanijanita |  kaNThOpari BAga sthAna kaNTha adhOBAga  karaNa vivRuta prayatna sUryadEvatAka SUdra  jAtika '},
    {'SlNo': 72, 'Variant': "H' before 'k' or 'K'", 'Letter': 'h', 'LetterName': 'jihwaamUlIya ', 'AksharaGadyam': 'vivRuta kaNThOtthita  vivArA  aGOSha  mahAprANAKya bAhyaprayatna viSiShTa SvAsadhvanijanita |  jihvAmUlIyopariBAga  sthAna vivRutamaddhyajihvAmUlIya adhOBAga   karaNa vivRuta prayatna sUryadEvatAka SUdra  jAtika '},
    {'SlNo': 73, 'Variant': "H' before 'p' or 'P'", 'Letter': '%', 'LetterName': 'upadhmaanIya ', 'AksharaGadyam': 'vivRuta kaNThOtthita  vivArA  aGOSha  mahAprANAKya bAhyaprayatna viSiShTa SvAsadhvanijanita |  uttarOShTha sthAna vivRutamaddhya adharOShTha   karaNa vivRuta prayatna sUryadEvatAka SUdra  jAtika '},
    {'SlNo': 74, 'Variant': None, 'Letter': 'L', 'LetterName': 'La-kaara', 'AksharaGadyam': 'saMvRuta kaNThOtthita  saMvArA GOSha alpaprANAKya bAhyaprayatna sahita nAdadhvanijanita |  mUrdha sthAna prativEShTita jihvAgra  karaNa vivRuta prayatna sUryadEvatAka SUdra  jAtika'},
    {'SlNo': 75, 'Variant': "M' before 'S', 'Sh' , 's', or 'h'", 'Letter': 'M', 'LetterName': 'sagatwa anuswaara', 'AksharaGadyam': 'saMvRuta kaNThOtthita  saMvArA GOSha alpaprANAKya bAhyaprayatna sahita nAdadhvanijanita | hanumUla sthAna jihvAmUla  karaNa spRuTa prayatna AdyaaMSa gakaara sahita taadRuSa dhwani janita vivRuta naasika upariBaagasthaana tadadhOBAga karaNa vivRuta prayatna  sUryadEvatAka SUdra  jAtika '},
    {'SlNo': 76, 'Variant': None, 'Letter': 'M', 'LetterName': 'agatwa anuswaara', 'AksharaGadyam': 'saMvRuta kaNThOtthita  saMvArA GOSha alpaprANAKya bAhyaprayatna sahita nAdadhvanijanita |vivRuta naasika upariBaagasthaana tadadhOBAga karaNa vivRuta prayatna  sUryadEvatAka SUdra  jAtika '}
]

ACCENT_DB = [
    {'SlNo': 1, 'Accent': 'Udatta', 'Effort': '', 'Swara-Gadyam': 'BUmidEvatAka brAhmaNajAti sattvaguNa sahita, tar^janya~gguli- madhyarEKAnyAsa- yOgya, SarIrAyAma-SlakShNIkRuta,gaLabila-vinissRuta paruShadhvanikA ajArutatulya, gAndhArasvara-hEtu-BUta mUr^dhasthAnOtpanna udAtta svara guNaka,'},
    {'SlNo': 2, 'Accent': 'Hraswa Anudatta', 'Effort': '', 'Swara-Gadyam': 'agnidEvatAka kShatriyajAti tamOguNa sahita, kaniShThikA~ggulyAdya- rEKAnyAsa-yOgya, SarIra-hrAsaidhita, gaLabila-vinissRuta mRududhvanika vRuShaBarutatulya RuShaBasvara-hEtu-BUta hRudayasthAnOtpanna hrasvAnudAtta svaraguNaka,'},
    {'SlNo': 3, 'Accent': 'Deergha Anudatta', 'Effort': '', 'Swara-Gadyam': 'agnidEvatAka kShatriyajAti tamOguNa sahita, kaniShThikA~ggulyAdya- rEKAnyAsa-yOgya, SarIra-hrAsaidhita, gaLabila-vinissRuta mRududhvanika SiKi rutatulya ShaDjasvara-hEtu-BUta hRudayasthAnOtpanna dIr^GAnudAtta svaraguNaka,'},
    {'SlNo': 4, 'Accent': 'Vikrama Hraswa', 'Effort': 'dRuDhatara prayatna', 'Swara-Gadyam': 'agnidEvatAka kShatriyajAti tamOguNa sahita, kaniShThikA~ggulyAdya- rEKAnyAsa-yOgya, SarIra-hrAsaidhita, gaLabila-vinissRuta mRududhvanika vRuShaBarutatulya RuShaBasvara-hEtu-BUta hRudayasthAnOtpanna vikrama saMj~jaka hrasvAnudAtta svaraguNaka,'},
    {'SlNo': 5, 'Accent': 'Vikrama Deergha', 'Effort': 'dRuDhatara prayatna', 'Swara-Gadyam': 'agnidEvatAka kShatriyajAti tamOguNa sahita, kaniShThikA~ggulyAdya- rEKAnyAsa-yOgya, SarIra-hrAsaidhita, gaLabila-vinissRuta mRududhvanika SiKi rutatulya ShaDjasvara-hEtu-BUta hRudayasthAnOtpanna vikrama saMj~jaka dIr^GAnudAtta svaraguNaka,'},
    {'SlNo': 6, 'Accent': 'Pracaya', 'Effort': '', 'Swara-Gadyam': 'sUryadEvatAka vaiSyajAti rajOguNa sahita, anAmikA~ggulyAdya- rEKAnyAsa-yOgya, SarIra-hrAsa-AyAma-raHita, gaLabila-vinissRuta sama-dhvanika krou~jcarutatulya madhyamasvara- hEtu-BUta kar^NamUlasthAnOtpanna pracaya svara guNaka,'},
    {'SlNo': 7, 'Accent': 'Nitya / Jātya', 'Effort': 'dRuDhatara prayatna', 'Swara-Gadyam': 'candradEvatAka vaiSyajAti rajOguNa sahita, anAmikA~ggulyantya- rEKAnyAsa-yOgya, uccaiShTva nIcaiShTva dhar^madvaya-samAhRuti-janita, tadASraya-vijAtIya gajarutatulya niShAdasvara-hEtu-BUta kar^NamUlasthAnOtpanna dRuDhatara-prayatna nitya svarita svara guNaka,'},
    {'SlNo': 8, 'Accent': 'Kṣaipra', 'Effort': 'dRuDhatara prayatna', 'Swara-Gadyam': 'candradEvatAka vaiSyajAti rajOguNa sahita, anAmikA~ggulyantya- rEKAnyAsa-yOgya, uccaiShTva nIcaiShTva dhar^madvaya-samAhRuti-janita, tadASraya-vijAtIya gajarutatulya niShAdasvara-hEtu-BUta kar^NamUlasthAnOtpanna dRuDhatara-prayatna kShaipra svarita svara guNaka,'},
    {'SlNo': 9, 'Accent': 'Abhinihata', 'Effort': 'dRuDhatara prayatna', 'Swara-Gadyam': 'candradEvatAka vaiSyajAti rajOguNa sahita, anAmikA~ggulyantya- rEKAnyAsa-yOgya, uccaiShTva nIcaiShTva dhar^madvaya-samAhRuti-janita, tadASraya-vijAtIya gajarutatulya niShAdasvara-hEtu-BUta kar^NamUlasthAnOtpanna dRuDha -prayatna aBinihata svarita svara guNaka,'},
    {'SlNo': 10, 'Accent': 'Praśliṣṭa', 'Effort': 'mRudutara prayatna ', 'Swara-Gadyam': 'candradEvatAka vaiSyajAti rajOguNa sahita, anAmikA~ggulyantya- rEKAnyAsa-yOgya, uccaiShTva nIcaiShTva dhar^madvaya-samAhRuti-janita, tadASraya-vijAtIya kOkilarutatulya pa~jcamasvara- hEtu-BUta kar^NamUlasthAnOtpanna mRudutara-prayatna praSliShTa svarita svara guNaka,'},
    {'SlNo': 11, 'Accent': 'Prātihata', 'Effort': 'mRudutara prayatna ', 'Swara-Gadyam': 'candradEvatAka vaiSyajAti rajOguNa sahita, anAmikA~ggulyantya -rEKAnyAsa-yOgya, uccaiShTva nIcaiShTva dhar^madvaya-samAhRuti-janita, tadASraya-vijAtIya kOkilarutatulya pa~jcamasvara- hEtu-BUta kar^NamUlasthAnOtpanna mRudutara-prayatna pratihata svarita svara guNaka,'},
    {'SlNo': 12, 'Accent': 'Pādavṛtta', 'Effort': 'alpatara prayatna', 'Swara-Gadyam': 'candradEvatAka vaiSyajAti rajOguNa sahita, anAmikA~ggulyantya- rEKAnyAsa-yOgya, uccaiShTva nIcaiShTva dhar^madvaya-samAhRuti-janita, tadASraya-vijAtIya aSvarutatulya dhaivatasvara- hEtu-BUta kar^NamUlasthAnOtpanna alpatara-prayatna pAdavRutta svarita svara guNaka,'},
    {'SlNo': 13, 'Accent': 'Tairovyañjana', 'Effort': 'alpatara prayatna', 'Swara-Gadyam': 'candradEvatAka vaiSyajAti rajOguNa sahita, anAmikA~ggulyantya- rEKAnyAsa-yOgya, uccaiShTva nIcaiShTva dhar^madvaya-samAhRuti-janita, tadASraya-vijAtIya aSvarutatulya dhaivatasvara- hEtu-BUta kar^NamUlasthAnOtpanna alpatara-prayatna tairOvya~jjana svarita svara guNaka'}
]

LETTER_BY_NAME = {row['LetterName'].strip(): row['AksharaGadyam'].strip() for row in LETTER_DB}
ACCENT_BY_NAME = {row['Accent'].strip().lower(): row['Swara-Gadyam'].strip() for row in ACCENT_DB}

# ==========================================
# 1. CONVERTER, TOKENIZER & NARRATION CONSTANTS
# ==========================================
DEV_TO_BARAHA_MAP = {
    'अ': 'a', 'आ': 'A', 'इ': 'i', 'ई': 'I', 'उ': 'u', 'ऊ': 'U', 'ऋ': 'Ru', 'ॠ': 'RU', 'ऌ': '~lu', 'ॡ': '~lU',
    'ए': 'E', 'ॆ': 'E', 'ऐ': 'ai', 'ओ': 'O', 'ऒ': 'O', 'औ': 'au',
    'क': 'k', 'ख': 'K', 'ग': 'g', 'घ': 'G', 'ङ': '~g', 'च': 'c', 'छ': 'C', 'ज': 'j', 'झ': 'J', 'ञ': '~j',
    'ट': 'T', 'ठ': 'Th', 'ड': 'D', 'ढ': 'Dh', 'ण': 'N', 'त': 't', 'थ': 'th', 'द': 'd', 'ध': 'dh', 'न': 'n',
    'प': 'p', 'फ': 'P', 'ब': 'b', 'भ': 'B', 'म': 'm', 'य': 'y', 'र': 'r', 'ल': 'l', 'व': 'v', 'श': 'S',
    'ष': 'Sh', 'स': 's', 'ह': 'h', 'ळ': 'L',
    'ा': 'A', 'ि': 'i', 'ी': 'I', 'ु': 'u', 'ू': 'U', 'ृ': 'Ru', 'ॄ': 'RU', 'ॢ': '~lu', 'ॣ': '~lU',
    'े': 'E', 'ॆ': 'E', 'ै': 'ai', 'ो': 'O', 'ॊ': 'O', 'ौ': 'au',
    'ं': 'M', 'ः': 'H', 'ऽ': '&', '्': '', '॑': '#', '॒': 'q', '॓': '$', 'ँ': '~M'
}

MATRAS = {'ा', 'ि', 'ी', 'ु', 'ू', 'ृ', 'ॄ', 'ॢ', 'ॣ', 'े', 'ॆ', 'ै', 'ो', 'ॊ', 'ौ'}

T_VOWELS = ['~lu', 'RU', 'Ru', 'ai', 'au', 'Au', 'A', 'I', 'U', 'E', 'O', 'a', 'i', 'u']
T_CONSONANTS = ['~g', '~j', 'Th', 'Dh', 'th', 'dh', 'Sh', 'k', 'K', 'g', 'G', 'c', 'C', 'j', 'J',
                'T', 'D', 'N', 't', 'd', 'n', 'p', 'P', 'b', 'B', 'm', 'y', 'r', 'l', 'v', 'S', 's', 'h', 'L']
T_MODIFIERS = ['M', 'H']
SPECIAL_BASES = ['ha', 'hi', 'hu', 'hE', 'hO', '%', 'gM', 'gg']
ALL_TOKENS = T_VOWELS + T_CONSONANTS + T_MODIFIERS

VARGA_MAP = {
    'k': {'g': 1, 'p': 1}, 'K': {'g': 1, 'p': 2}, 'g': {'g': 1, 'p': 3}, 'G': {'g': 1, 'p': 4}, '~g': {'g': 1, 'p': 5},
    'c': {'g': 2, 'p': 1}, 'C': {'g': 2, 'p': 2}, 'j': {'g': 2, 'p': 3}, 'J': {'g': 2, 'p': 4}, '~j': {'g': 2, 'p': 5},
    'T': {'g': 3, 'p': 1}, 'Th': {'g': 3, 'p': 2}, 'D': {'g': 3, 'p': 3}, 'Dh': {'g': 3, 'p': 4}, 'N': {'g': 3, 'p': 5},
    't': {'g': 4, 'p': 1}, 'th': {'g': 4, 'p': 2}, 'd': {'g': 4, 'p': 3}, 'dh': {'g': 4, 'p': 4}, 'n': {'g': 4, 'p': 5},
    'p': {'g': 5, 'p': 1}, 'P': {'g': 5, 'p': 2}, 'b': {'g': 5, 'p': 3}, 'B': {'g': 5, 'p': 4}, 'm': {'g': 5, 'p': 5}
}

VARGA_GROUPS = {
    1: ['k', 'K', 'g', 'G', '~g'],
    2: ['c', 'C', 'j', 'J', '~j'],
    3: ['T', 'Th', 'D', 'Dh', 'N'],
    4: ['t', 'th', 'd', 'dh', 'n'],
    5: ['p', 'P', 'b', 'B', 'm']
}

# Rule 1 (Stop Aspiration before Spirant): 1st Varga Stop -> 2nd Varga Stop immediately before Spirant (S, Sh, s, h)
FIRST_TO_SECOND_STOP = {
    'k': 'K',
    'c': 'C',
    'T': 'Th',
    't': 'th',
    'p': 'P'
}

# Bracket pairs for Grouped_Enhanced_Modified_Samhita_Baraha
ACCENT_BRACKETS = {
    'Swarita': ('{', '}'),
    'Anudatta': ('[', ']'),
    'Udatta_Pracaya': ('(', ')')
}

# Baraha Terminology Maps for Pure-Baraha Short & Long Narrations
MATRA_BARAHA_MAP = {
    0.25: 'aNumAtrika',
    0.5: 'arddhamAtrika',
    0.75: 'pAdOnaikamAtrika',
    1.0: 'ekamAtrika',
    2.0: 'dvaimAtrika',
    3.0: 'trimAtrika'
}

ACCENT_BARAHA_MAP = {
    'Udatta': 'udAtta',
    'Pracaya': 'pracaya',
    'Anudatta': 'anudAtta',
    'Hraswa Anudatta': 'hrasvAnudAtta',
    'Deergha Anudatta': 'dIr^GAnudAtta',
    'Vikrama Hraswa': 'dRuDhatara prayatna vikrama hrasva anudAtta',
    'Vikrama Deergha': 'dRuDhatara prayatna vikrama dIr^Ga anudAtta',
    'Swarita': 'svarita',
    'Deergha Swarita': 'dIr^Ga svarita',
    'Nitya / Jātya': 'dRuDhatara prayatna nitya svarita',
    'Kṣaipra': 'dRuDhatara prayatna kShaipra svarita',
    'Abhinihata': 'dRuDhatara / dRuDha prayatna aBinihata svarita',
    'Praśliṣṭa': 'mRudutara prayatna praSliShTa svarita',
    'Prātihata': 'mRudutara prayatna prAtihata svarita',
    'Pādavṛtta': 'alpatara prayatna pAdavRutta svarita',
    'Tairovyañjana': 'alpatara prayatna tairOvya~jjana svarita'
}

VIVRUTTI_BARAHA_MAP = {
    'Pākavatī': 'pAkavatI saMj~jaka vivRutti',
    'Vatsānusṛti': 'vatsAnusRuti saMj~jaka vivRutti',
    'Vatsānusāriṇī': 'vatsAnusAriNI saMj~jaka vivRutti',
    'Vaiśeṣikā': 'vaiSEShikA saMj~jaka vivRutti',
    'Madhyamā': 'madhyamA saMj~jaka vivRutti',
    'Savarṇa Dīrghī': 'savar^Na dIr^GI saMj~jaka vivRutti',
    'Pipīlikā': 'pipIlikA saMj~jaka vivRutti',
    'Ubhaya Dīrghī': 'uBaya dIr^GI saMj~jaka vivRutti'
}

INSERT_BARAHA_MAP = {
    'Dwitwa': 'dvitvAgama',
    'Pūrvāgama': 'pUrvAgama',
    'Abhinidhāna Āgama': 'aBinidhAnAgama',
    'Yama': 'yamAgama',
    'Anunāsika Āgama': 'anunAsikAgama',
    'Visarga Sandhi': 'visarga-sandhi',
    'Visarga Sandhi (S/s)': 'visarga-sandhi',
    'Sentence Final Visarga': 'vAkyAnta visarga',
    'Anuswāra Sandhi': 'anusvAra-sandhi'
}

def matra_to_baraha(val):
    if val in MATRA_BARAHA_MAP:
        return MATRA_BARAHA_MAP[val]
    return f"{val:g}-mAtrika"

def anga_to_baraha(anga_str):
    if 'Purvanga' in anga_str:
        return 'pUrvA~ggaBUta'
    if 'Paranga' in anga_str:
        return 'parA~ggaBUta'
    if 'Swatantra' in anga_str:
        return 'svatantra'
    return ''

def letter_name_to_baraha(lname):
    """Formats LetterName cleanly into standard Baraha Sanskrit form."""
    if not lname or lname == '-':
        return ''
    s = lname.strip()
    s = s.replace('-kaara', '-kAraH')
    s = s.replace('anuswaara', 'anusvAraH')
    s = s.replace('visarjanIya', 'visarjanIyaH')
    s = s.replace('rePa', 'rePaH')
    s = s.replace('jihwaamUlIya', 'jihvAmUlIyaH')
    s = s.replace('upadhmaanIya', 'upaDmAnIyaH')
    s = s.replace('dwitIya', 'dvitIya')
    s = s.replace('naasikya', 'nAsikya')
    return s

def is_dev_consonant(ch):
    return ('\u0915' <= ch <= '\u0939') or ch == '\u0933'

def is_matra(ch):
    return ch in MATRAS

def convert_to_baraha(dev_text):
    out = []
    n = len(dev_text)
    i = 0
    while i < n:
        ch = dev_text[i]
        next_ch = dev_text[i + 1] if i + 1 < n else ''
        next2_ch = dev_text[i + 2] if i + 2 < n else ''
        next3_ch = dev_text[i + 3] if i + 3 < n else ''

        if ch == 'ँ':
            out.append('~M')
            i += 1
            continue
        if ch == 'ज' and next_ch == '्' and next2_ch == 'ञ':
            out.append('j~j')
            i += 2
            if next3_ch != '्' and not is_matra(next3_ch):
                out.append('a')
            i += 1
            continue
        if ch == 'क' and next_ch == '्' and next2_ch == 'ष':
            out.append('kSh')
            i += 2
            if next3_ch != '्' and not is_matra(next3_ch):
                out.append('a')
            i += 1
            continue
        if ch == 'त' and next_ch == '्' and next2_ch == 'र':
            out.append('tr')
            i += 2
            if next3_ch != '्' and not is_matra(next3_ch):
                out.append('a')
            i += 1
            continue

        if ch in DEV_TO_BARAHA_MAP:
            out.append(DEV_TO_BARAHA_MAP[ch])
            if is_dev_consonant(ch) and next_ch != '्' and not is_matra(next_ch):
                out.append('a')
        else:
            out.append(ch)
        i += 1
    return "".join(out).strip()

def get_base(token):
    if not token:
        return ''
    s = token if isinstance(token, str) else token.get('full', '')
    return re.sub(r'~M|[#q$]', '', s)

def is_vowel(base):
    return base in T_VOWELS

def is_consonant(base):
    return base in T_CONSONANTS

def is_short_vowel(base):
    return base in ['a', 'i', 'u', 'Ru', '~lu']

def is_punctuation(token):
    return bool(token and token.get('full') in ('|', '||'))

def tokenize(text, is_padapata):
    tokens = []
    i = 0
    pada_id = 1
    is_first = True
    t_id = 0
    n = len(text)
    pending_ws = ""

    while i < n:
        if text[i] in (' ', '\n', '\r', '\t'):
            if text[i] == '\n':
                pending_ws += '\n'
            elif text[i] == ' ' and '\n' not in pending_ws:
                pending_ws = ' '
            if is_padapata and text[i] in (' ', '\n'):
                pada_id += 1
            i += 1
            is_first = True
            continue

        if text[i] in ('|', '।', '॥'):
            if is_padapata:
                pada_id += 1
            if text[i] == '॥':
                p = "||"
                i += 1
            else:
                p = "|"
                i += 1
                if i < n and text[i] in ('|', '।'):
                    p = "||"
                    i += 1
            tokens.append({
                'id': t_id, 'full': p, 'base': p, 'type': 'Punctuation',
                'accent': 'None', 'padaId': pada_id, 'isFirst': False,
                'wsBefore': pending_ws if pending_ws else ' '
            })
            pending_ws = ""
            t_id += 1
            is_first = True
            continue

        matched = False
        is_nasal = False
        if text[i:i+2] == '~M':
            is_nasal = True
            i += 2

        for t in ALL_TOKENS:
            if text.startswith(t, i):
                base = t
                i += len(t)
                accents = ''
                acc_type = 'Udatta'
                if base in T_VOWELS:
                    while i < n and text[i] in ('#', 'q', '$'):
                        accents += text[i]
                        if text[i] == 'q':
                            acc_type = 'Anudatta'
                        elif text[i] == '#':
                            acc_type = 'Swarita'
                        elif text[i] == '$':
                            acc_type = 'Deergha Swarita'
                        i += 1
                tok_type = 'Vowel' if base in T_VOWELS else ('Consonant' if base in T_CONSONANTS else 'Modifier')
                tokens.append({
                    'id': t_id,
                    'full': ('~M' if is_nasal else '') + base + accents,
                    'base': base,
                    'type': tok_type,
                    'accent': acc_type,
                    'padaId': pada_id,
                    'isFirst': is_first,
                    'wsBefore': pending_ws
                })
                pending_ws = ""
                t_id += 1
                is_first = False
                matched = True
                break

        if not matched and i < n:
            tokens.append({
                'id': t_id, 'full': text[i], 'base': text[i], 'type': 'Other',
                'accent': 'None', 'padaId': pada_id, 'isFirst': is_first,
                'wsBefore': pending_ws
            })
            pending_ws = ""
            t_id += 1
            i += 1
            is_first = False

    return tokens

# ==========================================
# 2. ALIGNMENT ENGINES (Needleman-Wunsch)
# ==========================================
def align_tokens(seq1, seq2):
    n, m = len(seq1), len(seq2)
    score = [[0] * (m + 1) for _ in range(n + 1)]
    ptr = [[0] * (m + 1) for _ in range(n + 1)]

    for i in range(n + 1):
        score[i][0] = -i
    for j in range(m + 1):
        score[0][j] = -j

    for i in range(1, n + 1):
        s1 = seq1[i - 1]
        for j in range(1, m + 1):
            s2 = seq2[j - 1]
            if s1['full'] == s2['full']:
                val_match = 3
            elif s1['base'] == s2['base']:
                val_match = 2
            elif s1['type'] == s2['type']:
                val_match = 0
            else:
                val_match = -1

            diag = score[i - 1][j - 1] + val_match
            up = score[i - 1][j] - 1
            left = score[i][j - 1] - 1

            if diag >= up and diag >= left:
                score[i][j] = diag
                ptr[i][j] = 1
            elif up >= left:
                score[i][j] = up
                ptr[i][j] = 2
            else:
                score[i][j] = left
                ptr[i][j] = 3

    res = []
    i, j = n, m
    while i > 0 or j > 0:
        if i > 0 and j > 0 and ptr[i][j] == 1:
            res.append({'t1': seq1[i - 1], 't2': seq2[j - 1]})
            i -= 1
            j -= 1
        elif i > 0 and (j == 0 or ptr[i][j] == 2):
            res.append({'t1': seq1[i - 1], 't2': None})
            i -= 1
        else:
            res.append({'t1': None, 't2': seq2[j - 1]})
            j -= 1
    res.reverse()
    return res

def align_tokens_mod(seq1, seq2):
    n, m = len(seq1), len(seq2)
    score = [[0] * (m + 1) for _ in range(n + 1)]
    ptr = [[0] * (m + 1) for _ in range(n + 1)]

    for i in range(n + 1):
        score[i][0] = -i
    for j in range(m + 1):
        score[0][j] = -j

    for i in range(1, n + 1):
        s1 = seq1[i - 1]
        b1 = get_base(s1)
        for j in range(1, m + 1):
            s2 = seq2[j - 1]
            b2 = get_base(s2)
            val_match = 3 if s1['full'] == s2['full'] else (2 if b1 == b2 else -1)

            diag = score[i - 1][j - 1] + val_match
            up = score[i - 1][j] - 1
            left = score[i][j - 1] - 1

            if diag >= up and diag >= left:
                score[i][j] = diag
                ptr[i][j] = 1
            elif up >= left:
                score[i][j] = up
                ptr[i][j] = 2
            else:
                score[i][j] = left
                ptr[i][j] = 3

    res = []
    i, j = n, m
    while i > 0 or j > 0:
        if i > 0 and j > 0 and ptr[i][j] == 1:
            res.append({'orig': seq1[i - 1], 'mod': seq2[j - 1], 'modIdx': j - 1})
            i -= 1
            j -= 1
        elif i > 0 and (j == 0 or ptr[i][j] == 2):
            res.append({'orig': seq1[i - 1], 'mod': None, 'modIdx': -1})
            i -= 1
        else:
            res.append({'orig': None, 'mod': seq2[j - 1], 'modIdx': j - 1})
            j -= 1
    res.reverse()
    return res

# ==========================================
# 3. SWARITA & VIVRUTTI ENGINE
# ==========================================
def classify_swarita_and_vivrutti(align1):
    results = {}
    length = len(align1)
    for i in range(length):
        sam = align1[i]['t2']
        if not sam:
            continue
        pad = align1[i]['t1']
        res = {'swType': '', 'swReason': '', 'vivType': '', 'vivPause': 0.0}

        if sam['type'] == 'Vowel' and sam['accent'] in ('Swarita', 'Deergha Swarita'):
            prev_sam_vowel = None
            for k in range(i - 1, -1, -1):
                if align1[k]['t2'] and align1[k]['t2']['type'] == 'Vowel':
                    prev_sam_vowel = align1[k]['t2']
                    break

            prev_pad_vowel = None
            prev_pad_idx = -1
            for k in range(i - 1, -1, -1):
                if align1[k]['t1'] and align1[k]['t1']['type'] == 'Vowel':
                    prev_pad_vowel = align1[k]['t1']
                    prev_pad_idx = k
                    break

            has_yv = False
            for k in range(i - 1, -1, -1):
                if not align1[k]['t2'] or align1[k]['t2']['type'] == 'Vowel':
                    break
                if get_base(align1[k]['t2']) in ('y', 'v'):
                    has_yv = True

            if (prev_pad_vowel and prev_pad_vowel['base'] in ('i', 'I', 'u', 'U')
                    and prev_pad_vowel['accent'] == 'Udatta'
                    and (not align1[prev_pad_idx]['t2'] or align1[prev_pad_idx]['t2']['type'] != 'Vowel')
                    and pad and pad['accent'] == 'Anudatta'):
                res['swType'] = "Kṣaipra"
                res['swReason'] = "Udātta i/ī/u/ū turned into y/v before an anudātta initial vowel."
            elif has_yv and (not prev_sam_vowel or prev_sam_vowel['accent'] != 'Udatta'):
                res['swType'] = "Nitya / Jātya"
                res['swReason'] = "Syllable contains y/v and has no preceding Udātta."
            elif sam['base'] in ('E', 'O'):
                next_pad_v = None
                for k in range(i + 1, length):
                    if align1[k]['t1'] and align1[k]['t1']['type'] == 'Vowel':
                        next_pad_v = align1[k]['t1']
                        break
                if (next_pad_v and next_pad_v['base'] == 'a' and next_pad_v['accent'] == 'Anudatta'
                        and pad and pad['accent'] == 'Udatta'):
                    res['swType'] = "Abhinihata"
                    res['swReason'] = "Udātta e/o was followed by anudātta 'a' (a-loss)."

            imm_prev_sam = None
            for k in range(i - 1, -1, -1):
                if align1[k]['t2'] and not is_punctuation(align1[k]['t2']):
                    imm_prev_sam = align1[k]['t2']
                    break

            imm_prev_pad = None
            for k in range(i - 1, -1, -1):
                if align1[k]['t1'] and not is_punctuation(align1[k]['t1']):
                    imm_prev_pad = align1[k]['t1']
                    break

            if not res['swType'] and prev_pad_vowel and pad and prev_pad_vowel['padaId'] != pad['padaId']:
                if not align1[prev_pad_idx]['t2']:
                    res['swType'] = "Praśliṣṭa"
                    res['swReason'] = "Swarita produced by contraction of two Padapata vowels."
                elif (
                    imm_prev_sam and imm_prev_sam['type'] == 'Vowel' and imm_prev_sam['accent'] == 'Udatta'
                    and pad['accent'] == 'Anudatta'
                    and imm_prev_pad and imm_prev_pad['type'] == 'Vowel' and imm_prev_pad['accent'] == 'Udatta'
                ):
                    res['swType'] = "Pādavṛtta"
                    res['swReason'] = "Vivrutti (hiatus): Udātta vowel immediately followed by Swarita vowel (Anudātta in Padapata) across pada boundary."

            if not res['swType'] and prev_pad_vowel and prev_pad_vowel['accent'] == 'Udatta':
                if pad and pad['padaId'] != prev_pad_vowel['padaId']:
                    res['swType'] = "Prātihata"
                    res['swReason'] = "Preceding Udātta belongs to another pada."
                elif pad and pad['padaId'] == prev_pad_vowel['padaId']:
                    res['swType'] = "Tairovyañjana"
                    res['swReason'] = "Preceding Udātta in same pada, consonant intervened."

        if sam['type'] == 'Vowel':
            v2_row = None
            next_sam_idx = -1
            for k in range(i + 1, length):
                if align1[k]['t2']:
                    if is_punctuation(align1[k]['t2']) or align1[k]['t2']['type'] == 'Consonant':
                        break
                    if align1[k]['t2']['type'] == 'Vowel':
                        v2_row = align1[k]
                        next_sam_idx = k
                        break

            if v2_row:
                v1_s = is_short_vowel(sam['base'])
                v2_s = is_short_vowel(v2_row['t2']['base'])
                has_visarga = any(
                    align1[k]['t1'] and align1[k]['t1']['base'] == 'H'
                    for k in range(i + 1, next_sam_idx)
                )
                if v1_s and v2_s:
                    res['vivType'] = "Pākavatī"
                    res['vivPause'] = 0.75
                elif v1_s and not v2_s:
                    res['vivType'] = "Vatsānusṛti"
                    res['vivPause'] = 1.0
                elif not v1_s and v2_s:
                    res['vivType'] = "Vatsānusāriṇī"
                    res['vivPause'] = 1.0
                else:
                    if sam['base'] != v2_row['t2']['base']:
                        res['vivType'] = "Vaiśeṣikā"
                        res['vivPause'] = 1.0
                    else:
                        p1_u = bool(pad and pad['accent'] == 'Udatta')
                        p2_a = bool(v2_row['t1'] and v2_row['t1']['accent'] == 'Anudatta')
                        s2_sw = (v2_row['t2']['accent'] == 'Swarita')
                        if has_visarga:
                            res['vivType'] = "Madhyamā" if (p1_u and p2_a and s2_sw) else "Savarṇa Dīrghī"
                            res['vivPause'] = 1.0
                        else:
                            res['vivType'] = "Pipīlikā" if (p1_u and p2_a and s2_sw) else "Ubhaya Dīrghī"
                            res['vivPause'] = 0.25 if res['vivType'] == "Pipīlikā" else 1.0

        if res['swType'] or res['vivType']:
            results[sam['id']] = res
    return results

# ==========================================
# 4. UNIFIED SINGLE-PASS ABHINIDHĀNA, DOUBLING, YAMA & SANDHI ENGINE
# ==========================================
def find_next_l(tokens, idx):
    for i in range(idx + 1, len(tokens)):
        if not is_punctuation(tokens[i]):
            return {'idx': i, 't': tokens[i]}
    return None

def find_prev_l(tokens, idx):
    for i in range(idx - 1, -1, -1):
        if not is_punctuation(tokens[i]):
            return {'idx': i, 't': tokens[i]}
    return None

def apply_doubling(orig_tokens):
    """
    Single-pass Phonetic Insertion & Sandhi engine:
      1. ABHINIDHĀNA ĀGAMA (Applied FIRST, before doubling):
         - Spirants ('S', 'Sh', 's') followed by a stop consonant -> insert 1st stop of that varga
           (e.g., viShNu -> viShTNu; spirant is NOT doubled because it is now followed by a 1st stop).
         - Visarga ('H') before 'k'/'K' -> insert 'k'; before 'p'/'P' -> insert 'p'.
      2. DWITWA / PŪRVĀGAMA Doubling rules.
      3. Deduplication after 'r' if input already had doubling (e.g., rmmm -> rmm, rShShShya -> rShShya).
      4. YAMA insertion (non-nasal stop before 5th stop -> nasalised stop inserted before 5th stop).
      5. Daṇḍa-strict Sentence Final Visarga ('|' or '||'), Visarga Sandhi (S/s, k/K, p/P), and Anuswāra Sandhi.
    """
    mod = copy.deepcopy(orig_tokens)

    # STEP 1: ABHINIDHĀNA ĀGAMA (Applied BEFORE doubling)
    a_idx = 0
    while a_idx < len(mod):
        t = mod[a_idx]
        base = get_base(t)
        imm_next = mod[a_idx + 1] if a_idx + 1 < len(mod) else None

        if imm_next and not is_punctuation(imm_next):
            n_base = get_base(imm_next)
            ins_abhi = None

            if base in ('S', 'Sh', 's') and n_base in VARGA_MAP:
                ins_abhi = VARGA_GROUPS[VARGA_MAP[n_base]['g']][0]
            elif base == 'H' and n_base in ('k', 'K'):
                ins_abhi = 'k'
            elif base == 'H' and n_base in ('p', 'P'):
                ins_abhi = 'p'

            if ins_abhi:
                mod.insert(a_idx + 1, {
                    'id': -1, 'full': ins_abhi, 'base': ins_abhi, 'type': 'Consonant',
                    'accent': 'None', 'padaId': t.get('padaId'), 'isInserted': True,
                    'insertType': 'Abhinidhāna Āgama', 'wsBefore': ''
                })
                a_idx += 2
                continue
        a_idx += 1

    # STEP 2: DWITWA / PŪRVĀGAMA DOUBLING RULES
    for i in range(len(mod) - 1, -1, -1):
        t_c1 = mod[i]
        b_c1 = get_base(t_c1)
        if b_c1 not in T_CONSONANTS:
            continue
        prev = find_prev_l(mod, i)
        next1 = find_next_l(mod, i)
        if not prev or not is_vowel(get_base(prev['t'])):
            continue
        if not next1 or not is_consonant(get_base(next1['t'])):
            continue
        b_c2 = get_base(next1['t'])
        next2 = find_next_l(mod, next1['idx'])
        if not next2:
            continue

        if b_c1 in ('H', 'M'):
            continue
        if b_c1 == 'n' and b_c2 == 'v' and t_c1.get('padaId') != next1['t'].get('padaId'):
            if not (is_short_vowel(get_base(prev['t'])) and is_vowel(get_base(next2['t']))):
                continue

        ins_base = None
        ins_idx = -1
        tag = 'Dwitwa'
        if b_c1 == 'r':
            if b_c2 in ('S', 'Sh', 's', 'h') and is_vowel(get_base(next2['t'])):
                pass
            else:
                ins_base = b_c2
                ins_idx = next1['idx']
        elif b_c1 in ('l', 'v'):
            if b_c2 in VARGA_MAP:
                ins_base = b_c2
                ins_idx = next1['idx']
            else:
                ins_base = b_c1
                ins_idx = i
        else:
            if b_c1 == b_c2:
                continue
            if b_c1 in VARGA_MAP and b_c2 in VARGA_MAP and VARGA_MAP[b_c1]['g'] == VARGA_MAP[b_c2]['g']:
                if VARGA_MAP[b_c2]['p'] == 5:
                    ins_base = b_c1
                    ins_idx = i
            elif b_c1 in ('S', 'Sh', 's', 'h') and b_c2 in VARGA_MAP and VARGA_MAP[b_c2]['p'] == 1:
                # Spirant followed by a 1st stop (including Abhinidhāna insertion) is NOT doubled
                pass
            else:
                ins_base = b_c1
                ins_idx = i

        if ins_base:
            if ins_base in VARGA_MAP:
                if VARGA_MAP[ins_base]['p'] == 2:
                    ins_base = VARGA_GROUPS[VARGA_MAP[ins_base]['g']][0]
                    tag = 'Pūrvāgama'
                elif VARGA_MAP[ins_base]['p'] == 4:
                    ins_base = VARGA_GROUPS[VARGA_MAP[ins_base]['g']][2]
                    tag = 'Pūrvāgama'
            target_ws = mod[ins_idx].get('wsBefore', '')
            mod[ins_idx]['wsBefore'] = ''
            mod.insert(ins_idx, {
                'id': -1, 'full': ins_base, 'base': ins_base, 'type': 'Consonant',
                'accent': 'None', 'padaId': t_c1.get('padaId'), 'isInserted': True,
                'insertType': tag, 'wsBefore': target_ws
            })

    # STEP 3: DEDUPLICATION AFTER 'r' if input text already had doubling applied
    j = 0
    while j < len(mod) - 3:
        if get_base(mod[j]) == 'r':
            b1 = get_base(mod[j + 1])
            b2 = get_base(mod[j + 2])
            b3 = get_base(mod[j + 3])
            if is_consonant(b1) and b1 == b2 == b3:
                ws_keep = mod[j + 1].get('wsBefore', '')
                mod.pop(j + 1)
                if ws_keep and not mod[j + 1].get('wsBefore'):
                    mod[j + 1]['wsBefore'] = ws_keep
                continue
        j += 1

    # STEP 4: YAMA, VISARGA SANDHI & ANUSWĀRA SANDHI
    i = 0
    while i < len(mod):
        t = mod[i]
        base = get_base(t)
        nxt = find_next_l(mod, i)
        n_base = get_base(nxt['t']) if nxt else None

        # YAMA: Non-nasal stop followed by 5th stop -> insert nasalised non-nasal stop before 5th stop
        if base in VARGA_MAP and VARGA_MAP[base]['p'] != 5 and n_base and n_base in VARGA_MAP and VARGA_MAP[n_base]['p'] == 5:
            mod.insert(nxt['idx'], {
                'id': -1, 'full': "~M" + base, 'base': "~M" + base, 'type': 'Consonant',
                'accent': 'None', 'isInserted': True, 'insertType': 'Yama', 'wsBefore': ''
            })
            i += 2
            continue

        if base == 'H':
            imm_next = mod[i + 1] if i + 1 < len(mod) else None
            # SENTENCE FINAL VISARGA: Triggered ONLY when immediately followed by '|' or '||'
            if is_punctuation(imm_next):
                prev = find_prev_l(mod, i)
                if prev and is_vowel(get_base(prev['t'])):
                    p_b = get_base(prev['t'])
                    if p_b in ('a', 'A'):
                        mod[i]['full'] = mod[i]['base'] = 'ha'
                    elif p_b in ('i', 'I', 'ai'):
                        mod[i]['full'] = mod[i]['base'] = 'hi'
                    elif p_b in ('u', 'U', 'au', 'Au'):
                        mod[i]['full'] = mod[i]['base'] = 'hu'
                    elif p_b == 'E':
                        mod[i]['full'] = mod[i]['base'] = 'hE'
                    elif p_b == 'O':
                        mod[i]['full'] = mod[i]['base'] = 'hO'
                    mod[i]['insertType'] = 'Sentence Final Visarga'
            # VISARGA SANDHI: Only when NOT followed by a danda ('|' or '||')
            elif n_base in ('S', 's'):
                mod[i]['full'] = mod[i]['base'] = n_base
                mod[i]['type'] = 'Consonant'
                mod[i]['insertType'] = 'Visarga Sandhi (S/s)'
                if nxt['t'].get('wsBefore') == ' ':
                    nxt['t']['wsBefore'] = ''
            elif n_base in ('k', 'K'):
                mod[i]['full'] = mod[i]['base'] = 'h'
                mod[i]['insertType'] = 'Visarga Sandhi'
            elif n_base in ('p', 'P'):
                mod[i]['full'] = mod[i]['base'] = '%'
                mod[i]['insertType'] = 'Visarga Sandhi'

        if base == 'M' and n_base:
            if n_base in VARGA_MAP:
                mod[i]['full'] = mod[i]['base'] = VARGA_GROUPS[VARGA_MAP[n_base]['g']][4]
                mod[i]['insertType'] = 'Anuswāra Sandhi'
            elif n_base in ('y', 'l', 'v'):
                mod.insert(nxt['idx'], {
                    'id': -1, 'full': "~M" + n_base, 'base': "~M" + n_base, 'type': 'Consonant',
                    'accent': 'None', 'isInserted': True, 'insertType': 'Anunāsika Āgama', 'wsBefore': ''
                })
            elif n_base in ('S', 'Sh', 's', 'h'):
                next2 = find_next_l(mod, nxt['idx'])
                if next2 and is_vowel(get_base(next2['t'])):
                    mod[i]['full'] = mod[i]['base'] = 'gM'
                    mod[i]['insertType'] = 'Anuswāra Sandhi'
                elif next2 and is_consonant(get_base(next2['t'])):
                    prev = find_prev_l(mod, i)
                    if prev and not is_short_vowel(get_base(prev['t'])):
                        mod[i]['full'] = mod[i]['base'] = 'g'
                        mod[i]['insertType'] = 'Anuswāra Sandhi'
                    elif prev and is_short_vowel(get_base(prev['t'])):
                        mod[i]['full'] = mod[i]['base'] = 'gg'
                        mod[i]['insertType'] = 'Anuswāra Sandhi'
        i += 1
    return mod

# ==========================================
# 5. ANGA, ACCENTS, VIKRAMA & MATRA
# ==========================================
def classify_anga(mod_tokens):
    anga_map = [''] * len(mod_tokens)
    current_cluster = []
    prev_vowel_idx = -1

    for i in range(len(mod_tokens) + 1):
        token = mod_tokens[i] if i < len(mod_tokens) else None
        base = get_base(token)
        if token and base in SPECIAL_BASES:
            anga_map[i] = 'Purvanga (पूर्वाङ्ग)'
            continue

        if token and (is_consonant(base) or base in ('M', 'H') or token['full'].startswith('~M')):
            current_cluster.append({'index': i, 'token': token, 'base': base})
        elif not token or is_vowel(base) or is_punctuation(token):
            next_vowel_idx = -1
            if token and is_vowel(base):
                next_vowel_idx = i
            elif token and is_punctuation(token):
                is_end = False
                for k in range(i, len(mod_tokens)):
                    if is_punctuation(mod_tokens[k]):
                        is_end = True
                        break
                    if is_vowel(get_base(mod_tokens[k])):
                        next_vowel_idx = k
                        break
                if is_end:
                    next_vowel_idx = -1

            if current_cluster:
                is_eos = (next_vowel_idx == -1)
                for c in current_cluster:
                    anga_map[c['index']] = 'Purvanga (पूर्वाङ्ग)'
                if not is_eos:
                    true_cons = [c for c in current_cluster if c['base'] not in ('M', 'H') and not c['token']['full'].startswith('~M')]
                    if true_cons:
                        anga_map[true_cons[-1]['index']] = 'Paranga (पराङ्ग)'
                        if len(true_cons) > 1:
                            last_t = true_cons[-1]
                            prev_t = true_cons[-2]
                            if last_t['base'] in ('y', 'r', 'l', 'v') and prev_t['base'] != last_t['base']:
                                anga_map[prev_t['index']] = 'Paranga (पराङ्ग)'
                        for k in range(len(true_cons) - 1, 0, -1):
                            c = true_cons[k]
                            p = true_cons[k - 1]
                            if 'Paranga' in anga_map[c['index']] and c['base'] in ('S', 'Sh', 's', 'h') and p['base'] in VARGA_MAP:
                                anga_map[p['index']] = 'Paranga (पराङ्ग)'

                for c in current_cluster:
                    if c['base'] in ('M', 'H'):
                        anga_map[c['index']] = 'Purvanga (पूर्वाङ्ग)'
                    elif c['token']['full'].startswith('~M') and c['base'] != 'M':
                        anga_map[c['index']] = 'Paranga (पराङ्ग)'

                for k in range(len(current_cluster) - 1):
                    c = current_cluster[k]
                    n = current_cluster[k + 1]
                    if c['base'] in ('r', 'l') and n['base'] in ('S', 'Sh', 's', 'h'):
                        p_v = mod_tokens[prev_vowel_idx] if prev_vowel_idx != -1 else None
                        n_v = mod_tokens[next_vowel_idx] if next_vowel_idx != -1 else None
                        if p_v and n_v and is_short_vowel(get_base(p_v)) and ('#' in p_v['full'] or '$' in p_v['full']):
                            if 'q' in n_v['full']:
                                anga_map[c['index']] = 'Swatantra (स्वतन्त्र)'
                            elif not any(m in n_v['full'] for m in ('q', '#', '$')):
                                anga_map[c['index']] = 'Paranga (पराङ्ग)'
                current_cluster = []

            if token and is_vowel(base):
                prev_vowel_idx = i
            elif token and is_punctuation(token):
                prev_vowel_idx = -1
    return anga_map

def calculate_accents(master_data, mod_tokens, orig_to_pad):
    accents = [''] * len(mod_tokens)
    owner_vowel_idx = [-1] * len(mod_tokens)

    # Pass 1: Identify explicitly marked vowels in Samhita (Swarita, Deergha Swarita, Anudatta)
    for row in master_data:
        m_idx = row['modIdx']
        if m_idx != -1 and row['mod'] and is_vowel(get_base(row['mod'])):
            f = row['mod']['full']
            if '#' in f:
                accents[m_idx] = 'Swarita'
            elif '$' in f:
                accents[m_idx] = 'Deergha Swarita'
            elif 'q' in f:
                accents[m_idx] = 'Anudatta'
            owner_vowel_idx[m_idx] = m_idx

    # Pass 2: Contextual Samhita rule for unmarked vowels (Pracaya vs. Udatta)
    # An unmarked vowel (or contiguous sequence of unmarked vowels) is Pracaya if and only if:
    #   - The vowel immediately preceding the unmarked sequence in the sentence is Swarita ('#' or '$')
    #     (i.e. marked '#'/'$' or unmarked after '#', never Anudatta 'q' or start of sentence), AND
    #   - The vowel immediately following the unmarked sequence in the sentence is NOT Swarita ('#' or '$')
    #     (i.e. marked with Anudatta 'q' or sentence ends without a following Swarita).
    # Otherwise, the unmarked vowel is Udatta.
    sentence_vowels = []
    for i in range(len(mod_tokens) + 1):
        tok = mod_tokens[i] if i < len(mod_tokens) else None
        if not tok or is_punctuation(tok):
            m = len(sentence_vowels)
            idx = 0
            while idx < m:
                v_i = sentence_vowels[idx]
                if accents[v_i] == '':
                    end_idx = idx
                    while end_idx < m and accents[sentence_vowels[end_idx]] == '':
                        end_idx += 1

                    prev_acc = accents[sentence_vowels[idx - 1]] if idx > 0 else None
                    next_acc = accents[sentence_vowels[end_idx]] if end_idx < m else None

                    is_pracaya = (
                        prev_acc in ('Swarita', 'Deergha Swarita')
                        and next_acc not in ('Swarita', 'Deergha Swarita')
                    )
                    resolved_acc = 'Pracaya' if is_pracaya else 'Udatta'
                    for k in range(idx, end_idx):
                        accents[sentence_vowels[k]] = resolved_acc
                    idx = end_idx
                else:
                    idx += 1
            sentence_vowels = []
        elif is_vowel(get_base(tok)):
            sentence_vowels.append(i)

    # Pass 3: Propagate vowel accents to consonants via Anga (Purvanga / Paranga / Swatantra)
    for row in master_data:
        m_idx = row['modIdx']
        if m_idx != -1 and row['mod']:
            b = get_base(row['mod'])
            if is_consonant(b) or b in ('M', 'H') or b in SPECIAL_BASES or row['mod']['full'].startswith('~M'):
                anga = row['anga'] or ''
                target_idx = -1
                if 'Purvanga' in anga or 'Swatantra' in anga:
                    for k in range(m_idx - 1, -1, -1):
                        if is_vowel(get_base(mod_tokens[k])):
                            target_idx = k
                            break
                elif 'Paranga' in anga:
                    for k in range(m_idx + 1, len(mod_tokens)):
                        if is_vowel(get_base(mod_tokens[k])):
                            target_idx = k
                            break
                if target_idx != -1:
                    accents[m_idx] = accents[target_idx]
                    owner_vowel_idx[m_idx] = target_idx
    return accents, owner_vowel_idx

def classify_anudatta(mod_tokens, accents):
    anudatta_types = [''] * len(mod_tokens)
    sentence_vowels = []
    for i in range(len(mod_tokens) + 1):
        t = mod_tokens[i] if i < len(mod_tokens) else None
        if not t or is_punctuation(t):
            for k in range(len(sentence_vowels)):
                mod_i = sentence_vowels[k]
                if accents[mod_i] == 'Anudatta':
                    is_vikrama = False
                    if 0 < k < len(sentence_vowels) - 1:
                        prev_a = accents[sentence_vowels[k - 1]]
                        next_a = accents[sentence_vowels[k + 1]]
                        if prev_a not in ('Anudatta', 'Pracaya') and next_a not in ('Anudatta', 'Pracaya'):
                            is_vikrama = True
                    is_l = not is_short_vowel(get_base(mod_tokens[mod_i]))
                    anudatta_types[mod_i] = (
                        ('Vikrama Deergha' if is_l else 'Vikrama Hraswa')
                        if is_vikrama else ('Deergha Anudatta' if is_l else 'Hraswa Anudatta')
                    )
            sentence_vowels = []
        elif is_vowel(get_base(t)):
            sentence_vowels.append(i)
    return anudatta_types

def calculate_matra(mod_tokens, master_data, vivrutti_map):
    lm_array = [0.0] * len(mod_tokens)
    vm_array = [0.0] * len(mod_tokens)
    viv_flags = [False] * len(mod_tokens)

    mod_idx_to_sam_id = {}
    for r in master_data:
        if r['modIdx'] != -1 and r['sam']:
            mod_idx_to_sam_id[r['modIdx']] = r['sam']['id']

    for i in range(len(mod_tokens)):
        t = mod_tokens[i]
        b = get_base(t)
        prev = find_prev_l(mod_tokens, i)
        nxt = find_next_l(mod_tokens, i)
        if is_punctuation(t) or t.get('type') == 'Other':
            continue

        # A. LETTER MATRA
        if is_vowel(b):
            lm_array[i] = 1.0 if is_short_vowel(b) else 2.0
        else:
            is_final = (nxt is None)
            next_ks = False
            if nxt and nxt['idx'] + 1 < len(mod_tokens):
                n2 = find_next_l(mod_tokens, nxt['idx'])
                if n2:
                    combined = get_base(nxt['t']) + get_base(n2['t'])
                    if combined in ('ks', 'ths', 'kSh', 'thSh', 'Ks', 'KSh'):
                        next_ks = True

            if is_final and b in ('~g', '~j', 'N', 'n', 'm'):
                lm_array[i] = 2.0 if (prev and is_short_vowel(get_base(prev['t']))) else 1.0
            elif b in ('r', 'l') and nxt and get_base(nxt['t']) in ('S', 'Sh', 's', 'h'):
                lm_array[i] = 0.5
            elif b in ('n', '~g') and nxt and get_base(nxt['t']) in ('y', 'v'):
                lm_array[i] = 0.5
            elif b in ('n', '~g') and prev and is_short_vowel(get_base(prev['t'])) and next_ks:
                lm_array[i] = 2.0
            elif b == 'n' and prev and is_short_vowel(get_base(prev['t'])) and nxt and get_base(nxt['t']) == 'h':
                n2 = find_next_l(mod_tokens, nxt['idx'])
                lm_array[i] = 2.0 if (n2 and is_consonant(get_base(n2['t']))) else 0.25
            elif nxt and is_consonant(get_base(nxt['t'])):
                lm_array[i] = 0.25
            else:
                lm_array[i] = 0.5

        # B. VIRAMA MATRA
        v_pause = 0.0
        orig_sam_id = mod_idx_to_sam_id.get(i)
        if orig_sam_id is not None and orig_sam_id in vivrutti_map and vivrutti_map[orig_sam_id]['vivPause']:
            v_pause = float(vivrutti_map[orig_sam_id]['vivPause'])
            viv_flags[i] = True

        if v_pause == 0.0:
            if is_vowel(b) and b in ('u', 'O', 'au') and nxt and is_consonant(get_base(nxt['t'])):
                n2 = find_next_l(mod_tokens, nxt['idx'])
                if n2 and get_base(n2['t']) == 'au':
                    v_pause = 0.5
            if is_vowel(b) and b in ('u', 'O', 'au') and nxt and get_base(nxt['t']) == 'v':
                n2 = find_next_l(mod_tokens, nxt['idx'])
                if n2 and get_base(n2['t']) in ('u', 'O', 'au'):
                    v_pause = 0.5

            if v_pause == 0.0 and is_vowel(b):
                if nxt and is_consonant(get_base(nxt['t'])):
                    n2 = find_next_l(mod_tokens, nxt['idx'])
                    v_pause = 0.5 if (n2 and is_consonant(get_base(n2['t']))) else 0.25
                else:
                    v_pause = 0.25

            if b in ('n', '~g') and nxt and get_base(nxt['t']) in ('y', 'v', 'h'):
                v_pause = 0.25

        vm_array[i] = v_pause

    return {'lm': lm_array, 'vm': vm_array, 'viv': viv_flags}

# ==========================================
# 6. ENHANCED BARAHA & BRACKETED GROUPED GENERATORS (Yama & Abhinidhāna Preserved)
# ==========================================
def normalize_accent_group(acc):
    if acc in ('Swarita', 'Deergha Swarita'):
        return 'Swarita'
    if acc == 'Anudatta':
        return 'Anudatta'
    return 'Udatta_Pracaya'

def apply_display_enhancements_line(line_tokens):
    """Applies all Enhanced_Modified_Samhita_Baraha transformations to one line (preserving Abhinidhāna & Yama)."""
    parts = []
    n = len(line_tokens)
    for idx, t in enumerate(line_tokens):
        ws = t.get('wsBefore', '')
        if idx > 0 and ws:
            parts.append(ws.replace('\n', ''))

        tok_str = t['full']
        base = get_base(t)

        next_tok = line_tokens[idx + 1] if idx + 1 < n else None
        next_l = find_next_l(line_tokens, idx)

        # Rule 1: 1st stop ('k', 'c', 'T', 't', 'p') before spirant ('S', 'Sh', 's', 'h') -> 2nd stop
        if base in FIRST_TO_SECOND_STOP and next_l and get_base(next_l['t']) in ('S', 'Sh', 's', 'h'):
            repl_stop = FIRST_TO_SECOND_STOP[base]
            prefix = '~M' if tok_str.startswith('~M') else ''
            acc_suffix = ''.join(ch for ch in tok_str if ch in ('#', 'q', '$'))
            tok_str = prefix + repl_stop + acc_suffix
            base = repl_stop

        if base == 'r':
            immediately_followed_by_vowel = bool(
                next_tok and not next_tok.get('wsBefore') and is_vowel(get_base(next_tok))
            )
            if not immediately_followed_by_vowel:
                tok_str = tok_str + '^'

        parts.append(tok_str)

    raw_str = "".join(parts).strip()
    enhanced_str = re.sub(r'm(?=[ ])', 'M', raw_str)
    enhanced_str = re.sub(
        r'g([#q$]*)g([#q$]*M?[#q$]*\s*(?:Sh|S|s|h))',
        r'g\1\2',
        enhanced_str
    )
    enhanced_str = re.sub(r'H\s*S(?![h])', 'SS', enhanced_str)
    enhanced_str = re.sub(r'H\s*s', 'ss', enhanced_str)

    return enhanced_str

def apply_grouped_enhancements_line(line_tokens, line_accents, line_viv_flags):
    """Applies Bracketed Accent Grouping ({Swarita}, [Anudatta], (Udatta/Pracaya)) & '_' Vivrutti (preserving Abhinidhāna & Yama)."""
    n = len(line_tokens)
    filtered_items = []

    for idx, t in enumerate(line_tokens):
        tok_str = t['full']
        base = get_base(t)

        next_tok = line_tokens[idx + 1] if idx + 1 < n else None
        next_l = find_next_l(line_tokens, idx)

        if base in FIRST_TO_SECOND_STOP and next_l and get_base(next_l['t']) in ('S', 'Sh', 's', 'h'):
            repl_stop = FIRST_TO_SECOND_STOP[base]
            prefix = '~M' if tok_str.startswith('~M') else ''
            acc_suffix = ''.join(ch for ch in tok_str if ch in ('#', 'q', '$'))
            tok_str = prefix + repl_stop + acc_suffix
            base = repl_stop

        if base == 'r':
            immediately_followed_by_vowel = bool(
                next_tok and not next_tok.get('wsBefore') and is_vowel(get_base(next_tok))
            )
            if not immediately_followed_by_vowel:
                tok_str = tok_str + '^'

        if base == 'm' and next_tok and ' ' in next_tok.get('wsBefore', ''):
            tok_str = re.sub(r'm', 'M', tok_str, count=1)

        if tok_str == 'gg' and next_l and get_base(next_l['t']) in ('S', 'Sh', 's', 'h'):
            tok_str = 'g'

        filtered_items.append({
            'orig_idx': idx,
            'token': t,
            'str': tok_str,
            'base': base,
            'is_punct': is_punctuation(t) or t.get('type') == 'Other',
            'acc_group': normalize_accent_group(line_accents[idx]) if idx < len(line_accents) else 'Udatta_Pracaya',
            'is_vivrutti': bool(line_viv_flags[idx]) if idx < len(line_viv_flags) else False
        })

    dedup_items = []
    k = 0
    m_len = len(filtered_items)
    while k < m_len:
        curr = filtered_items[k]
        if curr['base'] == 'g' and k + 1 < m_len and filtered_items[k + 1]['base'] == 'g':
            look_idx = k + 2
            if look_idx < m_len and filtered_items[look_idx]['base'] == 'M':
                look_idx += 1
            if look_idx < m_len and filtered_items[look_idx]['base'] in ('S', 'Sh', 's', 'h'):
                dedup_items.append(curr)
                k += 2
                continue
        dedup_items.append(curr)
        k += 1

    out_parts = []
    current_group_acc = None
    current_group_chars = []
    pending_vivrutti = False

    def flush_current_group():
        nonlocal current_group_acc, current_group_chars
        if current_group_acc is not None and current_group_chars:
            open_b, close_b = ACCENT_BRACKETS.get(current_group_acc, ('(', ')'))
            out_parts.append(f"{open_b}{''.join(current_group_chars)}{close_b}")
        current_group_acc = None
        current_group_chars = []

    for item in dedup_items:
        if item['is_punct']:
            flush_current_group()
            out_parts.append(' ' + item['str'])
            pending_vivrutti = False
        else:
            curr_acc = item['acc_group']
            if current_group_acc is None:
                if pending_vivrutti and is_vowel(item['base']):
                    out_parts.append('_')
                    pending_vivrutti = False
                current_group_acc = curr_acc
                current_group_chars.append(item['str'])
            elif curr_acc == current_group_acc:
                if pending_vivrutti and is_vowel(item['base']):
                    current_group_chars.append('_')
                    pending_vivrutti = False
                current_group_chars.append(item['str'])
            else:
                flush_current_group()
                if pending_vivrutti and is_vowel(item['base']):
                    out_parts.append('_')
                    pending_vivrutti = False
                current_group_acc = curr_acc
                current_group_chars.append(item['str'])

            if item['is_vivrutti']:
                pending_vivrutti = True

    flush_current_group()
    return "".join(out_parts).strip()

def build_multiline_enhanced_and_grouped(mod_tokens, accents, matras):
    """
    Splits the already-doubled mod_tokens by their original Samhita line breaks,
    applies the Enhanced & Grouped transformations per line,
    and appends each line's exact Mātrā duration in brackets.
    """
    lines_of_indices = [[]]
    for idx, tok in enumerate(mod_tokens):
        ws = tok.get('wsBefore', '')
        nl_count = ws.count('\n')
        if idx > 0 and nl_count > 0:
            for _ in range(nl_count):
                lines_of_indices.append([])
        lines_of_indices[-1].append(idx)

    enh_lines = []
    grp_lines = []

    for line_idxs in lines_of_indices:
        if not line_idxs:
            enh_lines.append("")
            grp_lines.append("")
            continue
        l_toks = [mod_tokens[i] for i in line_idxs]
        l_accs = [accents[i] for i in line_idxs]
        l_vivs = [matras['viv'][i] for i in line_idxs]
        l_total = sum(matras['lm'][i] + matras['vm'][i] for i in line_idxs)

        enh_str = apply_display_enhancements_line(l_toks)
        grp_str = apply_grouped_enhancements_line(l_toks, l_accs, l_vivs)

        enh_lines.append(f"{enh_str} [{l_total:g}]")
        grp_lines.append(f"{grp_str} [{l_total:g}]")

    return "\n".join(enh_lines), "\n".join(grp_lines)

# ==========================================
# 7. CONTEXTUAL LETTER & ACCENT DB RESOLVER
# ==========================================
def resolve_letter_db(mod_idx, mod_tokens, sam_token, override_base=None):
    if mod_idx == -1 or mod_idx >= len(mod_tokens):
        return '-', '-'
    tok = mod_tokens[mod_idx]
    if is_punctuation(tok):
        return '-', '-'

    raw_no_acc = override_base if override_base else re.sub(r'[#q$]', '', tok['full'])
    base = override_base if override_base else get_base(tok)
    ins_type = tok.get('insertType', '')

    prev_info = find_prev_l(mod_tokens, mod_idx)
    next_info = find_next_l(mod_tokens, mod_idx)
    prev_base = get_base(prev_info['t']) if prev_info else ''
    next_base = get_base(next_info['t']) if next_info else ''

    if raw_no_acc.startswith('~M') and len(raw_no_acc) > 2:
        for entry in LETTER_DB:
            if entry['Letter'].strip() == raw_no_acc:
                ln = entry['LetterName'].strip()
                return ln, entry['AksharaGadyam'].strip()
        raw_no_acc = base

    if raw_no_acc in ('gM', 'gg') or (raw_no_acc == 'g' and 'Anuswāra' in ins_type):
        ln = 'sagatwa anuswaara'
        return ln, LETTER_BY_NAME.get(ln, '')

    if raw_no_acc == '%':
        ln = 'upadhmaanIya'
        return ln, LETTER_BY_NAME.get(ln, '')

    if raw_no_acc in ('ha', 'hi', 'hu', 'hE', 'hO') and 'Visarga' in ins_type:
        ln = 'visarjanIya'
        return ln, LETTER_BY_NAME.get(ln, '')

    if raw_no_acc == 'E':
        immediately_prev = mod_tokens[mod_idx - 1] if mod_idx > 0 else None
        is_attached = bool(
            immediately_prev and not is_punctuation(immediately_prev)
            and not tok.get('wsBefore') and is_consonant(get_base(immediately_prev))
        )
        ln = 'savya~jjana E-kaara' if is_attached else 'E-kaara'
        return ln, LETTER_BY_NAME.get(ln, '')

    if raw_no_acc == 'v':
        ln = 'bahirOShTha va-kaara' if prev_base in ('u', 'U') else 'antarOShTha va-kaara'
        return ln, LETTER_BY_NAME.get(ln, '')

    if raw_no_acc == 'h':
        if 'Visarga' in ins_type or (sam_token and get_base(sam_token) == 'H') or next_base in ('k', 'K'):
            ln = 'jihwaamUlIya'
        elif prev_base in ('y', 'r', 'l', 'v'):
            ln = 'ura ha-kaara'
        else:
            ln = 'kanThya ha-kaara'
        return ln, LETTER_BY_NAME.get(ln, '')

    if raw_no_acc == 'M':
        ln = 'sagatwa anuswaara' if next_base in ('S', 'Sh', 's', 'h') else 'agatwa anuswaara'
        return ln, LETTER_BY_NAME.get(ln, '')

    for entry in LETTER_DB:
        if entry['Letter'].strip() == raw_no_acc:
            ln = entry['LetterName'].strip()
            return ln, entry['AksharaGadyam'].strip()

    return '-', '-'

def resolve_swara_gadyam(mod_idx, owner_vowel_idx, accents, vowel_specific_type):
    if mod_idx == -1:
        return '-'
    target_v = owner_vowel_idx[mod_idx]
    if target_v == -1:
        target_v = mod_idx

    spec = vowel_specific_type.get(target_v, '')
    base_acc = accents[target_v] if target_v < len(accents) else ''
    lookup_key = spec if (spec and spec != '-') else base_acc
    if not lookup_key or lookup_key == '-':
        return '-'

    norm_key = lookup_key.strip().lower()
    if norm_key in ACCENT_BY_NAME:
        return ACCENT_BY_NAME[norm_key]

    for k, val in ACCENT_BY_NAME.items():
        if norm_key in k or k in norm_key:
            return val
    return '-'

# ==========================================
# 8. SHORT & LONG NARRATION GENERATOR (PURE BARAHA — Includes Abhinidhāna & Yama)
# ==========================================
def build_narrations(mod_tokens, master_data, accents, owner_vowel_idx, vowel_specific_type, matras):
    """
    Generates Short Narration and Long Narration (Varṇa-Sāra-Bhūta Varṇakrama)
    for every token and Virāma of Enhanced_Modified_Samhita_Baraha in pure Baraha encoding,
    including Abhinidhāna Āgama and Yama Āgama tokens.
    """
    mod_idx_to_row = {}
    for r in master_data:
        if r['modIdx'] != -1:
            mod_idx_to_row[r['modIdx']] = r

    short_lines = []
    long_lines = []
    short_rows = []
    long_rows = []
    n = len(mod_tokens)
    seq_no = 1

    for idx, tok in enumerate(mod_tokens):
        if is_punctuation(tok):
            p_str = tok['full']
            short_lines.append(p_str)
            long_lines.append(p_str)
            short_rows.append((str(seq_no), p_str, 'Punctuation', p_str))
            long_rows.append((str(seq_no), p_str, 'Punctuation', p_str))
            seq_no += 1
            continue

        if tok.get('type') == 'Other':
            continue

        row = mod_idx_to_row.get(idx)
        sam_tok = row['sam'] if row else None
        anga_str = row['anga'] if row else ''
        sv_info = row['svInfo'] if row else None

        base = get_base(tok)
        disp_tok = re.sub(r'[#q$]', '', tok['full'])
        next_l = find_next_l(mod_tokens, idx)

        # Apply Rule 1 (1st stop before spirant -> 2nd stop) so narration matches Enhanced_Modified_Samhita_Baraha
        override_base = None
        if base in FIRST_TO_SECOND_STOP and next_l and get_base(next_l['t']) in ('S', 'Sh', 's', 'h'):
            override_base = FIRST_TO_SECOND_STOP[base]
            disp_tok = ('~M' if disp_tok.startswith('~M') else '') + override_base
            base = override_base

        # Word-final 'm ' -> 'M'
        next_tok = mod_tokens[idx + 1] if idx + 1 < n else None
        if base == 'm' and next_tok and ' ' in next_tok.get('wsBefore', ''):
            disp_tok = 'M'

        lname, agad = resolve_letter_db(idx, mod_tokens, sam_tok, override_base=override_base)
        sgad = resolve_swara_gadyam(idx, owner_vowel_idx, accents, vowel_specific_type)

        lname_b = letter_name_to_baraha(lname)
        lm = matras['lm'][idx]
        vm = matras['vm'][idx]
        lm_b = matra_to_baraha(lm)

        if is_vowel(base):
            spec_type = vowel_specific_type.get(idx, '')
            acc_key = spec_type if (spec_type and spec_type != '-') else accents[idx]
            acc_b = ACCENT_BARAHA_MAP.get(acc_key, ACCENT_BARAHA_MAP.get(accents[idx], 'udAtta'))

            s_core = f"{lm_b} {acc_b} {lname_b}".strip()
            s_text = f"{disp_tok} - {s_core}".strip()
            l_parts = []
            if agad and agad != '-':
                l_parts.append(agad)
            if sgad and sgad != '-':
                l_parts.append(sgad)
            l_parts.append(s_core)
            l_text = f"{disp_tok} - " + " | ".join(l_parts)

            short_lines.append(s_text)
            long_lines.append(l_text)
            short_rows.append((str(seq_no), disp_tok, 'Vowel', s_text))
            long_rows.append((str(seq_no), disp_tok, 'Vowel', l_text))
            seq_no += 1
        else:
            anga_b = anga_to_baraha(anga_str)
            ins_tag = tok.get('insertType', '')
            ins_b = INSERT_BARAHA_MAP.get(ins_tag, '') if (
                tok.get('isInserted') or ins_tag in ('Dwitwa', 'Pūrvāgama', 'Abhinidhāna Āgama', 'Yama', 'Anunāsika Āgama')
            ) else ''

            s_parts = [lm_b]
            if anga_b:
                s_parts.append(anga_b)
            if ins_b:
                s_parts.append(ins_b)
            if lname_b:
                s_parts.append(lname_b)

            s_core = ' '.join(s_parts).strip()
            s_text = f"{disp_tok} - {s_core}".strip()
            l_parts = []
            if agad and agad != '-':
                l_parts.append(agad)
            l_parts.append(s_core)
            l_text = f"{disp_tok} - " + " | ".join(l_parts)

            short_lines.append(s_text)
            long_lines.append(l_text)
            short_rows.append((str(seq_no), disp_tok, 'Consonant/Modifier', s_text))
            long_rows.append((str(seq_no), disp_tok, 'Consonant/Modifier', l_text))
            seq_no += 1

        # Emit Virāma narration entry whenever Virāma Mātrā > 0
        if vm > 0:
            vm_b = matra_to_baraha(vm)
            viv_type = sv_info['vivType'] if (sv_info and sv_info.get('vivType')) else ''
            if viv_type:
                viv_b = VIVRUTTI_BARAHA_MAP.get(viv_type, f"{viv_type} vivRutti")
                v_text = f"{vm_b} {viv_b} virAmaH"
            elif vm == 0.5:
                v_text = f"{vm_b} saMyuktAkSharapUrva virAmaH"
            else:
                v_text = f"{vm_b} virAmaH"

            short_lines.append(v_text)
            long_lines.append(v_text)
            short_rows.append((str(seq_no), 'Virāma', 'Virāma', v_text))
            long_rows.append((str(seq_no), 'Virāma', 'Virāma', v_text))
            seq_no += 1

    return "\n".join(short_lines), "\n".join(long_lines), short_rows, long_rows


# ==========================================
# 8B. TRADITIONAL VARNAKRAMA RECITATION GENERATOR (FROM 15-COLUMN TABLE)
# ==========================================
def letter_name_stem_baraha(lname):
    """Formats Column 13 LetterName into pure Baraha stem form (no hyphens, no trailing visarga) for continuous recitation."""
    if not lname or str(lname).strip() in ('-', ''):
        return ''
    s = str(lname).strip()
    s = s.replace('-kaara', 'kAra')
    s = s.replace(' - ', ' ')
    s = s.replace('anuswaara', 'anusvAra')
    s = s.replace('jihwaamUlIya', 'jihvAmUlIya')
    s = s.replace('upadhmaanIya', 'upaDmAnIya')
    s = s.replace('dwitIya', 'dvitIya')
    s = s.replace('naasikya', 'nAsikya')
    s = re.sub(r'\s+', ' ', s).strip()
    return s

def pluralize_final_baraha(phrase):
    """Changes the final word ending of a narration from -a / -aH to long plural -AH (e.g., kAra -> kArAH, anusvAra -> anusvArAH, virAma -> virAmAH)."""
    s = phrase.strip()
    if not s:
        return s
    if s.endswith('aH'):
        return s[:-2] + 'AH'
    if s.endswith('a'):
        return s[:-1] + 'AH'
    if s.endswith('H'):
        return s
    return s + 'H'

def _parse_float_cell(val):
    s = str(val).strip()
    if not s or s == '-':
        return 0.0
    try:
        return float(s)
    except ValueError:
        return 0.0

def build_traditional_varnakramas_from_15col(table_rows):
    """
    Post-processes the 15-Column Phonetic Analysis Table rows into the 5 Traditional
    Recitation Texts in pure Baraha encoding (as continuous paragraphs, no line breaks per letter):
      1. kEvalavar^NakramaH        (Kevala Varnakrama: Col 13)
      2. svarasaMyuktavar^NakramaH (Swarasamyukta Varnakrama: Vowel Accent + Col 13)
      3. mAtrAvar^NakramaH         (Matra Varnakrama: Short Narration without Anga of consonants)
      4. a~ggavar^NakramaH         (Anga Varnakrama: Full Short Narration)
      5. var^NasAraBUtavar^NakramaH (Varna Sara Bhuta Varnakrama: Long Narration)
    """
    kevala_items, swara_items, matra_items, anga_items, vsb_items = [], [], [], [], []
    kevala_sents, swara_sents, matra_sents, anga_sents, vsb_sents = [], [], [], [], []

    def flush_sentence(punct=""):
        end_virama = ""
        if punct == "|":
            end_virama = "dvaimAtrika padAnta virAma"
        elif punct == "||":
            end_virama = "traimAtrika vAkyAnta virAma"

        for items, sents, is_vsb, has_virama in (
            (kevala_items, kevala_sents, False, False),
            (swara_items, swara_sents, False, False),
            (matra_items, matra_sents, False, True),
            (anga_items, anga_sents, False, True),
            (vsb_items, vsb_sents, True, True),
        ):
            if items:
                if has_virama and end_virama:
                    if items[-1].endswith(" virAma"):
                        items[-1] = end_virama
                    else:
                        items.append(end_virama)
                items[-1] = pluralize_final_baraha(items[-1])
                if is_vsb:
                    if punct:
                        items[-1] = f"{items[-1]} {punct}"
                    sents.append("\n".join(items))
                else:
                    sent_str = ", ".join(items)
                    if punct:
                        sent_str = f"{sent_str} {punct}"
                    sents.append(sent_str)
                items.clear()

    for row in table_rows:
        if len(row) < 15:
            continue
        sl = str(row[0]).strip()
        mod_tok = str(row[3]).strip()
        acc_col5 = str(row[4]).strip()
        anga_col6 = str(row[5]).strip()
        type_col7 = str(row[6]).strip()
        viv_col8 = str(row[7]).strip()
        reason_col9 = str(row[8]).strip()
        lm_val = _parse_float_cell(row[9])
        vm_val = _parse_float_cell(row[10])
        ins_col12 = str(row[11]).strip()
        lname_col13 = str(row[12]).strip()
        agad_col14 = str(row[13]).strip()
        sgad_col15 = str(row[14]).strip()

        # Skip summary total rows
        if not sl and "TOTAL" in reason_col9.upper():
            continue

        # Handle sentence-ending punctuation ('|' or '||')
        if mod_tok in ('|', '||'):
            flush_sentence(mod_tok)
            continue

        # Skip non-letter rows
        if not lname_col13 or lname_col13 == '-':
            continue

        lname_stem = letter_name_stem_baraha(lname_col13)
        base = get_base(mod_tok)
        tok_is_vowel = is_vowel(base)

        # Accent in Baraha (used for vowels): specific type (Col 7) if present, else broad Accent (Col 5)
        acc_key = type_col7 if (type_col7 and type_col7 != '-') else acc_col5
        acc_b = ACCENT_BARAHA_MAP.get(acc_key, ACCENT_BARAHA_MAP.get(acc_col5, 'udAtta'))

        lm_b = matra_to_baraha(lm_val) if lm_val > 0 else ''
        anga_b = anga_to_baraha(anga_col6) if anga_col6 != '-' else ''
        ins_b = INSERT_BARAHA_MAP.get(ins_col12, '') if ins_col12 in (
            'Dwitwa', 'Pūrvāgama', 'Abhinidhāna Āgama', 'Yama', 'Anunāsika Āgama'
        ) else ''

        # 1. Kevala Varnakrama
        kevala_items.append(lname_stem)

        # 2. Swarasamyukta Varnakrama (accent added for vowels only)
        if tok_is_vowel:
            swara_items.append(f"{acc_b} {lname_stem}".strip())
        else:
            swara_items.append(lname_stem)

        # 3. Matra Varnakrama (Short Narration without Anga of consonants)
        # 4. Anga Varnakrama (Full Short Narration)
        if tok_is_vowel:
            m_parts = [p for p in (lm_b, acc_b, lname_stem) if p]
            a_parts = m_parts
        else:
            m_parts = [p for p in (lm_b, ins_b, lname_stem) if p]
            a_parts = [p for p in (lm_b, anga_b, ins_b, lname_stem) if p]

        matra_str = " ".join(m_parts)
        anga_str = " ".join(a_parts)
        matra_items.append(matra_str)
        anga_items.append(anga_str)

        # 5. Varna Sara Bhuta Varnakrama (Modified Long Narration: AksharaGadyam + Swara-Gadyam + Short Narration)
        vsb_parts = []
        if agad_col14 and agad_col14 != '-':
            vsb_parts.append(agad_col14)
        if tok_is_vowel and sgad_col15 and sgad_col15 != '-':
            vsb_parts.append(sgad_col15)
        vsb_parts.append(anga_str)
        vsb_items.append(" | ".join(vsb_parts))

        # Virama entry (applies to Matra, Anga, and Varna Sara Bhuta Varnakramas)
        if vm_val > 0:
            vm_b = matra_to_baraha(vm_val)
            if viv_col8 and viv_col8 != '-' and viv_col8 in VIVRUTTI_BARAHA_MAP:
                viv_b = VIVRUTTI_BARAHA_MAP[viv_col8]
                v_str = f"{vm_b} {viv_b} virAma"
            elif vm_val == 0.5:
                v_str = f"{vm_b} saMyuktAkSharapUrva virAma"
            else:
                v_str = f"{vm_b} virAma"
            matra_items.append(v_str)
            anga_items.append(v_str)
            vsb_items.append(v_str)

    # Flush remaining tokens if text did not end with a danda
    flush_sentence("")

    sections = [
        ("kEvalavar^NakramaH", " ".join(kevala_sents)),
        ("svarasaMyuktavar^NakramaH", " ".join(swara_sents)),
        ("mAtrAvar^NakramaH", " ".join(matra_sents)),
        ("a~ggavar^NakramaH", " ".join(anga_sents)),
        ("var^NasAraBUtavar^NakramaH", "\n".join(vsb_sents)),
    ]
    plain_text = "\n\n".join(f"{hdr}\n{body}" for hdr, body in sections if body)
    return sections, plain_text

def fmt_num(val):
    return f"{val:g}" if val > 0 else "-"

# ==========================================
# 9. TKINTER GRAND UNIFIED DESKTOP APPLICATION
# ==========================================
class VedaMasterGrandApp:
    def __init__(self, root):
        self.root = root
        self.root.title("श्री सत्य सायी वेद विवॆचकः — Grand Unified Vedic Phonetic Workbench (v9 — Padānta & Vākyānta Virāma)")
        self.root.geometry("1550x920")
        self.root.configure(bg="#f4f7f6")

        self.table_rows_for_export = []
        self.enhanced_baraha_text = ""
        self.grouped_baraha_text = ""
        self.short_narration_text = ""
        self.long_narration_text = ""
        self.short_narration_rows = []
        self.long_narration_rows = []
        self.traditional_sections = []
        self.traditional_plain_text = ""

        # Title Header
        title_lbl = tk.Label(
            root, text="श्री सत्य सायी वेद विवॆचकः — Grand Unified Vedic Phonetic Workbench",
            font=("Segoe UI", 16, "bold"), fg="#8e44ad", bg="#f4f7f6"
        )
        title_lbl.pack(pady=(6, 1))
        sub_lbl = tk.Label(
            root,
            text="Padapāṭha & Samhitā Alignment → Abhinidhāna, Doubling, Yama & Visarga → Aṅga, Swarita, Vivrutti & Mātrā → Oral Score & Varṇakrama Narrations",
            font=("Segoe UI", 9, "bold"), fg="#7f8c8d", bg="#f4f7f6"
        )
        sub_lbl.pack(pady=(0, 5))

        # Top Input Frame
        inp_frame = tk.Frame(root, bg="white", padx=12, pady=6, relief=tk.RIDGE, bd=1)
        inp_frame.pack(fill=tk.X, padx=12, pady=3)
        inp_frame.columnconfigure(0, weight=1)
        inp_frame.columnconfigure(1, weight=1)

        tk.Label(inp_frame, text="Padapāṭha Input (Unicode Devanagari):", font=("Segoe UI", 9, "bold"), bg="white", fg="#2c3e50").grid(row=0, column=0, sticky="w")
        tk.Label(inp_frame, text="Samhitā Input (Unicode Devanagari — Line breaks preserved):", font=("Segoe UI", 9, "bold"), bg="white", fg="#2c3e50").grid(row=0, column=1, sticky="w", padx=(10, 0))

        self.pad_text = tk.Text(inp_frame, height=4, font=("Mangal", 11), wrap=tk.WORD)
        self.pad_text.grid(row=1, column=0, sticky="ew", pady=3)

        self.sam_text = tk.Text(inp_frame, height=4, font=("Mangal", 11), wrap=tk.WORD)
        self.sam_text.grid(row=1, column=1, sticky="ew", padx=(10, 0), pady=3)

        # Primary Action & Export Toolbar (Row 1)
        btn_frame1 = tk.Frame(root, bg="#f4f7f6")
        btn_frame1.pack(fill=tk.X, padx=12, pady=(3, 2))

        tk.Button(
            btn_frame1, text="▶ Execute Complete Grand Pipeline", font=("Segoe UI", 10, "bold"),
            bg="#27ae60", fg="white", padx=14, pady=4, cursor="hand2", command=self.run_grand_pipeline
        ).pack(side=tk.LEFT, padx=(0, 6))

        tk.Button(
            btn_frame1, text="🗑 Clear", font=("Segoe UI", 9, "bold"),
            bg="#95a5a6", fg="white", padx=10, pady=4, cursor="hand2", command=self.clear_all
        ).pack(side=tk.LEFT, padx=(0, 10))

        legend_frame = tk.Frame(btn_frame1, bg="#e8f8f5", padx=8, pady=3, relief=tk.GROOVE, bd=1)
        legend_frame.pack(side=tk.LEFT, padx=4)
        tk.Label(
            legend_frame,
            text="Grouped Score: {Swarita}  [Anudātta]  (Udātta/Pracaya)  _ = Vivrutti",
            font=("Segoe UI", 9, "bold"), bg="#e8f8f5", fg="#117864"
        ).pack(side=tk.LEFT)

        tk.Button(
            btn_frame1, text="📊 15-Col Excel (.CSV)", font=("Segoe UI", 9, "bold"),
            bg="#d35400", fg="white", padx=10, pady=4, cursor="hand2", command=self.export_15col_csv
        ).pack(side=tk.RIGHT, padx=3)

        tk.Button(
            btn_frame1, text="🔗 Grouped (.TXT)", font=("Segoe UI", 9, "bold"),
            bg="#8e44ad", fg="white", padx=8, pady=4, cursor="hand2", command=lambda: self.export_txt(self.grouped_baraha_text, "Grouped_Enhanced_Modified_Samhita_Baraha.txt")
        ).pack(side=tk.RIGHT, padx=2)

        tk.Button(
            btn_frame1, text="🔗 Grouped (.DOC)", font=("Segoe UI", 9, "bold"),
            bg="#9b59b6", fg="white", padx=8, pady=4, cursor="hand2", command=lambda: self.export_doc(self.grouped_baraha_text, "Grouped_Enhanced_Modified_Samhita_Baraha.doc", "Grouped Enhanced Modified Samhita (Baraha)")
        ).pack(side=tk.RIGHT, padx=2)

        tk.Button(
            btn_frame1, text="✨ Enhanced (.TXT)", font=("Segoe UI", 9, "bold"),
            bg="#2980b9", fg="white", padx=8, pady=4, cursor="hand2", command=lambda: self.export_txt(self.enhanced_baraha_text, "Enhanced_Modified_Samhita_Baraha.txt")
        ).pack(side=tk.RIGHT, padx=2)

        tk.Button(
            btn_frame1, text="✨ Enhanced (.DOC)", font=("Segoe UI", 9, "bold"),
            bg="#16a085", fg="white", padx=8, pady=4, cursor="hand2", command=lambda: self.export_doc(self.enhanced_baraha_text, "Enhanced_Modified_Samhita_Baraha.doc", "Enhanced Modified Samhita (Baraha)")
        ).pack(side=tk.RIGHT, padx=2)

        # Narration Downloads Toolbar (Row 2)
        btn_frame2 = tk.Frame(root, bg="#f4f7f6")
        btn_frame2.pack(fill=tk.X, padx=12, pady=(0, 3))

        tk.Label(
            btn_frame2, text="Varṇakrama Narration Exports (Pure Baraha Encoding):",
            font=("Segoe UI", 9, "bold"), bg="#f4f7f6", fg="#34495e"
        ).pack(side=tk.LEFT, padx=(2, 8))

        tk.Button(
            btn_frame2, text="📖 Short Narration (.DOC)", font=("Segoe UI", 9, "bold"),
            bg="#1f618d", fg="white", padx=10, pady=3, cursor="hand2",
            command=lambda: self.export_doc(self.short_narration_text, "Short_Narration_Baraha.doc", "Short Phonetic Narration (Baraha)")
        ).pack(side=tk.LEFT, padx=3)

        tk.Button(
            btn_frame2, text="📊 Short Narration (.CSV)", font=("Segoe UI", 9, "bold"),
            bg="#2874a6", fg="white", padx=10, pady=3, cursor="hand2",
            command=lambda: self.export_narration_csv(self.short_narration_rows, "Short_Narration_Baraha.csv", "Short Narration (Baraha)")
        ).pack(side=tk.LEFT, padx=3)

        tk.Button(
            btn_frame2, text="📜 Long Narration — Varṇa-Sāra-Bhūta (.DOC)", font=("Segoe UI", 9, "bold"),
            bg="#6c3483", fg="white", padx=10, pady=3, cursor="hand2",
            command=lambda: self.export_doc(self.long_narration_text, "Long_Narration_VarnaSaraBhuta_Baraha.doc", "Long Narration - Varna-Sara-Bhuta Varnakrama (Baraha)")
        ).pack(side=tk.LEFT, padx=(12, 3))

        tk.Button(
            btn_frame2, text="📊 Long Narration (.CSV)", font=("Segoe UI", 9, "bold"),
            bg="#7d3c98", fg="white", padx=10, pady=3, cursor="hand2",
            command=lambda: self.export_narration_csv(self.long_narration_rows, "Long_Narration_VarnaSaraBhuta_Baraha.csv", "Long Narration (Varna-Sara-Bhuta)")
        ).pack(side=tk.LEFT, padx=3)

        tk.Button(
            btn_frame2, text="📜 Traditional Varṇakramas (.DOC)", font=("Segoe UI", 9, "bold"),
            bg="#117864", fg="white", padx=10, pady=3, cursor="hand2",
            command=self.export_traditional_doc
        ).pack(side=tk.LEFT, padx=(12, 3))

        tk.Button(
            btn_frame2, text="📂 From 15-Col CSV → Traditional (.DOC)", font=("Segoe UI", 9, "bold"),
            bg="#b9770e", fg="white", padx=10, pady=3, cursor="hand2",
            command=self.load_csv_and_export_traditional_doc
        ).pack(side=tk.LEFT, padx=3)

        # Middle Frame: Side-by-Side Enhanced & Grouped Baraha Outputs
        out_frame = tk.Frame(root, bg="white", padx=12, pady=5, relief=tk.RIDGE, bd=1)
        out_frame.pack(fill=tk.X, padx=12, pady=3)
        out_frame.columnconfigure(0, weight=1)
        out_frame.columnconfigure(1, weight=1)

        left_hdr = tk.Frame(out_frame, bg="white")
        left_hdr.grid(row=0, column=0, sticky="ew")
        tk.Label(left_hdr, text="1. Enhanced_Modified_Samhita_Baraha [Line Mātrās]:", font=("Segoe UI", 9, "bold"), bg="white", fg="#16a085").pack(side=tk.LEFT)
        tk.Button(left_hdr, text="📋 Copy", font=("Segoe UI", 8, "bold"), bg="#e8f8f5", fg="#16a085", padx=6, pady=1, cursor="hand2",
                  command=lambda: self.copy_to_clipboard(self.enhanced_baraha_text, "Enhanced_Modified_Samhita_Baraha")).pack(side=tk.RIGHT)

        right_hdr = tk.Frame(out_frame, bg="white")
        right_hdr.grid(row=0, column=1, sticky="ew", padx=(10, 0))
        tk.Label(right_hdr, text="2. Grouped_Enhanced_Modified_Samhita_Baraha ({Swarita} [Anudātta] (Udātta/Pracaya) & '_' Vivrutti):", font=("Segoe UI", 9, "bold"), bg="white", fg="#8e44ad").pack(side=tk.LEFT)
        tk.Button(right_hdr, text="📋 Copy", font=("Segoe UI", 8, "bold"), bg="#f5eef8", fg="#8e44ad", padx=6, pady=1, cursor="hand2",
                  command=lambda: self.copy_to_clipboard(self.grouped_baraha_text, "Grouped_Enhanced_Modified_Samhita_Baraha")).pack(side=tk.RIGHT)

        left_sub = tk.Frame(out_frame, bg="white")
        left_sub.grid(row=1, column=0, sticky="ew", pady=3)
        self.enhanced_out = tk.Text(left_sub, height=5, font=("Consolas", 11, "bold"), bg="#fef9e7", fg="#2c3e50", wrap=tk.WORD)
        b_vsb1 = ttk.Scrollbar(left_sub, orient="vertical", command=self.enhanced_out.yview)
        self.enhanced_out.configure(yscrollcommand=b_vsb1.set)
        self.enhanced_out.pack(side=tk.LEFT, fill=tk.X, expand=True)
        b_vsb1.pack(side=tk.RIGHT, fill=tk.Y)

        right_sub = tk.Frame(out_frame, bg="white")
        right_sub.grid(row=1, column=1, sticky="ew", padx=(10, 0), pady=3)
        self.grouped_out = tk.Text(right_sub, height=5, font=("Consolas", 11, "bold"), bg="#f5eef8", fg="#4a235a", wrap=tk.WORD)
        b_vsb2 = ttk.Scrollbar(right_sub, orient="vertical", command=self.grouped_out.yview)
        self.grouped_out.configure(yscrollcommand=b_vsb2.set)
        self.grouped_out.pack(side=tk.LEFT, fill=tk.X, expand=True)
        b_vsb2.pack(side=tk.RIGHT, fill=tk.Y)

        # Bottom Tabbed Notebook: 15-Column Table | Short Narration | Long Narration
        self.notebook = ttk.Notebook(root)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=12, pady=(3, 10))

        # --- TAB 1: 15-Column Excel Table ---
        tbl_tab = tk.Frame(self.notebook, bg="white")
        self.notebook.add(tbl_tab, text="  📊 15-Column Phonetic Analysis Table  ")

        columns = (
            "sl", "pad", "sam", "mod", "acc", "anga",
            "type", "viv", "reason", "lm", "vm", "ins",
            "lname", "agad", "sgad"
        )
        self.tree = ttk.Treeview(tbl_tab, columns=columns, show="headings")
        headings = {
            "sl": ("1. Sl.No", 60),
            "pad": ("2. Padapata", 85),
            "sam": ("3. Samhita", 85),
            "mod": ("4. Modified Samhita", 120),
            "acc": ("5. Accent", 105),
            "anga": ("6. Anga", 130),
            "type": ("7. Swarita / Anudatta Type", 155),
            "viv": ("8. Vivrutti / Swarabhakti", 150),
            "reason": ("9. Reasoning", 230),
            "lm": ("10. Letter Mātrā", 100),
            "vm": ("11. Virāma Mātrā", 105),
            "ins": ("12. Inserted Type", 135),
            "lname": ("13. LetterName", 170),
            "agad": ("14. AksharaGadyam", 320),
            "sgad": ("15. Swara-Gadyam", 320)
        }
        for col, (text, width) in headings.items():
            self.tree.heading(col, text=text)
            anchor = "w" if col in ("reason", "lname", "agad", "sgad") else "center"
            self.tree.column(col, width=width, anchor=anchor, stretch=False)

        style = ttk.Style()
        style.theme_use("clam")
        style.configure("Treeview", font=("Segoe UI", 10), rowheight=25)
        style.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"), background="#2c3e50", foreground="white")

        self.tree.tag_configure("even", background="#ffffff")
        self.tree.tag_configure("odd", background="#f9f9f9")
        self.tree.tag_configure("inserted", background="#fdf2e9", foreground="#d35400")
        self.tree.tag_configure("total_row", background="#34495e", foreground="white", font=("Segoe UI", 10, "bold"))

        vsb = ttk.Scrollbar(tbl_tab, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(tbl_tab, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        tbl_tab.rowconfigure(0, weight=1)
        tbl_tab.columnconfigure(0, weight=1)

        # --- TAB 2: Short Narration ---
        short_tab = tk.Frame(self.notebook, bg="white", padx=8, pady=6)
        self.notebook.add(short_tab, text="  📖 Short Narration (Baraha)  ")
        sh_hdr = tk.Frame(short_tab, bg="white")
        sh_hdr.pack(fill=tk.X, pady=(0, 4))
        tk.Label(sh_hdr, text="Token-by-Token Short Narration of Enhanced_Modified_Samhita_Baraha (Baraha Encoding):", font=("Segoe UI", 9, "bold"), bg="white", fg="#1f618d").pack(side=tk.LEFT)
        tk.Button(sh_hdr, text="📋 Copy Short Narration", font=("Segoe UI", 8, "bold"), bg="#ebf5fb", fg="#1f618d", padx=8, pady=1, cursor="hand2",
                  command=lambda: self.copy_to_clipboard(self.short_narration_text, "Short Narration")).pack(side=tk.RIGHT)
        sh_sub = tk.Frame(short_tab, bg="white")
        sh_sub.pack(fill=tk.BOTH, expand=True)
        self.short_narr_box = tk.Text(sh_sub, font=("Consolas", 11), bg="#f8f9f9", fg="#1b2631", wrap=tk.WORD)
        sh_vsb = ttk.Scrollbar(sh_sub, orient="vertical", command=self.short_narr_box.yview)
        self.short_narr_box.configure(yscrollcommand=sh_vsb.set)
        self.short_narr_box.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sh_vsb.pack(side=tk.RIGHT, fill=tk.Y)

        # --- TAB 3: Long Narration (Varṇa-Sāra-Bhūta Varṇakrama) ---
        long_tab = tk.Frame(self.notebook, bg="white", padx=8, pady=6)
        self.notebook.add(long_tab, text="  📜 Long Narration — Varṇa-Sāra-Bhūta (Baraha)  ")
        lg_hdr = tk.Frame(long_tab, bg="white")
        lg_hdr.pack(fill=tk.X, pady=(0, 4))
        tk.Label(lg_hdr, text="Long Narration — Varṇa-Sāra-Bhūta Varṇakrama (AksharaGadyam + Swara-Gadyam for Vowels + Short Narration):", font=("Segoe UI", 9, "bold"), bg="white", fg="#6c3483").pack(side=tk.LEFT)
        tk.Button(lg_hdr, text="📋 Copy Long Narration", font=("Segoe UI", 8, "bold"), bg="#f5eef8", fg="#6c3483", padx=8, pady=1, cursor="hand2",
                  command=lambda: self.copy_to_clipboard(self.long_narration_text, "Long Narration")).pack(side=tk.RIGHT)
        lg_sub = tk.Frame(long_tab, bg="white")
        lg_sub.pack(fill=tk.BOTH, expand=True)
        self.long_narr_box = tk.Text(lg_sub, font=("Consolas", 10), bg="#fbfcfc", fg="#1b2631", wrap=tk.WORD)
        lg_vsb = ttk.Scrollbar(lg_sub, orient="vertical", command=self.long_narr_box.yview)
        self.long_narr_box.configure(yscrollcommand=lg_vsb.set)
        self.long_narr_box.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        lg_vsb.pack(side=tk.RIGHT, fill=tk.Y)

        # --- TAB 4: Traditional Varṇakrama Recitations (5 Formats in Continuous Paragraphs) ---
        trad_tab = tk.Frame(self.notebook, bg="white", padx=8, pady=6)
        self.notebook.add(trad_tab, text="  📜 Traditional Varṇakramas (5 Formats — Baraha)  ")
        tr_hdr = tk.Frame(trad_tab, bg="white")
        tr_hdr.pack(fill=tk.X, pady=(0, 4))
        tk.Label(
            tr_hdr,
            text="Traditional Recitation Paragraphs (Kevala, Swarasamyukta, Mātrā, Aṅga, Varṇa-Sāra-Bhūta — Pure Baraha):",
            font=("Segoe UI", 9, "bold"), bg="white", fg="#117864"
        ).pack(side=tk.LEFT)
        tk.Button(
            tr_hdr, text="📋 Copy All 5 Recitations", font=("Segoe UI", 8, "bold"),
            bg="#e8f8f5", fg="#117864", padx=8, pady=1, cursor="hand2",
            command=lambda: self.copy_to_clipboard(self.traditional_plain_text, "Traditional Varṇakrama Recitations")
        ).pack(side=tk.RIGHT)
        tr_sub = tk.Frame(trad_tab, bg="white")
        tr_sub.pack(fill=tk.BOTH, expand=True)
        self.trad_narr_box = tk.Text(tr_sub, font=("Consolas", 11), bg="#f4f9f8", fg="#1b2631", wrap=tk.WORD)
        tr_vsb = ttk.Scrollbar(tr_sub, orient="vertical", command=self.trad_narr_box.yview)
        self.trad_narr_box.configure(yscrollcommand=tr_vsb.set)
        self.trad_narr_box.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        tr_vsb.pack(side=tk.RIGHT, fill=tk.Y)

    def copy_to_clipboard(self, text_val, label_name):
        if not text_val:
            messagebox.showwarning("No Data", f"Please run the pipeline first to generate {label_name}.")
            return
        self.root.clipboard_clear()
        self.root.clipboard_append(text_val)
        self.root.update()
        messagebox.showinfo("Copied", f"{label_name} copied to clipboard!")

    def clear_all(self):
        self.pad_text.delete("1.0", tk.END)
        self.sam_text.delete("1.0", tk.END)
        self.enhanced_out.delete("1.0", tk.END)
        self.grouped_out.delete("1.0", tk.END)
        self.short_narr_box.delete("1.0", tk.END)
        self.long_narr_box.delete("1.0", tk.END)
        self.trad_narr_box.delete("1.0", tk.END)
        for item in self.tree.get_children():
            self.tree.delete(item)
        self.table_rows_for_export = []
        self.enhanced_baraha_text = ""
        self.grouped_baraha_text = ""
        self.short_narration_text = ""
        self.long_narration_text = ""
        self.short_narration_rows = []
        self.long_narration_rows = []
        self.traditional_sections = []
        self.traditional_plain_text = ""

    def run_grand_pipeline(self):
        p_deva = self.pad_text.get("1.0", tk.END).strip()
        s_deva = self.sam_text.get("1.0", tk.END).strip()

        if not p_deva or not s_deva:
            messagebox.showwarning("Input Required", "Please provide both Padapāṭha and Samhitā Unicode Devanagari inputs.")
            return

        try:
            # 1. Convert & Tokenize
            p_baraha = convert_to_baraha(p_deva)
            s_baraha = convert_to_baraha(s_deva)

            p_tokens = tokenize(p_baraha, True)
            orig_s_tokens = tokenize(s_baraha, False)

            # 2. Padapāṭha <-> Samhitā Alignment & Classical Swarita/Vivrutti Analysis
            align1 = align_tokens(p_tokens, orig_s_tokens)
            sv_map = classify_swarita_and_vivrutti(align1)
            orig_to_pad = {row['t2']['id']: row['t1'] for row in align1 if row['t2']}

            # 3. Single-Pass Abhinidhāna -> Doubling -> 'r'-Deduplication -> Yama -> Visarga/Anuswāra Sandhi
            mod_tokens = apply_doubling(orig_s_tokens)
            align2 = align_tokens_mod(orig_s_tokens, mod_tokens)

            master_data = []
            for row in align2:
                orig = row['orig']
                master_data.append({
                    'pad': orig_to_pad.get(orig['id']) if orig else None,
                    'sam': orig,
                    'mod': row['mod'],
                    'modIdx': row['modIdx'],
                    'anga': '',
                    'svInfo': sv_map.get(orig['id']) if orig else None
                })

            # 4. Aṅga, Accents, Vikrama & Mātrā
            anga_map_arr = classify_anga(mod_tokens)
            for r in master_data:
                if r['modIdx'] != -1:
                    r['anga'] = anga_map_arr[r['modIdx']]

            accents, owner_vowel_idx = calculate_accents(master_data, mod_tokens, orig_to_pad)
            anudatta_types = classify_anudatta(mod_tokens, accents)
            matras = calculate_matra(mod_tokens, master_data, sv_map)

            vowel_specific_type = {}
            for r in master_data:
                m_idx = r['modIdx']
                if m_idx != -1:
                    t_str = ''
                    if r['svInfo'] and r['svInfo']['swType']:
                        t_str = r['svInfo']['swType']
                    if anudatta_types[m_idx]:
                        t_str = anudatta_types[m_idx]
                    vowel_specific_type[m_idx] = t_str

            # 5. Build Multiline Enhanced & Bracketed Grouped Baraha Outputs (Abhinidhāna & Yama preserved)
            self.enhanced_baraha_text, self.grouped_baraha_text = build_multiline_enhanced_and_grouped(
                mod_tokens, accents, matras
            )
            self.enhanced_out.delete("1.0", tk.END)
            self.enhanced_out.insert(tk.END, self.enhanced_baraha_text)

            self.grouped_out.delete("1.0", tk.END)
            self.grouped_out.insert(tk.END, self.grouped_baraha_text)

            # 6. Populate 15-Column Phonetic Analysis Table
            for item in self.tree.get_children():
                self.tree.delete(item)
            self.table_rows_for_export = []

            sl_no = 1
            sent_l_matra = 0.0
            sent_v_matra = 0.0

            for idx, row in enumerate(master_data):
                m_idx = row['modIdx']
                p_cell = row['pad']['full'] if row['pad'] else '-'
                s_cell = row['sam']['full'] if row['sam'] else '-'
                m_cell = row['mod']['full'] if row['mod'] else '-'

                acc = accents[m_idx] if m_idx != -1 and accents[m_idx] else '-'
                anga = row['anga'] if row['anga'] else '-'
                type_str = vowel_specific_type.get(m_idx, '') or '-'

                viv_sb = '-'
                if row['svInfo'] and row['svInfo']['vivType']:
                    viv_sb = row['svInfo']['vivType']
                if row['mod'] and get_base(row['mod']) in ('r', 'l'):
                    nxt = find_next_l(mod_tokens, m_idx)
                    if nxt and get_base(nxt['t']) in ('S', 'Sh', 's', 'h'):
                        b = get_base(row['mod'])
                        nb = get_base(nxt['t'])
                        if b == 'r' and nb == 'h':
                            viv_sb = "Karēṇu (करॆणु)"
                        elif b == 'l' and nb == 'h':
                            viv_sb = "Karviṇī (कर्विणी)"
                        elif b == 'r' and nb in ('s', 'S'):
                            viv_sb = "Hariṇī (हरिणी)"
                        elif b == 'r' and nb == 'Sh':
                            viv_sb = "Haṃsapadā (हम्पसदा)"
                        elif b == 'l' and nb == 'S':
                            viv_sb = "Hāritā (हारिता)"

                reason = row['svInfo']['swReason'] if (row['svInfo'] and row['svInfo']['swReason']) else '-'

                lm = matras['lm'][m_idx] if m_idx != -1 else 0.0
                vm = matras['vm'][m_idx] if m_idx != -1 else 0.0
                sent_l_matra += lm
                sent_v_matra += vm

                insert_tag = '-'
                if row['mod'] and row['mod'].get('isInserted'):
                    insert_tag = row['mod'].get('insertType', 'Sandhi/Āgama')
                elif row['mod'] and row['mod'].get('insertType'):
                    insert_tag = row['mod'].get('insertType')

                letter_name, akshara_gadyam = resolve_letter_db(m_idx, mod_tokens, row['sam'])
                swara_gadyam = resolve_swara_gadyam(m_idx, owner_vowel_idx, accents, vowel_specific_type)

                disp_sl = '-' if (m_idx == -1 and not row['sam']) else str(sl_no)
                if disp_sl != '-':
                    sl_no += 1

                row_vals = (
                    disp_sl, p_cell, s_cell, m_cell, acc, anga,
                    type_str, viv_sb, reason, fmt_num(lm), fmt_num(vm), insert_tag,
                    letter_name, akshara_gadyam, swara_gadyam
                )
                tag = "inserted" if insert_tag != '-' else ("even" if idx % 2 == 0 else "odd")
                self.tree.insert("", tk.END, values=row_vals, tags=(tag,))
                self.table_rows_for_export.append(row_vals)

                if row['mod'] and is_punctuation(row['mod']):
                    total = sent_l_matra + sent_v_matra
                    tot_vals = (
                        "", "", "", "", "", "", "", "",
                        "SENTENCE TOTAL MĀTRĀ:", f"{total:g} Mātrās", "", "", "", "", ""
                    )
                    self.tree.insert("", tk.END, values=tot_vals, tags=("total_row",))
                    self.table_rows_for_export.append(tot_vals)
                    sent_l_matra = 0.0
                    sent_v_matra = 0.0

            # 7. Generate Short & Long Narrations (Pure Baraha Encoding — Includes Abhinidhāna & Yama)
            (
                self.short_narration_text,
                self.long_narration_text,
                self.short_narration_rows,
                self.long_narration_rows
            ) = build_narrations(
                mod_tokens, master_data, accents, owner_vowel_idx, vowel_specific_type, matras
            )

            self.short_narr_box.delete("1.0", tk.END)
            self.short_narr_box.insert(tk.END, self.short_narration_text)

            self.long_narr_box.delete("1.0", tk.END)
            self.long_narr_box.insert(tk.END, self.long_narration_text)

            # 8. Generate 5 Traditional Varṇakrama Recitations directly from the 15-Column Table
            self.traditional_sections, self.traditional_plain_text = build_traditional_varnakramas_from_15col(
                self.table_rows_for_export
            )
            self.trad_narr_box.delete("1.0", tk.END)
            self.trad_narr_box.insert(tk.END, self.traditional_plain_text)

        except Exception as e:
            messagebox.showerror("Processing Error", f"An error occurred:\n{str(e)}")

    # ==========================================
    # EXPORT HANDLERS (.DOC, .TXT, .CSV)
    # ==========================================
    def export_doc(self, text_content, default_name, doc_title):
        if not text_content:
            messagebox.showwarning("No Data", "Please execute the Grand Pipeline first.")
            return
        filepath = filedialog.asksaveasfilename(
            defaultextension=".doc",
            initialfile=default_name,
            filetypes=[("Word Document", "*.doc"), ("All Files", "*.*")]
        )
        if not filepath:
            return
        html_lines = "<br/>\n".join(text_content.splitlines())
        html_content = f"""<html xmlns:o='urn:schemas-microsoft-com:office:office' xmlns:w='urn:schemas-microsoft-com:office:word' xmlns='http://www.w3.org/TR/REC-html40'>
        <head><meta charset='utf-8'><title>{doc_title}</title></head>
        <body style="font-family: Consolas, 'Courier New', monospace; font-size: 14px; padding: 20px; line-height: 1.8;">
            <p>{html_lines}</p>
        </body>
        </html>"""
        with open(filepath, "w", encoding="utf-8-sig") as f:
            f.write(html_content)
        messagebox.showinfo("Export Complete", f"Saved Word document to:\n{filepath}")

    def export_txt(self, text_content, default_name):
        if not text_content:
            messagebox.showwarning("No Data", "Please execute the Grand Pipeline first.")
            return
        filepath = filedialog.asksaveasfilename(
            defaultextension=".txt",
            initialfile=default_name,
            filetypes=[("Text File", "*.txt"), ("All Files", "*.*")]
        )
        if not filepath:
            return
        with open(filepath, "w", encoding="utf-8") as f:
            f.write(text_content)
        messagebox.showinfo("Export Complete", f"Saved text file to:\n{filepath}")

    def export_15col_csv(self):
        if not self.table_rows_for_export:
            messagebox.showwarning("No Data", "Please execute the Grand Pipeline first.")
            return
        filepath = filedialog.asksaveasfilename(
            defaultextension=".csv",
            initialfile="Vedic_Phonetic_Analysis_15Col.csv",
            filetypes=[("CSV (Excel)", "*.csv"), ("All Files", "*.*")]
        )
        if not filepath:
            return
        headers = [
            "1. Sl.No", "2. Padapata", "3. Samhita", "4. Modified Samhita",
            "5. Accent", "6. Anga", "7. Swarita / Anudatta Type",
            "8. Vivrutti / Swarabhakti", "9. Reasoning", "10. Letter Mātrā",
            "11. Virāma Mātrā", "12. Inserted Type",
            "13. LetterName", "14. AksharaGadyam", "15. Swara-Gadyam"
        ]
        with open(filepath, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.writer(f)
            writer.writerow(headers)
            writer.writerows(self.table_rows_for_export)
        messagebox.showinfo("Export Complete", f"Saved 15-Column Excel CSV to:\n{filepath}")

    def export_narration_csv(self, rows, default_name, col_title):
        if not rows:
            messagebox.showwarning("No Data", "Please execute the Grand Pipeline first.")
            return
        filepath = filedialog.asksaveasfilename(
            defaultextension=".csv",
            initialfile=default_name,
            filetypes=[("CSV (Excel)", "*.csv"), ("All Files", "*.*")]
        )
        if not filepath:
            return
        headers = ["Sl.No", "Token", "Category", col_title]
        with open(filepath, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.writer(f)
            writer.writerow(headers)
            writer.writerows(rows)
        messagebox.showinfo("Export Complete", f"Saved {col_title} CSV to:\n{filepath}")


    def _save_traditional_doc_file(self, sections, default_name="Traditional_Varnakrama_Recitations_Baraha.doc"):
        if not sections or not any(body for _, body in sections):
            messagebox.showwarning("No Data", "No Traditional Varṇakrama text available to export.")
            return
        filepath = filedialog.asksaveasfilename(
            defaultextension=".doc",
            initialfile=default_name,
            filetypes=[("Word Document", "*.doc"), ("All Files", "*.*")]
        )
        if not filepath:
            return
        blocks = []
        for hdr, body in sections:
            if not body:
                continue
            blocks.append(
                f"<p style='font-weight: bold; font-size: 15px; margin-top: 18px; margin-bottom: 6px; color: #1a5276;'>{hdr}</p>\n"
            )
            paragraphs = [p.strip() for p in body.splitlines() if p.strip()]
            for p_idx, p_text in enumerate(paragraphs):
                mb = "14px" if p_idx == len(paragraphs) - 1 else "6px"
                blocks.append(
                    f"<p style='text-align: justify; margin-top: 0px; margin-bottom: {mb};'>{p_text}</p>\n"
                )
        html_content = f"""<html xmlns:o='urn:schemas-microsoft-com:office:office' xmlns:w='urn:schemas-microsoft-com:office:word' xmlns='http://www.w3.org/TR/REC-html40'>
        <head><meta charset='utf-8'><title>Traditional Varnakrama Recitations (Baraha)</title></head>
        <body style="font-family: 'Times New Roman', Consolas, serif; font-size: 13px; padding: 24px; line-height: 1.7;">
            {''.join(blocks)}
        </body>
        </html>"""
        with open(filepath, "w", encoding="utf-8-sig") as f:
            f.write(html_content)
        messagebox.showinfo("Export Complete", f"Saved Traditional Varṇakrama Word document to:\n{filepath}")

    def export_traditional_doc(self):
        if not self.traditional_sections:
            messagebox.showwarning("No Data", "Please execute the Grand Pipeline first (or load a 15-Col CSV).")
            return
        self._save_traditional_doc_file(self.traditional_sections)

    def load_csv_and_export_traditional_doc(self):
        csv_path = filedialog.askopenfilename(
            title="Select Vedic_Phonetic_Analysis_15Col.csv",
            filetypes=[("CSV Files", "*.csv"), ("All Files", "*.*")]
        )
        if not csv_path:
            return
        try:
            with open(csv_path, "r", encoding="utf-8-sig") as f:
                reader = csv.reader(f)
                rows = list(reader)
            if not rows:
                messagebox.showwarning("Empty File", "The selected CSV file is empty.")
                return
            # Skip header row if present
            if rows and ("Sl.No" in str(rows[0][0]) or "Padapata" in str(rows[0][1])):
                rows = rows[1:]
            sections, plain_text = build_traditional_varnakramas_from_15col(rows)
            self.traditional_sections = sections
            self.traditional_plain_text = plain_text
            self.trad_narr_box.delete("1.0", tk.END)
            self.trad_narr_box.insert(tk.END, plain_text)
            self.notebook.select(3)
            self._save_traditional_doc_file(sections)
        except Exception as e:
            messagebox.showerror("CSV Processing Error", f"Could not process CSV file:\n{str(e)}")

if __name__ == "__main__":
    root = tk.Tk()
    app = VedaMasterGrandApp(root)
    root.mainloop()