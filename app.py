"""
Tdh Kenya CFS Dashboard - Streamlit Application

A professional, multi-section dashboard for analysing Child Friendly Spaces
(CFS) data from TDH Kenya operations. It includes data loading, harmonisation,
interactive filtering, charts, styled tables, and CSV exports.

Usage:
    streamlit run app.py

Data source:
    Configure KOBO_TOKEN and KOBO_ASSET_UID in Streamlit secrets. The app reads
    historical Excel snapshots plus live Kobo KPI v2 submissions. Local-only
    mode remains available and is explicitly labeled when live data is absent.
"""

from __future__ import annotations

import base64
import functools
import hashlib
import hmac
import html as html_lib
import os
import re
import time
import json
from datetime import datetime, timezone
from difflib import SequenceMatcher, get_close_matches
from io import BytesIO
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Set, Tuple

import numpy as np
import pandas as pd
import plotly.express as px
from plotly.colors import sample_colorscale
import requests
import streamlit as st
import streamlit.components.v1 as components
from cfs_sources import blank as source_blank, comparable as source_comparable, memoize_scalar
from cfs_sources import (
    VERSION as COMBINED_SOURCE_VERSION, INTERNAL_FIELDS, PUBLIC_SOURCE_FIELDS,
    archive_signatures, file_signature, load_archive, normalize_source, reconcile,
)
COMBINED_SOURCE_VERSION = f"{COMBINED_SOURCE_VERSION}-render-v2"

# -----------------------------------------------------------------------------
# Configuration
# -----------------------------------------------------------------------------
BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
DATA_FILE_CANDIDATES = [
    "CFS_QUESTIONNAIRE_-_T2.xlsx",
    "CFS_QUESTIONNAIRE_Tdh_Kenya_T1.xlsx",
    "CFS_QUESTIONNAIRE_-_Tdh_Kenya_T1.xlsx",
]
DATA_FILE_NAME = DATA_FILE_CANDIDATES[0]
DEFAULT_DATA_PATH = DATA_DIR / DATA_FILE_NAME
LOGO_PATH = BASE_DIR / "assets" / "tdh-logo.png"
DEVELOPER_LOGO_PATH = BASE_DIR / "assets" / "developer-logo.png"
CSS_PATH = BASE_DIR / "assets" / "styles.css"
APP_VERSION = "Version 1.1 · Kobo live data · August 2026"
SCHEMA_CONTRACT_VERSION = "cfs-schema-2026.08"
TABLE_RENDER_CACHE_VERSION = "adaptive-wrapped-tables-v5"
# Keep prepared data hot for normal navigation. Administrators can bypass this
# window at any time with “Fetch latest Kobo data”.
KOBO_CACHE_TTL_SECONDS = 1800
KOBO_REQUEST_TIMEOUT_SECONDS = 45
PREPARED_DATA_PATH = DATA_DIR / "cfs_dashboard_prepared.pkl"
PREPARED_CACHE_PATH = BASE_DIR / ".cfs_dashboard_prepared_cache.pkl"
PREPARED_CACHE_VERSION = "cfs-dashboard-prepared-v23-historical-live"
HISTORICAL_PRIMARY_PATH = DATA_DIR / "historical" / "CFS_QUESTIONNAIRE_Tdh_Kenya_T1.xlsx"
HISTORICAL_SECONDARY_PATHS = (
    DATA_DIR / "CFS_QUESTIONNAIRE_-_T2.xlsx",
    DATA_DIR / "CFS_QUESTIONNAIRE_Tdh_Kenya_T1.xlsx",
)

RAW_TO_TRANSFORMED_COLUMNS = {
    # System / metadata columns
    "today": "today",
    "username": "username",
    "deviceid": "deviceid",
    "phonenumber": "phonenumber",
    "Thank you for visiting the Tdh Child-Friendly Space. We keep a record of our conversations so that we can provide you with the best possible service. We also use this information to improve our services and to report to our donors. Your information will be kept confidential and will not be shared with anyone outside of Tdh without your permission.": "information_statement",
    "THANK YOU FOR PARTICIPATING.": "end_note",
    "Location of the information seeker.": "gps_location",
    "_id": "_id",
    "_uuid": "_uuid",
    "_submission_time": "submission_time",
    "_validation_status": "validation_status",
    "_notes": "notes",
    "_status": "status",
    "_submitted_by": "submitted_by",
    "__version__": "version",
    "_tags": "tags",
    "meta/rootUuid": "root_uuid",
    "_index": "index",

    # Core survey fields
    "Do you consent to participate?": "consent",
    "Staff filling the form": "staff_filling_form",
    "Enter a date": "date",
    "Name of the Child (two names only)": "child_name",
    "Age of the child.": "child_age",
    "How does the child seeking information identify.": "child_gender",
    "How does the child seeking information identify. ": "child_gender",
    "Is the child living with disability?": "child_living_with_disability",
    "What type of disability?": "disability_type",
    "If Other, please specify the type of disability.": "disability_type_other",
    "Individual Number of the child": "child_individual_number",
    "Child's Caregiver/Parent Names (two names)": "caregiver_parent_names",
    "Camp of information seeking.": "camp_of_information_seeking",
    "Specific camp location of the information seeker.": "specific_camp_location",
    "Section and Block residence of the information seeker": "section_block_residence",
    "Camp camp location of the information seeker.": "camp_location_alt",
    "Exact location of the information seeker (according to proof of registration)": "exact_registered_location",
    "Child's caregiver or parent telephone number (if available, this is optional)": "caregiver_parent_phone",
    "Name of the child friendly space the information seeker visited.": "child_friendly_space_visited",
    "Name of the CFS the information seeker visited.": "cfs_visited",
    "Which games did the child play/was engaged with?": "games_played",
    "If other, specify the type of game involved.": "game_other_specify",
    "Was Take 5 activities integrated into play sessions?": "take5_activities_integrated",
    " Was Take 5 activities integrated into play sessions?": "take5_activities_integrated",
    "Is this your first visit to any of Tdh`s CFS": "first_visit_tdh_cfs",
    "Is this your first visit to any of Tdh's CFS": "first_visit_tdh_cfs",
    "Is this your first visit to any of Tdh’s CFS": "first_visit_tdh_cfs",
    "Is this your first visit to any of Tdh CFS": "first_visit_tdh_cfs",
    "Is this your first visit to any of Tdh CFS?": "first_visit_tdh_cfs",

    # Issues
    "Nature of Issues Reported": "nature_issues_reported_text",
    "Nature of Issues Reported/New arrival/Lack of card": "issue_new_arrival_lack_of_card",
    "Nature of Issues Reported/Disability": "issue_disability",
    "Nature of Issues Reported/Basic needs": "issue_basic_needs",
    "Nature of Issues Reported/Deceased parent": "issue_deceased_parent",
    "Nature of Issues Reported/Education": "issue_education",
    "Nature of Issues Reported/Psychosocial support": "issue_psychosocial_support",
    "Nature of Issues Reported/Neglected": "issue_neglected",
    "Nature of Issues Reported/Parents seperated": "issue_parents_separated",
    "Nature of Issues Reported/Parents separated": "issue_parents_separated",
    "Nature of Issues Reported/Child out of wedlock": "issue_child_out_of_wedlock",
    "Nature of Issues Reported/Food": "issue_food",
    "Nature of Issues Reported/Clothing": "issue_clothing",
    "Nature of Issues Reported/Shelter": "issue_shelter",
    "Nature of Issues Reported/Reporting a protection concern": "issue_reporting_protection_concern",
    "Nature of Issues Reported/persons in need of profiling/registration by UNHCR": "issue_need_profiling_registration_unhcr",
    "Nature of Issues Reported/None": "issue_none",
    "Nature of Issues Reported/Other": "issue_other",
    "If Other, specify": "issue_other_specify",

    # Support / referral
    "Support offered": "support_offered_text",
    "Support offered/Psychological First Aid": "support_psychological_first_aid",
    "Support offered/Play and art therapy": "support_play_art_therapy",
    "Support offered/Psychoeducation": "support_psychoeducation",
    "Support offered/None": "support_none",
    "Was a referral on the issue reported made?": "referral_made",
    "If yes, where was it referred to?": "referral_destination",
    "If External, please specify the agency referred to:": "external_referral_agency",
    "THANK YOU FOR PARTICIPATING. ": "end_note",
}

# Additional schema aliases from the current online survey export. These keep
# the app stable when Kobo/ODK exports either raw question labels or transformed
# analysis-column names.
RAW_TO_TRANSFORMED_COLUMNS.update({
    "Thank you for visiting the Tdh Child-Friendly Space. We keep a record of our conversations by completing a form. This helps us follow up and provide the right support when needed. The information you share will remain confidential and will only be used for reporting or referral purposes. Do you give your consent for us to record this information?": "information_statement",
    "_id": "id",
    "_uuid": "uuid",
    "_submission_time": "submission_time",
    "_validation_status": "validation_status",
    "_submitted_by": "submitted_by",
    "__version__": "version",
    "*id*": "id",
    "*uuid*": "uuid",
    "*submission*time": "submission_time",
    "*validation*status": "validation_status",
    "*submitted*by": "submitted_by",
    "**version**": "version",
})

# Ensure transformed analysis-column names map to themselves. This makes the
# standardisation layer explicit and prevents future schema changes from being
# silently ignored when the dataset already arrives transformed.
ANALYSIS_COLUMN_NAMES = [
    "today", "username", "deviceid", "phonenumber", "information_statement", "consent",
    "staff_filling_form", "date", "child_name", "child_age", "child_gender",
    "child_living_with_disability", "disability_type", "disability_type_other",
    "child_individual_number", "caregiver_parent_names", "camp_of_information_seeking",
    "specific_camp_location", "section_block_residence", "camp_location_alt",
    "exact_registered_location", "caregiver_parent_phone", "child_friendly_space_visited",
    "cfs_visited", "games_played", "game_other_specify", "take5_activities_integrated",
    "first_visit_tdh_cfs", "nature_issues_reported_text", "issue_new_arrival_lack_of_card",
    "issue_disability", "issue_basic_needs", "issue_deceased_parent", "issue_education",
    "issue_psychosocial_support", "issue_neglected", "issue_parents_separated",
    "issue_child_out_of_wedlock", "issue_food", "issue_clothing", "issue_shelter",
    "issue_reporting_protection_concern", "issue_need_profiling_registration_unhcr",
    "issue_none", "issue_other", "issue_other_specify", "support_offered_text",
    "support_psychological_first_aid", "support_play_art_therapy", "support_psychoeducation",
    "support_none", "referral_made", "referral_destination", "external_referral_agency",
    "end_note", "gps_location", "id", "uuid", "submission_time", "validation_status",
    "notes", "status", "submitted_by", "version", "tags", "root_uuid", "index",
]
RAW_TO_TRANSFORMED_COLUMNS.update({col: col for col in ANALYSIS_COLUMN_NAMES})

MISSING = "Missing / unspecified"
REVIEW = "Needs review"
AGE_GROUP_ORDER = [
    "0-4 years",
    "5-11 years",
    "12-17 years",
    "18-24 years",
    "25-49 years",
    "50 years and above",
    MISSING,
]
YES_NO_ORDER = ["Yes", "No", MISSING]
GENDER_ORDER = ["Girls", "Boys", "Intersex", "Transgender", "Intersex / Transgender", "Non-binary", "Other / self-described", MISSING]
TOP_N_OPTIONS = [5, 10, 15, 25]
# Neighbouring colours differ in lightness as well as hue, so series stay
# distinguishable for colour-blind readers and on greyscale printouts.
CHART_COLORS = ["#1e3a8a", "#f59e0b", "#0891b2", "#be185d", "#64748b", "#65a30d", "#7c3aed", "#ea580c"]
GENDER_COLORS = {
    "Boys": "#1e3a8a",
    "Girls": "#f59e0b",
    "Transgender": "#64748b",
    "Intersex": "#0891b2",
    "Intersex / Transgender": "#64748b",
    "Non-binary": "#7c3aed",
    "Other / self-described": "#be185d",
    MISSING: "#cbd5e1",
}
# Plain-language names for analysis columns shown on chart axes and legends.
CHART_LABELS = {
    "settlement_clean": "Camp",
    "location_clean": "Specific location",
    "cfs_clean": "CFS / site",
    "staff_clean": "Staff / CPV",
    "gender_clean": "Gender",
    "age_group": "Age group",
    "issue_clean": "Issue",
    "support_clean": "Support offered",
    "game_clean": "Game / activity",
    "visit_type": "Visit type",
    "disability_status_clean": "Disability status",
    "disability_type_clean": "Type of disability",
    "referral_destination_grouped": "Referral destination",
    "external_referral_agency_clean": "Referral agency",
    "Count": "Records",
}
# Only the PNG download is kept on chart toolbars; zoom, pan and select add clutter.
# Grid lines that read on both light and dark chart cards.
CHART_GRID = "rgba(148, 163, 184, 0.28)"
CHART_CONFIG = {"displaylogo": False, "modeBarButtons": [["toImage"]], "responsive": True}

# Direct and indirect identifiers must never be included in ordinary dashboard
# downloads. Keep them in the prepared frame only for controlled internal data
# quality checks.
PII_COLUMNS = {
    "child_name", "child_individual_number", "caregiver_parent_names",
    "caregiver_parent_phone", "phonenumber", "deviceid", "username",
    "gps_location", "exact_registered_location", "section_block_residence",
    "uuid", "root_uuid", "id", "notes", "tags", "submitted_by",
}
PII_COLUMNS.update(INTERNAL_FIELDS - set(PUBLIC_SOURCE_FIELDS))

ISSUE_COLUMNS = {
    "issue_new_arrival_lack_of_card": "New arrival / Lack of card",
    "issue_disability": "Disability",
    "issue_basic_needs": "Basic needs",
    "issue_deceased_parent": "Deceased parent",
    "issue_education": "Education",
    "issue_psychosocial_support": "Psychosocial support",
    "issue_neglected": "Neglected",
    "issue_parents_separated": "Parents separated",
    "issue_child_out_of_wedlock": "Child out of wedlock",
    "issue_food": "Food",
    "issue_clothing": "Clothing",
    "issue_shelter": "Shelter",
    "issue_reporting_protection_concern": "Reporting a protection concern",
    "issue_need_profiling_registration_unhcr": "Needs profiling / registration by UNHCR",
    "issue_none": "None",
}

SUPPORT_COLUMNS = {
    "support_psychological_first_aid": "Psychological First Aid",
    "support_play_art_therapy": "Play and art therapy",
    "support_psychoeducation": "Psychoeducation",
    "support_none": "None",
}

CORE_ANALYSIS_COLUMNS = [
    "today", "username", "deviceid", "phonenumber", "information_statement",
    "consent", "staff_filling_form", "date", "child_name", "child_age", "child_gender",
    "child_living_with_disability", "disability_type", "disability_type_other",
    "child_individual_number", "caregiver_parent_names", "caregiver_parent_phone",
    "camp_of_information_seeking", "specific_camp_location", "section_block_residence",
    "camp_location_alt", "exact_registered_location", "child_friendly_space_visited", "cfs_visited",
    "games_played", "game_other_specify", "take5_activities_integrated", "first_visit_tdh_cfs",
    "nature_issues_reported_text", "issue_other", "issue_other_specify", "support_offered_text",
    "referral_made", "referral_destination", "external_referral_agency",
    "end_note", "gps_location", "id", "uuid", "submission_time", "validation_status",
    "notes", "status", "submitted_by", "version", "tags", "root_uuid", "index",
]

CORE_ANALYSIS_COLUMNS += list(ISSUE_COLUMNS.keys()) + list(SUPPORT_COLUMNS.keys())

STAFF_MAP = {
    "mohamed sidi": "Mohamed Sidi", "mohamed": "Mohamed Sidi",
    "halima amin": "Halima Amin",
    "moge garad": "Moge Garad", "moge": "Moge Garad", "more garad": "Moge Garad",
    "daud hussein": "Daud Hussein", "daud": "Daud Hussein",
    "daud hussein muhumed": "Daud Hussein",
    "maslah mohamed hassan": "Maslah Mohamed Hassan", "maslah mohamed hasssan": "Maslah Mohamed Hassan",
    "maslah mohamed": "Maslah Mohamed Hassan", "maslsh mohamed hassan": "Maslah Mohamed Hassan",
    "maslish mohamed": "Maslah Mohamed Hassan", "maslah kohamed hassan": "Maslah Mohamed Hassan",
    "maslah kohamed": "Maslah Mohamed Hassan", "maslsh mohamed hasssan": "Maslah Mohamed Hassan",
    "ndayikeje ferdinand": "Ndayikeje Ferdinand", "ferdinand ndayikeje": "Ndayikeje Ferdinand",
    "ndayikeje": "Ndayikeje Ferdinand", "ferdinand": "Ndayikeje Ferdinand",
    "teresia natire thomas": "Teresia Natire Thomas", "teresia natire": "Teresia Natire Thomas",
    "haret derow ibrahim": "Haret Derow Ibrahim", "haret derow": "Haret Derow Ibrahim", "hared derow": "Haret Derow Ibrahim",
    "beatrice akwero": "Beatrice Akwero", "beatrice": "Beatrice Akwero",
    "david otifo": "David Otifo", "dave otifo": "David Otifo", "david": "David Otifo",
    "farah mohamed hussein": "Farah Mohamed Hussein",
    "musdaf mohamed hassan": "Musdaf Mohamed Hassan", "musdaf mohamed": "Musdaf Mohamed Hassan",
    "hirwa gentille": "Hirwa Gentille", "hirwa": "Hirwa Gentille",
    "gentille hirwa": "Hirwa Gentille", "gentelie hirwa": "Hirwa Gentille",
    "gentilie hirwa": "Hirwa Gentille", "gentile hirwa": "Hirwa Gentille",
    "oliek omot": "Oliek Omot", "nelson amanya": "Nelson Amanya",
    "dimo justin": "Dimo Justin", "dimo": "Dimo Justin", "louis kyanza": "Louis Kyanza",
    "dominic nangiro lomil": "Dominic Nangiro Lomil", "dominic nangiro": "Dominic Nangiro Lomil",
    "leer biel leer": "Leer Biel Leer", "spora niyikiza": "Spora Niyikiza", "niyikiza spora": "Spora Niyikiza",
    "jean claude": "Jean Claude", "fowzia omar": "Fowzia Omar", "fowzia": "Fowzia Omar",
    "yaak akech": "Yaak Akech", "aketch yaak": "Yaak Akech", "akech yaak": "Yaak Akech",
    "peter kingombe": "Peter Kingombe", "peter": "Peter Kingombe",
    "dual ador arok": "Dual Ador Arok", "dual ador": "Dual Ador Arok", "ador arok dual": "Dual Ador Arok",
    "dual adkr": "Dual Ador Arok",
    "gatwech bayak": "Gatwech Bayak", "gatwech": "Gatwech Bayak",
    "armele ngakani": "Armele Ngakani", "armele": "Armele Ngakani", "john wani": "John Wani",
    "safari david": "Safari David", "safari": "Safari David", "safali": "Safari David",
    "epusie brenda": "Epusie Brenda", "epusie": "Epusie Brenda",
    "zahara issack": "Zahara Issack", "zahara": "Zahara Issack",
    "nyakhor buob": "Nyakhor Buob Tang", "nyqkhor buob tang": "Nyakhor Buob Tang", "nyakhor": "Nyakhor Buob Tang",
    "halimo ahmed": "Halimo Ahmed", "halimo": "Halimo Ahmed",
    "agnes ingiara": "Agnes Ingiara", "agnes ingiara oreste": "Agnes Ingiara",
    "agnes oreste": "Agnes Ingiara",
    "oweteshe mirindi": "Oweteshe Mirindi", "rahmo abdi": "Rahmo Abdi",
    "ongoro john": "Ongoro John", "ongoro john tadeo": "Ongoro John", "ongoro john tadeow": "Ongoro John",
    "ong0ro john tadeo": "Ongoro John",
    "abdikadir osman": "Abdikadir Osman", "salma said": "Salma Said", "abdiwakil ali": "Abdiwakil Ali",
    "manow muse": "Manow Muse", "jama mohamed": "Jama Mohamed",
    "lobono peter": "Lobono Peter", "peter lobono": "Lobono Peter", "lino lotino": "Lino Lotino",
    "magnifique ndayisenga": "Magnifique Ndayisenga", "ndayisenga magnifique": "Magnifique Ndayisenga", "magnifique": "Magnifique Ndayisenga",
    "rose akii": "Rose Akii", "adams odwa peter": "Adams Odwa Peter",
    "adams odwa": "Adams Odwa Peter", "adams owda": "Adams Odwa Peter",
    "adam odwa": "Adams Odwa Peter", "adams odwal": "Adams Odwa Peter",
    "lokiro mazkil napao": "Lokiro Mazkil Napao", "lokiro mazkil": "Lokiro Mazkil Napao",
    "lokiro": "Lokiro Mazkil Napao",
    "kwarto oliha": "Kwarto Oliha", "gabriella amani": "Gabriella Amani", "nyok jennifer": "Nyok Jennifer",
    "ohide akech viola": "Ohide Akech Viola",
    "kennedy johnpapa": "Kennedy Johnpapa", "kennedy john papa": "Kennedy Johnpapa",
    "johnpapa": "Kennedy Johnpapa", "john papa": "Kennedy Johnpapa",
    "belick uwisero": "Belick Uwisero", "beluck uwisero": "Belick Uwisero",
    "belicknuwisero": "Belick Uwisero", "blick uwisero": "Belick Uwisero",
    "be lick uwisero": "Belick Uwisero", "belicm uwisero": "Belick Uwisero",
    "bellick uwisero": "Belick Uwisero", "belock uwisero": "Belick Uwisero",
    "bel9ck": "Belick Uwisero", "belick uwissro": "Belick Uwisero",
    "21 04 2026": MISSING, "kalobeyei reception centre": MISSING, "kalobeyei reception center": MISSING,
}

ISSUE_OTHER_MAP = {
    # Documentation / registration / card issues
    "lack of card": "New arrival / Lack of card",
    "no card": "New arrival / Lack of card",
    "new arrival": "New arrival / Lack of card",
    "new arrivals": "New arrival / Lack of card",
    "card separation": "New arrival / Lack of card",
    "separation card": "New arrival / Lack of card",
    "separated from card": "New arrival / Lack of card",
    "registration": "Needs profiling / registration by UNHCR",
    "profiling": "Needs profiling / registration by UNHCR",
    "unhcr registration": "Needs profiling / registration by UNHCR",
    "needs registration": "Needs profiling / registration by UNHCR",
    "mandate": "Needs profiling / registration by UNHCR",
    "documentation": "Needs profiling / registration by UNHCR",

    # Disability / medical / basic-needs related
    "disability": "Disability",
    "disabled": "Disability",
    "child with disability": "Disability",
    "basic needs": "Basic needs",
    "nfi": "Basic needs",
    "nfis": "Basic needs",
    "material support": "Basic needs",
    "materials support": "Basic needs",
    "medical": "Basic needs",
    "medical concern": "Basic needs",
    "health": "Basic needs",
    "health issue": "Basic needs",
    "sick": "Basic needs",

    # Education
    "education": "Education",
    "school": "Education",
    "school fees": "Education",
    "school fee": "Education",
    "scholastic materials": "Education",
    "scholastic material": "Education",
    "school materials": "Education",
    "learning materials": "Education",
    "uniform": "Education",
    "books": "Education",

    # Food, clothing, shelter
    "food": "Food",
    "food assistance": "Food",
    "food issue": "Food",
    "bamba chakula": "Food",
    "bamba chakula issues": "Food",
    "alternative food collector": "Food",
    "ration": "Food",
    "clothing": "Clothing",
    "clothes": "Clothing",
    "shelter": "Shelter",
    "house": "Shelter",
    "housing": "Shelter",
    "tent": "Shelter",

    # Family / care arrangement
    "deceased parent": "Deceased parent",
    "orphan": "Deceased parent",
    "dead parent": "Deceased parent",
    "parents separated": "Parents separated",
    "parent separated": "Parents separated",
    "separated parents": "Parents separated",
    "family separation": "Parents separated",
    "unaccompanied": "Parents separated",
    "separated child": "Parents separated",
    "neglected": "Neglected",
    "neglect": "Neglected",
    "abandoned": "Neglected",
    "child out of wedlock": "Child out of wedlock",
    "out of wedlock": "Child out of wedlock",

    # Psychosocial / child engagement activities recorded as issue-other
    "pss": "Psychosocial support",
    "psychosocial": "Psychosocial support",
    "psychosocial support": "Psychosocial support",
    "counselling": "Psychosocial support",
    "counseling": "Psychosocial support",
    "stress": "Psychosocial support",
    "trauma": "Psychosocial support",
    "playing": "Psychosocial support",
    "playing with the kids": "Psychosocial support",
    "playing with other children": "Psychosocial support",
    "playing colouring book": "Psychosocial support",
    "playing and reading story book": "Psychosocial support",
    "take5": "Psychosocial support",
    "take 5": "Psychosocial support",
    "take5 training": "Psychosocial support",
    "take 5 training": "Psychosocial support",
    "take5 routine": "Psychosocial support",
    "take 5 routine": "Psychosocial support",
    "psychoeducation": "Psychosocial support",
    "psycho education": "Psychosocial support",

    # Protection concerns
    "protection": "Reporting a protection concern",
    "protection concern": "Reporting a protection concern",
    "reporting protection concern": "Reporting a protection concern",
    "abuse": "Reporting a protection concern",
    "child abuse": "Reporting a protection concern",
    "physical assault": "Reporting a protection concern",
    "assault": "Reporting a protection concern",
    "violence": "Reporting a protection concern",
    "gbv": "Reporting a protection concern",
    "gbv survivor": "Reporting a protection concern",
    "defilement": "Reporting a protection concern",
    "rape": "Reporting a protection concern",
    "abduction": "Reporting a protection concern",
    "threat of abduction": "Reporting a protection concern",
    "threat": "Reporting a protection concern",
    "child labour": "Reporting a protection concern",
    "child labor": "Reporting a protection concern",
    "early marriage": "Reporting a protection concern",
    "forced marriage": "Reporting a protection concern",

    # None / review noise
    "none": "None",
    "no issue": "None",
    "no issues": "None",
    "nil": "None",
    "n a": "None",
    "na": "None",
    "pl": REVIEW,
    "o00": REVIEW,
    "000": REVIEW,
}

CORE_ISSUE_VALUES = sorted(set(ISSUE_COLUMNS.values()))

ISSUE_KEYWORD_RULES = [
    (r"\b(new arrival|lack.*card|no card|card separation|separation card)\b", "New arrival / Lack of card"),
    (r"\b(profile|profiling|registration|register|unhcr|documentation|mandate)\b", "Needs profiling / registration by UNHCR"),
    (r"\b(disab|impair|special need)\b", "Disability"),
    (r"\b(basic need|nfi|material support|medical|health|sick|medicine|clinic|hospital)\b", "Basic needs"),
    (r"\b(school|education|scholastic|learning|uniform|book|fees?)\b", "Education"),
    (r"\b(food|bamba|chakula|ration|alternative food collector)\b", "Food"),
    (r"\b(cloth|clothes|clothing|shoe)\b", "Clothing"),
    (r"\b(shelter|house|housing|tent|accommodation)\b", "Shelter"),
    (r"\b(deceased|dead parent|orphan)\b", "Deceased parent"),
    (r"\b(parent.*separat|separat.*parent|family separation|unaccompanied|separated child)\b", "Parents separated"),
    (r"\b(neglect|abandon)\b", "Neglected"),
    (r"\b(out of wedlock|wedlock)\b", "Child out of wedlock"),
    (r"\b(pss|psychosocial|counsel|trauma|stress|play|playing|take\s*5|take5|psychoeducation)\b", "Psychosocial support"),
    (r"\b(protection|abuse|assault|violence|gbv|defile|rape|abduction|threat|labou?r|marriage|exploitation)\b", "Reporting a protection concern"),
]

LOCATION_MAP = {
    "hagadera camp": "Hagadera Camp",
    "hagadera": "Hagadera Camp",
    "hagadera mobile cfs 2": "Hagadera Camp",
    "dagahaley camp": "Dagahaley Camp",
    "dagahaley": "Dagahaley Camp",
    "ifo main": "Ifo Main",
    "ifo 1": "Ifo Main",
    "ifo one": "Ifo Main",
    "ifo 2": "Ifo 2",
    "ifo two": "Ifo 2",
    "dadaab host community": "Dadaab Host Community",
    "kalobeyei reception center": "Kalobeyei Reception Centre",
    "kalobeyei reception centre": "Kalobeyei Reception Centre",
    "kalobeyei village 1": "Kalobeyei Village 1",
    "kalobeyei village 2": "Kalobeyei Village 2",
    "kalobeyei village 3": "Kalobeyei Village 3",
    "kalobeyei host": "Kalobeyei Host Community",
    "kalobeyei host community": "Kalobeyei Host Community",
}

CFS_MAP = {
    "hagadera mobile cfs 1": "Hagadera Mobile CFS 1",
    "hagadera mobile cfs 2": "Hagadera Mobile CFS 2",
    "hagadera girl screening area": "Hagadera Girl Screening Area",
    "hagadera girl screening ar": "Hagadera Girl Screening Area",
    "ifo mobile cfs 1": "Ifo Mobile CFS 1",
    "dagahaley mobile cfs 1": "Dagahaley Mobile CFS 1",
    "ifo protection area": "Ifo Protection Area",
    "ifo safe haven": "Ifo Safe Haven",
    "hagadera cfs 1": "Hagadera CFS 1",
    "hagadera cfs 2": "Hagadera CFS 2",
    "ifo 2 cfs": "Ifo 2 CFS",
    "kalobeyei reception center cfs": "Kalobeyei Reception Center CFS",
    "kalobeyei reception centre cfs": "Kalobeyei Reception Center CFS",
    "kalobeyei reception center": "Kalobeyei Reception Center CFS",
    "furaha centre 1": "Furaha Centre 1",
    "furaha centre 2": "Furaha Centre 2",
    "furaha centre 3": "Furaha Centre 3",
    "mobile cfs 1": "Mobile CFS 1",
    "mobile cfs 2": "Mobile CFS 2",
    "mobile cfs 3": "Mobile CFS 3",
    "host community": "Host Community",
    "host community cfs": "Host Community",
    "ifo 2 mobile cfs": "Ifo 2 Mobile CFS",
    "ifo mobile cfs 1": "Ifo Mobile CFS 1",
}

GAME_MAP = {
    "take5": "Take 5", "take 5": "Take 5", "take five": "Take 5",
    "take5 training": "Take 5", "take 5 training": "Take 5", "take5 routine": "Take 5", "take 5 routine": "Take 5",
    "ismf": "I Support My Friend", "imsf": "I Support My Friend", "i support my friend": "I Support My Friend", "support my friend": "I Support My Friend",
    "psycho education": "Psychoeducation", "psychoeducation": "Psychoeducation", "psycho-education": "Psychoeducation", "pss": "Psychoeducation",
    "merry go round": "Merry-go-round", "merry-go-round": "Merry-go-round", "round about": "Merry-go-round",
    "see saw": "See-saw", "seesaw": "See-saw", "see-saw": "See-saw",
    "slider": "Slider", "slide": "Slider", "sliding": "Slider",
    "see saw and slider": "See-saw / Slider", "see saw and sliders": "See-saw / Slider", "slide and see saw": "See-saw / Slider",
    "modelling": "Modelling clay", "modeling": "Modelling clay", "modelling clay": "Modelling clay", "modeling clay": "Modelling clay", "meddling clay": "Modelling clay",
    "drawing": "Drawing / colouring", "colouring": "Drawing / colouring", "coloring": "Drawing / colouring", "painting": "Drawing / colouring", "crayons": "Drawing / colouring",
    "book reading": "Story / book reading", "reading story books": "Story / book reading", "story telling": "Story / book reading", "storytelling": "Story / book reading", "reading": "Story / book reading", "story book": "Story / book reading",
    "football": "Football", "foot ball": "Football", "soccer": "Football",
    "skipping": "Skipping rope", "skipping rope": "Skipping rope", "rope skipping": "Skipping rope",
    "singing": "Singing / music", "songs": "Singing / music", "music": "Singing / music",
    "dancing": "Dancing", "dance": "Dancing",
    "running": "Running games", "running game": "Running games", "racing": "Running games",
    "hide and seek": "Hide and seek", "hide seek": "Hide and seek",
    "playing": "Play / unspecified activity", "play": "Play / unspecified activity", "free play": "Play / unspecified activity", "indoor games": "Play / unspecified activity", "outdoor games": "Play / unspecified activity", "toys": "Play / unspecified activity",
    "none": "None", "no game": "None", "no games": "None", "nil": "None", "na": "None",
}

GAME_KEYWORD_RULES = [
    (r"\btake\s*5\b|\btake5\b|\btake five\b", "Take 5"),
    (r"\b(i support my friend|support my friend|ismf|imsf)\b", "I Support My Friend"),
    (r"\b(psycho\s*education|psychoeducation|pss)\b", "Psychoeducation"),
    (r"\bmerry\s*-?\s*go\s*-?\s*round\b|\bround about\b", "Merry-go-round"),
    (r"\bsee\s*-?\s*saw\b|\bseesaw\b", "See-saw"),
    (r"\bslider?\b|\bsliding\b", "Slider"),
    (r"\bfootball\b|\bfoot ball\b|\bsoccer\b", "Football"),
    (r"\bskipping\b|\brope skipping\b", "Skipping rope"),
    (r"\bmodelling\b|\bmodeling\b|\bclay\b", "Modelling clay"),
    (r"\bdrawing\b|\bcolou?r\w*\b|\bpainting\b|\bcrayon", "Drawing / colouring"),
    (r"\bread\w*\b|\bstory\b|\bbook", "Story / book reading"),
    (r"\bsing\w*\b|\bsongs?\b|\bmusic\b", "Singing / music"),
    (r"\bdanc\w*\b", "Dancing"),
    (r"\brunn?ing\b|\brace\b|\bracing\b", "Running games"),
    (r"\bhide\s*(and)?\s*seek\b", "Hide and seek"),
    (r"\bplay\w*\b|\btoys?\b|\bgames?\b", "Play / unspecified activity"),
]

GAME_PLACEHOLDERS = {
    "other", "others", "other option", "other specify", "specify other", "if other specify",
    "other please specify", "please specify", "specify", "other games", "other game",
    "game other specify", "games other specify", "game_other_specify", "games_played other",
}

# One display name per referral partner, with the spellings and full names
# staff type for it. An answer naming several partners ("Unhcr and Dras",
# "Lwf /dra hi") is shown as one combination in a fixed order, e.g.
# "DRS + UNHCR". To group a new spelling, add it to the right partner.
AGENCY_PARTNERS = {
    "DRS": ("drs", "dras", "dra", "dr s", "department of refugee services", "refugee affairs secretariat"),
    "UNHCR": ("unhcr", "uhcr", "unchr", "unhrc", "un", "un refugee agency"),
    "LWF": ("lwf", "lwfl", "lutheran world federation"),
    "HI": ("hi", "h i", "humanity and inclusion", "handicap international"),
    "NRC": ("nrc", "norwegian refugee council"),
    "DRC": ("drc", "danish refugee council"),
    "RCK": ("rck", "refugee consortium of kenya"),
    "KRCS": ("krcs", "krc", "kenya red cross", "red cross", "kenya red cross society"),
    "Save the Children": ("save the children", "save children", "stc"),
    "PWJ": ("pwj", "peace wind japan", "peace winds japan"),
    "WFP": ("wfp", "world food programme", "world food program"),
    "IRC": ("irc", "international rescue committee"),
    "IOM": ("iom", "oim", "o i m", "international organization for migration"),
    "LOKADO": ("lokado",),
    "Police": ("police", "police station"),
}
AGENCY_UNKNOWN = {"000", "0", "n", "na", "none", "nil", "unknown"}
# Words that describe the service rather than name a partner.
AGENCY_FILLER = {
    "and", "for", "the", "of", "to", "at", "with", "by", "in", "on", "or",
    "school", "hospital", "registration", "shelter", "list", "education", "office", "clinic",
    "health", "centre", "center", "camp", "referral", "referred", "services", "service", "support",
}

UPPER_TOKENS = frozenset({"cfs", "tdh", "unhcr", "drs", "dras", "lwf", "hi", "wfp", "nrc", "drc", "rck", "krcs", "pss", "gbv"})
LOWER_TOKENS = frozenset({"and", "or", "of", "the", "for", "to", "in", "by", "with", "at"})

# -----------------------------------------------------------------------------
# Core helpers
# -----------------------------------------------------------------------------
def resolve_data_path() -> Path:
    if os.environ.get("CFS_DATA_PATH"):
        return Path(os.environ["CFS_DATA_PATH"])
    for file_name in DATA_FILE_CANDIDATES:
        candidate = DATA_DIR / file_name
        if candidate.exists():
            return candidate
    data_files = sorted(
        list(DATA_DIR.glob("*.xlsx")) + list(DATA_DIR.glob("*.xls")) + list(DATA_DIR.glob("*.csv")),
        key=lambda p: p.stat().st_mtime,
        reverse=True,
    )
    if data_files:
        return data_files[0]
    return DEFAULT_DATA_PATH



def setting(name: str, default=None):
    """Read configuration from Streamlit secrets first, then environment."""
    try:
        value = st.secrets.get(name, default)
    except Exception:
        value = default
    return os.environ.get(name, value)


STAFF_DEVICE_PASSWORD_INPUT_KEY = "staff_device_audit_password_input"
STAFF_DEVICE_UNLOCK_UNTIL_KEY = "staff_device_audit_unlocked_until"
STAFF_DEVICE_AUTH_ERROR_KEY = "staff_device_audit_auth_error"
STAFF_DEVICE_SEARCH_INPUT_KEY = "staff_device_audit_search_input"
STAFF_DEVICE_SEARCH_ACTIVE_KEY = "staff_device_audit_search_active"


def configured_staff_device_password() -> str:
    """Return the staff-device audit password without ever displaying it."""
    password = str(setting("STAFF_DEVICE_AUDIT_PASSWORD", "") or "").strip()
    if not password or password.upper().startswith("REPLACE_WITH"):
        return ""
    return password


def unlock_staff_device_audit() -> None:
    """Validate the password and unlock sensitive device metadata temporarily."""
    expected = configured_staff_device_password()
    supplied = str(st.session_state.get(STAFF_DEVICE_PASSWORD_INPUT_KEY, ""))
    st.session_state[STAFF_DEVICE_PASSWORD_INPUT_KEY] = ""

    if expected and hmac.compare_digest(
        supplied.encode("utf-8"), expected.encode("utf-8")
    ):
        try:
            session_minutes = max(
                1, min(60, int(setting("STAFF_DEVICE_AUDIT_SESSION_MINUTES", 10)))
            )
        except (TypeError, ValueError):
            session_minutes = 10
        st.session_state[STAFF_DEVICE_UNLOCK_UNTIL_KEY] = (
            time.time() + session_minutes * 60
        )
        st.session_state[STAFF_DEVICE_AUTH_ERROR_KEY] = False
    else:
        st.session_state.pop(STAFF_DEVICE_UNLOCK_UNTIL_KEY, None)
        st.session_state[STAFF_DEVICE_AUTH_ERROR_KEY] = True


def lock_staff_device_audit() -> None:
    """Immediately remove access to sensitive staff-device metadata."""
    st.session_state.pop(STAFF_DEVICE_UNLOCK_UNTIL_KEY, None)
    st.session_state.pop(STAFF_DEVICE_PASSWORD_INPUT_KEY, None)
    st.session_state.pop(STAFF_DEVICE_AUTH_ERROR_KEY, None)
    st.session_state.pop(STAFF_DEVICE_SEARCH_INPUT_KEY, None)
    st.session_state.pop(STAFF_DEVICE_SEARCH_ACTIVE_KEY, None)


def apply_staff_device_search() -> None:
    """Apply the submitted search only after the user presses Search."""
    st.session_state[STAFF_DEVICE_SEARCH_ACTIVE_KEY] = str(
        st.session_state.get(STAFF_DEVICE_SEARCH_INPUT_KEY, "")
    ).strip()


def clear_staff_device_search() -> None:
    """Restore the complete protected staff/device table."""
    st.session_state[STAFF_DEVICE_SEARCH_INPUT_KEY] = ""
    st.session_state[STAFF_DEVICE_SEARCH_ACTIVE_KEY] = ""


def kobo_configured() -> bool:
    return bool(setting("KOBO_TOKEN") and setting("KOBO_ASSET_UID"))


def flatten_kobo_record(record: dict, prefix: str = "") -> dict:
    """Flatten nested Kobo groups while retaining their full XML paths."""
    flat = {}
    for key, value in record.items():
        full_key = f"{prefix}/{key}" if prefix else str(key)
        if isinstance(value, dict):
            flat.update(flatten_kobo_record(value, full_key))
        else:
            flat[full_key] = value
    return flat


def configured_kobo_column_map() -> dict:
    """Optional XML-name/path to dashboard-name mapping from secrets."""
    raw = setting("KOBO_COLUMN_MAP", {})
    if isinstance(raw, dict):
        return dict(raw)
    if isinstance(raw, str) and raw.strip():
        try:
            return json.loads(raw)
        except json.JSONDecodeError as exc:
            raise ValueError("KOBO_COLUMN_MAP must be a JSON object") from exc
    return {}


@st.cache_data(show_spinner=False, ttl=3600, max_entries=4)
def fetch_kobo_schema_map(base_url: str, asset_uid: str, token: str) -> dict:
    """Build XML-name/path -> analysis-name mappings from Kobo form metadata.

    Kobo submission JSON uses XLSForm XML names while ordinary exports often
    show question labels. The dashboard mapping is label-aware, so use the
    asset's survey schema to connect those two representations automatically.
    """
    url = f"{base_url.rstrip('/')}/api/v2/assets/{asset_uid}/"
    headers = {"Authorization": f"Token {token}", "Accept": "application/json"}
    response = requests.get(url, headers=headers, timeout=KOBO_REQUEST_TIMEOUT_SECONDS)
    if response.status_code in {401, 403}:
        raise RuntimeError("Kobo rejected the credentials or this account cannot view the form schema.")
    response.raise_for_status()
    survey = response.json().get("content", {}).get("survey", []) or []

    stripped_map = {str(key).strip(): value for key, value in RAW_TO_TRANSFORMED_COLUMNS.items()}
    normalized_map = {norm_text(key): value for key, value in RAW_TO_TRANSFORMED_COLUMNS.items()}
    schema_map = {}

    for question in survey:
        if not isinstance(question, dict):
            continue
        name = str(question.get("name", "")).strip()
        xpath = str(question.get("$xpath", "")).strip().lstrip("/")
        label = question.get("label", "")
        if isinstance(label, list):
            label_candidates = [str(item) for item in label]
        elif isinstance(label, dict):
            label_candidates = [str(item) for item in label.values()]
        else:
            label_candidates = [str(label)]

        target = None
        for candidate in label_candidates:
            target = stripped_map.get(candidate.strip()) or normalized_map.get(norm_text(candidate))
            if target:
                break
        if not target:
            target = stripped_map.get(name) or normalized_map.get(norm_text(name))
        if not target and name in ANALYSIS_COLUMN_NAMES:
            target = name
        if not target:
            continue

        if name:
            schema_map[name] = target
        if xpath:
            schema_map[xpath] = target
            # Some Kobo deployments include a root node in $xpath while the
            # submissions endpoint omits it. Also retain the path without it.
            if "/" in xpath:
                schema_map[xpath.split("/", 1)[1]] = target

    return schema_map


@st.cache_data(show_spinner=False, ttl=3600, max_entries=4)
def fetch_kobo_support_choice_map(base_url: str, asset_uid: str, token: str) -> dict:
    """Return authoritative XML choice code -> displayed support label mappings."""
    url = f"{base_url.rstrip('/')}/api/v2/assets/{asset_uid}/"
    headers = {"Authorization": f"Token {token}", "Accept": "application/json"}
    response = requests.get(url, headers=headers, timeout=KOBO_REQUEST_TIMEOUT_SECONDS)
    response.raise_for_status()
    content = response.json().get("content", {}) or {}
    survey = content.get("survey", []) or []
    choices = content.get("choices", []) or []

    stripped_map = {str(key).strip(): value for key, value in RAW_TO_TRANSFORMED_COLUMNS.items()}
    normalized_map = {norm_text(key): value for key, value in RAW_TO_TRANSFORMED_COLUMNS.items()}
    support_lists = set()

    def label_values(label) -> List[str]:
        if isinstance(label, list):
            return [str(item) for item in label]
        if isinstance(label, dict):
            return [str(item) for item in label.values()]
        return [str(label)]

    for question in survey:
        if not isinstance(question, dict):
            continue
        target = None
        for label in label_values(question.get("label", "")):
            target = stripped_map.get(label.strip()) or normalized_map.get(norm_text(label))
            if target:
                break
        if target != "support_offered_text":
            continue
        list_name = str(question.get("select_from_list_name", "")).strip()
        question_type = str(question.get("type", "")).strip()
        if not list_name:
            match = re.search(r"select_(?:multiple|one)\s+(.+)$", question_type)
            if match:
                list_name = match.group(1).strip()
        if list_name:
            support_lists.add(list_name)

    choice_map = {}
    for choice in choices:
        if not isinstance(choice, dict):
            continue
        list_name = str(choice.get("list_name", "")).strip()
        if support_lists and list_name not in support_lists:
            continue
        code = str(choice.get("name", "")).strip()
        if not code:
            continue
        resolved = set()
        for label in label_values(choice.get("label", "")):
            resolved.update(extract_support_labels_from_text(label))
        # The displayed label is authoritative. Use the XML code only as a
        # fallback for older schemas whose choice label metadata is incomplete.
        if not resolved:
            resolved.update(extract_support_labels_from_text(code))
        if resolved:
            choice_map[code] = sorted(resolved)
            choice_map[norm_text(code)] = sorted(resolved)
    return choice_map


@st.cache_data(show_spinner=False, ttl=3600, max_entries=4)
def fetch_kobo_location_choice_maps(base_url: str, asset_uid: str, token: str) -> dict:
    """Map Kobo XML codes to labels for camp and settlement-location fields."""
    url = f"{base_url.rstrip('/')}/api/v2/assets/{asset_uid}/"
    headers = {"Authorization": f"Token {token}", "Accept": "application/json"}
    response = requests.get(url, headers=headers, timeout=KOBO_REQUEST_TIMEOUT_SECONDS)
    response.raise_for_status()
    content = response.json().get("content", {}) or {}
    survey = content.get("survey", []) or []
    choices = content.get("choices", []) or []
    targets = {"camp_of_information_seeking", "specific_camp_location", "camp_location_alt"}

    stripped_map = {str(key).strip(): value for key, value in RAW_TO_TRANSFORMED_COLUMNS.items()}
    normalized_map = {norm_text(key): value for key, value in RAW_TO_TRANSFORMED_COLUMNS.items()}
    list_to_target = {}

    def labels(value) -> List[str]:
        if isinstance(value, list):
            return [str(item) for item in value if str(item).strip()]
        if isinstance(value, dict):
            return [str(item) for item in value.values() if str(item).strip()]
        return [str(value)] if str(value).strip() else []

    for question in survey:
        if not isinstance(question, dict):
            continue
        target = None
        for label in labels(question.get("label", "")):
            target = stripped_map.get(label.strip()) or normalized_map.get(norm_text(label))
            if target:
                break
        if target not in targets:
            continue
        list_name = str(question.get("select_from_list_name", "")).strip()
        if not list_name:
            match = re.search(r"select_(?:multiple|one)\s+(.+)$", str(question.get("type", "")).strip())
            if match:
                list_name = match.group(1).strip()
        if list_name:
            list_to_target[list_name] = target

    result = {target: {} for target in targets}
    for choice in choices:
        if not isinstance(choice, dict):
            continue
        target = list_to_target.get(str(choice.get("list_name", "")).strip())
        code = str(choice.get("name", "")).strip()
        displayed_labels = labels(choice.get("label", ""))
        if not target or not code or not displayed_labels:
            continue
        displayed = displayed_labels[0].strip()
        result[target][code] = displayed
        result[target][norm_text(code)] = displayed
    return result


@st.cache_data(show_spinner=False, ttl=3600, max_entries=4)
def fetch_kobo_cfs_choice_maps(base_url: str, asset_uid: str, token: str) -> dict:
    """Map Kobo XML codes to displayed labels for both settlement CFS fields."""
    url = f"{base_url.rstrip('/')}/api/v2/assets/{asset_uid}/"
    headers = {"Authorization": f"Token {token}", "Accept": "application/json"}
    response = requests.get(url, headers=headers, timeout=KOBO_REQUEST_TIMEOUT_SECONDS)
    response.raise_for_status()
    content = response.json().get("content", {}) or {}
    survey = content.get("survey", []) or []
    choices = content.get("choices", []) or []
    targets = {"child_friendly_space_visited", "cfs_visited"}
    stripped_map = {str(key).strip(): value for key, value in RAW_TO_TRANSFORMED_COLUMNS.items()}
    normalized_map = {norm_text(key): value for key, value in RAW_TO_TRANSFORMED_COLUMNS.items()}
    list_to_target = {}

    def labels(value) -> List[str]:
        if isinstance(value, list):
            return [str(item) for item in value if str(item).strip()]
        if isinstance(value, dict):
            return [str(item) for item in value.values() if str(item).strip()]
        return [str(value)] if str(value).strip() else []

    for question in survey:
        if not isinstance(question, dict):
            continue
        target = None
        for label in labels(question.get("label", "")):
            target = stripped_map.get(label.strip()) or normalized_map.get(norm_text(label))
            if target:
                break
        if target not in targets:
            continue
        list_name = str(question.get("select_from_list_name", "")).strip()
        if not list_name:
            match = re.search(r"select_(?:multiple|one)\s+(.+)$", str(question.get("type", "")).strip())
            if match:
                list_name = match.group(1).strip()
        if list_name:
            list_to_target[list_name] = target

    result = {target: {} for target in targets}
    for choice in choices:
        if not isinstance(choice, dict):
            continue
        target = list_to_target.get(str(choice.get("list_name", "")).strip())
        code = str(choice.get("name", "")).strip()
        displayed_labels = labels(choice.get("label", ""))
        if not target or not code or not displayed_labels:
            continue
        displayed = displayed_labels[0].strip()
        result[target][code] = displayed
        result[target][norm_text(code)] = displayed
    return result


def translate_kobo_single_choice(value, choice_map: dict):
    if pd.isna(value) or not str(value).strip():
        return value
    raw = str(value).strip()
    return choice_map.get(raw) or choice_map.get(norm_text(raw)) or value


def translate_kobo_support_choices(value, choice_map: dict):
    """Translate a Kobo select_multiple code string into displayed labels."""
    if pd.isna(value) or not str(value).strip() or not choice_map:
        return value
    raw = str(value).strip()
    codes = [item for item in re.split(r"[\s;,|]+", raw) if item]
    labels = []
    for code in codes:
        matches = choice_map.get(code) or choice_map.get(norm_text(code))
        if matches:
            labels.extend(matches)
    if not labels:
        return value
    # Retain the authoritative stored codes as well as resolved display labels.
    # This prevents one unresolved choice from being discarded when other
    # choices in the same select_multiple response translate successfully.
    return raw + "; " + "; ".join(dict.fromkeys(labels))


@st.cache_data(show_spinner=False, ttl=KOBO_CACHE_TTL_SECONDS, max_entries=1)
def fetch_kobo_submissions(base_url: str, asset_uid: str, token: str, refresh_nonce: int = 0):
    """Fetch every page from Kobo KPI v2 and return raw records plus metadata."""
    del refresh_nonce  # Included only to provide an explicit cache-busting key.
    base_url = base_url.rstrip("/")
    url = f"{base_url}/api/v2/assets/{asset_uid}/data/"
    headers = {"Authorization": f"Token {token}", "Accept": "application/json"}
    records = []
    page_count = 0
    with requests.Session() as session:
        while url:
            response = session.get(url, headers=headers, timeout=KOBO_REQUEST_TIMEOUT_SECONDS)
            if response.status_code in {401, 403}:
                raise RuntimeError("Kobo rejected the credentials or this account cannot view submissions.")
            response.raise_for_status()
            payload = response.json()
            if isinstance(payload, list):  # Defensive compatibility with older responses.
                records.extend(payload)
                url = None
            else:
                records.extend(payload.get("results", []))
                url = payload.get("next")
            page_count += 1
            if page_count > 10000:
                raise RuntimeError("Kobo pagination exceeded the safety limit.")

    flattened = [flatten_kobo_record(item) for item in records]
    frame = pd.json_normalize(flattened, sep="/") if flattened else pd.DataFrame()
    # Automatically map Kobo XML names through the human-readable question
    # labels in the asset schema. Explicit configuration takes precedence.
    schema_map = fetch_kobo_schema_map(base_url, asset_uid, token)
    effective_map = {**schema_map, **configured_kobo_column_map()}
    applicable_map = {source: target for source, target in effective_map.items() if source in frame.columns}
    if applicable_map:
        frame = frame.rename(columns=applicable_map)

    # Resolve support select choices from the deployed Kobo choice list. This
    # is intentionally performed after field-name mapping so the source remains
    # a select_multiple field—not a guessed free-text classification.
    if "support_offered_text" in frame.columns:
        support_choice_map = fetch_kobo_support_choice_map(base_url, asset_uid, token)
        frame["support_offered_text"] = frame["support_offered_text"].map(
            lambda value: translate_kobo_support_choices(value, support_choice_map)
        )

    location_choice_maps = fetch_kobo_location_choice_maps(base_url, asset_uid, token)
    for target, choice_map in location_choice_maps.items():
        if target in frame.columns and choice_map:
            frame[target] = frame[target].map(
                lambda value, mapping=choice_map: translate_kobo_single_choice(value, mapping)
            )

    cfs_choice_maps = fetch_kobo_cfs_choice_maps(base_url, asset_uid, token)
    for target, choice_map in cfs_choice_maps.items():
        if target in frame.columns and choice_map:
            frame[target] = frame[target].map(
                lambda value, mapping=choice_map: translate_kobo_single_choice(value, mapping)
            )

    # Kobo JSON uses XLSForm XML names, often nested below group paths. If the
    # final path component is already one of our analysis names, use it safely.
    existing = set(frame.columns)
    leaf_renames = {}
    for column in frame.columns:
        leaf = str(column).split("/")[-1]
        if leaf in ANALYSIS_COLUMN_NAMES and leaf not in existing:
            leaf_renames[column] = leaf
            existing.add(leaf)
    if leaf_renames:
        frame = frame.rename(columns=leaf_renames)

    fetched_at = datetime.now(timezone.utc).isoformat()
    return frame, fetched_at, page_count


@st.cache_resource(show_spinner=False, ttl=KOBO_CACHE_TTL_SECONDS, max_entries=4)
def load_kobo_dashboard_data(base_url: str, asset_uid: str, token: str, refresh_nonce: int = 0):
    """Return one shared in-memory prepared dataset for all dashboard sessions.

    cache_resource avoids serializing and copying several DataFrames on every
    section/filter rerun, which is substantially faster for 17k+ submissions.
    The dashboard treats the returned frames as read-only.
    """
    raw_df, fetched_at, page_count = fetch_kobo_submissions(base_url, asset_uid, token, refresh_nonce)
    raw_count = int(len(raw_df))
    df, issue_long, support_long, game_long = prepare_data(raw_df)
    return raw_count, df, issue_long, support_long, game_long, fetched_at, page_count


def load_external_css(path: Path) -> None:
    if not path.exists():
        return
    try:
        css = path.read_text(encoding="utf-8")
        if css.strip():
            st.markdown(f"<style>{css}</style>", unsafe_allow_html=True)
    except Exception as exc:  # pragma: no cover - visual fallback only
        st.caption(f"Custom CSS could not be loaded: {exc}")


def image_to_data_uri(path: Path) -> str:
    """Return a base64 data URI for a local image, or an empty string if absent."""
    if not path.exists():
        return ""
    suffix = path.suffix.lower().lstrip(".") or "png"
    mime = "jpeg" if suffix in {"jpg", "jpeg"} else suffix
    try:
        encoded = base64.b64encode(path.read_bytes()).decode("utf-8")
        return f"data:image/{mime};base64,{encoded}"
    except Exception:
        return ""


def render_app_footer() -> None:
    logo_uri = image_to_data_uri(DEVELOPER_LOGO_PATH)
    logo_html = f'<img src="{logo_uri}" alt="ImpactLens Africa logo" />' if logo_uri else '<div class="developer-logo-fallback">ILA</div>'
    st.markdown(
        f"""
        <div class="app-footer">
            <div class="footer-brand">
                <div class="footer-logo">{logo_html}</div>
                <div>
                    <div class="footer-name">ImpactLens Africa</div>
                    <div class="footer-tagline">Turning Data Into Human Impact</div>
                </div>
            </div>
            <div class="footer-meta">
                <div>Developed by <strong>John Kul</strong>, MEAL Officer-Tdh</div>
                <div>{APP_VERSION}</div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )


@memoize_scalar
def norm_text(value) -> str:
    if pd.isna(value):
        return ""
    text = str(value).strip().lower()
    text = re.sub(r"[\r\n\t]+", " ", text)
    text = re.sub(r"[^a-z0-9]+", " ", text)
    return re.sub(r"\s+", " ", text).strip()


@memoize_scalar
def smart_title(value) -> str:
    if pd.isna(value) or str(value).strip() == "":
        return MISSING
    # Kobo sends choice codes (visual_impairment); archives hold labels
    # (Visual impairment). Underscores read as spaces, and stray separators
    # at either end are dropped, so both become "Visual Impairment".
    text = re.sub(r"\s+", " ", str(value).replace("_", " ")).strip().strip(",;:./-").strip()
    if not text:
        return MISSING
    parts = []
    for token in text.split():
        lead = re.match(r"^[^A-Za-z0-9]*", token).group(0)
        core = token[len(lead):]
        key = core.lower()
        if key in UPPER_TOKENS:
            core = "DRS" if key == "dras" else core.upper()
        elif key in LOWER_TOKENS:
            core = key
        else:
            core = core.capitalize()
        parts.append(lead + core)
    return " ".join(parts)


def label_variant_choice(variants: Dict[str, int]) -> str:
    """Pick one display label among spellings that differ only in case,
    underscores or punctuation: clean forms first, then the most common."""
    return min(
        variants,
        key=lambda label: (
            "_" in label,
            not label[:1].isalnum(),
            -variants[label],
            sum(not ch.isalnum() and ch != " " for ch in label),
            label,
        ),
    )


def unify_label_variants(series: pd.Series) -> pd.Series:
    """Map every spelling variant of a label onto one display version."""
    counts = series.dropna().astype(str).value_counts()
    groups: Dict[str, Dict[str, int]] = {}
    for label, count in counts.items():
        if label in {MISSING, REVIEW}:
            continue
        key = norm_text(label)
        if key:
            groups.setdefault(key, {})[label] = int(count)
    mapping = {}
    for variants in groups.values():
        if len(variants) > 1:
            chosen = label_variant_choice(variants)
            mapping.update({label: chosen for label in variants if label != chosen})
    return series.replace(mapping) if mapping else series


DISPLAY_LABEL_COLUMNS = (
    "disability_type_display", "external_referral_agency_clean", "referral_destination_grouped",
    "settlement_clean", "location_clean", "cfs_clean", "staff_clean",
)


def harmonise_display_labels(df, issue_long, support_long, game_long):
    """One display version per category in records and in the issue, support
    and game tables, so a value never splits into two rows or bars."""
    for column in DISPLAY_LABEL_COLUMNS:
        if column in df.columns:
            df[column] = unify_label_variants(df[column])
    frames = []
    for frame, column in ((issue_long, "issue_clean"), (support_long, "support_clean"), (game_long, "game_clean")):
        if column in frame.columns:
            unified = unify_label_variants(frame[column])
            if not unified.equals(frame[column]):
                frame = frame.assign(**{column: unified}).drop_duplicates()
        frames.append(frame)
    return (df, *frames)


def build_lookup(mapping: dict) -> dict:
    return {norm_text(k): v for k, v in mapping.items() if norm_text(k)}


STAFF_LOOKUP = build_lookup(STAFF_MAP)
LOCATION_LOOKUP = build_lookup(LOCATION_MAP)
CFS_LOOKUP = build_lookup(CFS_MAP)
GAME_LOOKUP = build_lookup(GAME_MAP)
ISSUE_OTHER_LOOKUP = build_lookup(ISSUE_OTHER_MAP)


@memoize_scalar
def yes_no(value) -> str:
    if pd.isna(value):
        return MISSING
    num = pd.to_numeric(value, errors="coerce")
    if pd.notna(num):
        return "Yes" if float(num) == 1 else "No" if float(num) == 0 else MISSING
    key = norm_text(value)
    if key in {"yes", "y", "1", "true", "consented", "consent", "i consent", "i agree", "agree", "agreed", "accepted", "accept", "given"}:
        return "Yes"
    if key in {"no", "n", "0", "false", "not consented", "do not consent", "dont consent", "declined", "decline", "refused", "refuse"}:
        return "No"
    return MISSING


def is_yes(value) -> bool:
    return yes_no(value) == "Yes"


@memoize_scalar
def clean_first_visit(value) -> str:
    """Clean first-visit responses that may be Yes/No or text labels."""
    yn = yes_no(value)
    if yn in {"Yes", "No"}:
        return yn
    key = norm_text(value)
    if not key:
        return MISSING

    no_patterns = [
        r"^no\b", r"\brepeat\b", r"\breturn", r"\breturning\b", r"\bvisited before\b",
        r"\bprevious", r"\balready", r"\bnot first\b", r"\bsecond\b", r"\bthird\b",
        r"\bfollow up\b", r"\bfollowup\b", r"\bsubsequent\b", r"\bagain\b",
        r"\bmore than once\b", r"\bvisited cfs before\b",
    ]
    if any(re.search(pattern, key) for pattern in no_patterns):
        return "No"

    yes_patterns = [
        r"^yes\b", r"\bfirst\b", r"\b1st\b", r"\bone time\b", r"\bnew visit\b",
        r"\bnew visitor\b", r"\bfirst time\b", r"\bfirst timer\b", r"\bnever visited\b",
    ]
    if any(re.search(pattern, key) for pattern in yes_patterns):
        return "Yes"

    return MISSING


@memoize_scalar
def nonmissing_value(value) -> bool:
    if pd.isna(value):
        return False
    text = str(value).strip()
    if not text:
        return False
    return norm_text(text) not in {"", "missing unspecified", "missing", "nan", "none", "na", "n a"}


def first_visit_candidate_columns(df: pd.DataFrame) -> List[str]:
    """Find possible first-visit columns even if raw headers vary slightly."""
    candidates: List[str] = []
    for col in df.columns:
        key = norm_text(col)
        if col == "first_visit_tdh_cfs":
            candidates.insert(0, col)
            continue
        # Avoid unrelated columns but catch raw survey variants.
        if "first" in key and "visit" in key:
            candidates.append(col)
        elif "tdh" in key and "cfs" in key and "visit" in key:
            candidates.append(col)
    # preserve order and remove duplicates
    seen = set()
    out = []
    for col in candidates:
        if col not in seen:
            seen.add(col)
            out.append(col)
    return out


def combine_first_visit_source(row: pd.Series, candidate_cols: List[str]):
    for col in candidate_cols:
        if col in row.index and nonmissing_value(row.get(col)):
            return row.get(col)
    return None


def repair_first_visit_columns(data: pd.DataFrame) -> pd.DataFrame:
    """Ensure first_visit_clean is populated from the direct Yes/No field.

    This is intentionally conservative: it uses first_visit_tdh_cfs as the source
    of truth where available. If a changed XLSForm export left that field empty
    but kept a raw first-visit column, it falls back to that raw column.
    """
    if data.empty:
        return data
    out = data.copy()

    candidate_cols = []
    for preferred in ["first_visit_tdh_cfs", "first_visit_source_raw"]:
        if preferred in out.columns:
            candidate_cols.append(preferred)
    for col in out.columns:
        key = norm_text(col)
        if col not in candidate_cols and "first" in key and "visit" in key:
            candidate_cols.append(col)

    if not candidate_cols:
        return out

    # First usable value across the candidate columns, column by column: the
    # same result as checking each row in turn, without a row-wise apply.
    source = pd.Series([None] * len(out), index=out.index, dtype=object)
    found = pd.Series(False, index=out.index)
    for col in candidate_cols:
        usable = out[col].map(nonmissing_value).astype(bool) & ~found
        if usable.any():
            source[usable] = out.loc[usable, col]
            found |= usable
    cleaned = source.map(yes_no)
    unresolved = cleaned.eq(MISSING) & source.map(nonmissing_value)
    if unresolved.any():
        cleaned.loc[unresolved] = source.loc[unresolved].map(clean_first_visit)

    # Only replace if the repair found usable Yes/No values.
    if cleaned.astype(str).isin(["Yes", "No"]).any():
        out["first_visit_source_raw"] = source
        out["first_visit_clean"] = cleaned
    return out


@memoize_scalar
def clean_gender(value) -> str:
    key = norm_text(value)
    if not key:
        return MISSING
    # Kobo JSON returns XLSForm choice *names*, not always their displayed
    # labels. Substring checks therefore cover codes such as intersex_child,
    # child_transgender and gender_non_binary after norm_text normalisation.
    contains_intersex = "intersex" in key or "inter sex" in key or "intersexual" in key
    contains_transgender = "transgender" in key or "trans gender" in key
    if contains_intersex and contains_transgender:
        # Preserve a combined form choice; do not arbitrarily split one response
        # into two identities or force it into only one category.
        return "Intersex / Transgender"
    if contains_intersex:
        return "Intersex"
    if contains_transgender or key in {"trans", "tg"}:
        return "Transgender"
    if "non binary" in key or "nonbinary" in key or key in {"nb", "genderqueer"}:
        return "Non-binary"
    if key in {"girl", "girls", "female", "f", "girl child", "female child"} or key.startswith("girl "):
        return "Girls"
    if key in {"boy", "boys", "male", "m", "boy child", "male child"} or key.startswith("boy "):
        return "Boys"
    if key in {"other", "others", "other specify", "prefer to self describe", "self described"}:
        return "Other / self-described"
    return MISSING


def fuzzy_harmonize(value, lookup: dict, cutoff: float = 0.86, fallback_title: bool = True) -> str:
    key = norm_text(value)
    if not key:
        return MISSING
    if key in lookup:
        return lookup[key]
    candidates = sorted(set(lookup.values()))
    best_score, best_match = 0.0, None
    for candidate in candidates:
        score = SequenceMatcher(None, key, norm_text(candidate)).ratio()
        if score > best_score:
            best_score, best_match = score, candidate
    if best_match and best_score >= cutoff:
        return best_match
    return smart_title(value) if fallback_title else str(value)


AGENCY_PHRASES = sorted(
    ((norm_text(alias), partner) for partner, aliases in AGENCY_PARTNERS.items() for alias in aliases),
    key=lambda item: -len(item[0].split()),
)
AGENCY_FUZZY = {alias: partner for alias, partner in AGENCY_PHRASES if " " not in alias and len(alias) >= 4}
AGENCY_ORDER = {partner: i for i, partner in enumerate(AGENCY_PARTNERS)}
AGENCY_REVIEW = "Other (needs review)"


@memoize_scalar
def agency_partners(value) -> Tuple[Tuple[str, ...], Tuple[str, ...]]:
    """Partners named in a written agency answer, and any words left unmatched."""
    tokens = norm_text(value).split()
    found = set()
    used = [False] * len(tokens)
    # Longest names first, so "kenya red cross" wins over "red cross".
    for alias, partner in AGENCY_PHRASES:
        words = alias.split()
        for i in range(len(tokens) - len(words) + 1):
            if not any(used[i:i + len(words)]) and tokens[i:i + len(words)] == words:
                found.add(partner)
                for j in range(i, i + len(words)):
                    used[j] = True
    leftover = []
    for token, taken in zip(tokens, used):
        if taken or token in AGENCY_FILLER:
            continue
        close = get_close_matches(token, AGENCY_FUZZY, n=1, cutoff=0.8) if len(token) >= 4 else []
        if close:
            found.add(AGENCY_FUZZY[close[0]])
        else:
            leftover.append(token)
    ordered = tuple(sorted(found, key=lambda partner: AGENCY_ORDER[partner]))
    return ordered, tuple(leftover)


@memoize_scalar
def clean_referral_agency(value) -> str:
    key = norm_text(value)
    if not key:
        return MISSING
    if key in AGENCY_UNKNOWN:
        return "Unknown"
    partners, _ = agency_partners(value)
    return " + ".join(partners) if partners else AGENCY_REVIEW


AGENCY_NOT_RECORDED = "Agency not recorded"
EXTERNAL_DESTINATION = "External referrals"


def external_agency_referrals(referrals: pd.DataFrame) -> pd.DataFrame:
    """The referrals counted as "External referrals", each with its agency.

    Built from the destination, not from whether an agency was typed, so the
    agency table always adds up to the External referrals row. Referrals with
    a blank or unknown agency are kept under one visible label."""
    if referrals.empty or "referral_destination_grouped" not in referrals.columns:
        return referrals.iloc[0:0]
    ext = referrals[referrals["referral_destination_grouped"].astype(str).eq(EXTERNAL_DESTINATION)].copy()
    agency = ext["external_referral_agency_clean"].astype(str)
    ext["external_referral_agency_clean"] = agency.where(~agency.isin([MISSING, "Unknown", REVIEW]), AGENCY_NOT_RECORDED)
    return ext


def agency_written_answers(data: pd.DataFrame) -> pd.DataFrame:
    """Each written agency answer, the partner name it was grouped under, and
    any words that matched no partner."""
    columns = ["Written answer", "Grouped as", "Unmatched words", "Records"]
    if data.empty or not {"external_referral_agency", "external_referral_agency_clean"}.issubset(data.columns):
        return pd.DataFrame(columns=columns)
    written = data[data["external_referral_agency"].map(nonmissing_value).astype(bool)]
    if written.empty:
        return pd.DataFrame(columns=columns)
    out = (
        pd.DataFrame({
            "Written answer": written["external_referral_agency"].map(lambda v: re.sub(r"\s+", " ", str(v)).strip()),
            "Grouped as": written["external_referral_agency_clean"].astype(str),
        })
        .value_counts()
        .reset_index(name="Records")
    )
    out["Unmatched words"] = [
        "" if grouped == "Unknown" else ", ".join(agency_partners(answer)[1])
        for answer, grouped in zip(out["Written answer"], out["Grouped as"])
    ]
    out["_order"] = out["Grouped as"].ne(AGENCY_REVIEW) * 2 + out["Unmatched words"].eq("")
    out = out.sort_values(["_order", "Records", "Written answer"], ascending=[True, False, True])
    return out[columns].reset_index(drop=True)


@memoize_scalar
def clean_staff(value) -> str:
    return fuzzy_harmonize(value, STAFF_LOOKUP, cutoff=0.88)


@memoize_scalar
def clean_issue_other(value) -> str:
    """Map free-text issue-other responses back to the main core issue list.

    This prevents many small spelling/phrase variants from appearing as separate
    issues in the Nature of Issues Reported table.
    """
    key = norm_text(value)
    if not key:
        return MISSING

    if key in ISSUE_OTHER_LOOKUP:
        return ISSUE_OTHER_LOOKUP[key]

    for pattern, label in ISSUE_KEYWORD_RULES:
        if re.search(pattern, key):
            return label

    # Fuzzy match against both manually mapped variants and the official core issue labels.
    candidates = sorted(set(ISSUE_OTHER_LOOKUP.values()) | set(CORE_ISSUE_VALUES))
    best_score, best_match = 0.0, None
    for candidate in candidates:
        if candidate == REVIEW:
            continue
        score = SequenceMatcher(None, key, norm_text(candidate)).ratio()
        if score > best_score:
            best_score, best_match = score, candidate

    if best_match and best_score >= 0.72:
        return best_match

    # Last-resort: keep unknown protection-related free text under the core protection bucket
    # instead of creating one-off hanging issue categories.
    return "Reporting a protection concern"


def first_available(row: pd.Series, columns: Iterable[str]):
    for col in columns:
        if col in row.index:
            val = row.get(col)
            if pd.notna(val) and str(val).strip():
                return val
    return None


def extract_numeric_age(value):
    if pd.isna(value):
        return None
    num = pd.to_numeric(value, errors="coerce")
    if pd.notna(num):
        return float(num)

    # The source column contains both individual ages (for example, "7 yrs")
    # and pre-grouped responses (for example, "5-11 yrs"). Use the midpoint
    # for a stated range so it is assigned to the matching canonical band.
    text = str(value).strip().lower()
    range_match = re.search(r"(\d+(?:\.\d+)?)\s*(?:-|–|—|to)\s*(\d+(?:\.\d+)?)", text)
    if range_match:
        lower = float(range_match.group(1))
        upper = float(range_match.group(2))
        return (lower + upper) / 2

    # Handle textual single-age values and open-ended bands such as
    # "50 yrs and above", "50+", or "aged 18 years".
    single_age_match = re.search(r"\d+(?:\.\d+)?", text)
    if single_age_match:
        return float(single_age_match.group(0))
    return None


def age_group(value) -> str:
    age = extract_numeric_age(value)
    if age is None:
        return MISSING
    if 0 <= age < 5:
        return "0-4 years"
    if 5 <= age < 12:
        return "5-11 years"
    if 12 <= age < 18:
        return "12-17 years"
    if 18 <= age < 25:
        return "18-24 years"
    if 25 <= age < 50:
        return "25-49 years"
    if age >= 50:
        return "50 years and above"
    return MISSING


@memoize_scalar
def clean_referral_destination(value) -> str:
    key = norm_text(value)
    if not key:
        return MISSING
    if key == "pss" or "psychosocial" in key:
        return "PSS"
    if "case" in key:
        return "Case Management"
    if "empower" in key:
        return "Empowerment"
    if "external" in key:
        return "External referrals"
    return smart_title(value)


@memoize_scalar
def clean_location(value) -> str:
    """Apply the approved settlement-location taxonomy to labels or XML codes."""
    key = norm_text(value)
    if not key:
        return MISSING
    if "hagadera" in key:
        return "Hagadera Camp"
    if "dagahaley" in key:
        return "Dagahaley Camp"
    if re.search(r"\bifo\s*(2|two)\b", key):
        return "Ifo 2"
    if "ifo main" in key or re.search(r"\bifo\s*(1|one)\b", key):
        return "Ifo Main"
    if "dadaab" in key and "host" in key:
        return "Dadaab Host Community"
    if "kalobeyei" in key and "village 1" in key:
        return "Kalobeyei Village 1"
    if "kalobeyei" in key and "village 2" in key:
        return "Kalobeyei Village 2"
    if "kalobeyei" in key and "village 3" in key:
        return "Kalobeyei Village 3"
    if "kalobeyei" in key and "reception" in key:
        return "Kalobeyei Reception Centre"
    if "kalobeyei" in key and "host" in key:
        return "Kalobeyei Host Community"
    if key in LOCATION_LOOKUP:
        return LOCATION_LOOKUP[key]
    return fuzzy_harmonize(value, LOCATION_LOOKUP, cutoff=0.86)


@memoize_scalar
def clean_settlement(value) -> str:
    """Normalize Kobo camp/settlement choice labels and XML codes."""
    key = norm_text(value)
    if not key:
        return MISSING
    if "dadaab" in key:
        return "Dadaab Refugee Camp"
    if "kalobeyei" in key:
        return "Kalobeyei Settlement"
    return smart_title(str(value).replace("_", " "))


@memoize_scalar
def clean_cfs(value) -> str:
    """Convert CFS labels or underscored XML codes to user-facing names."""
    key = norm_text(value)
    if not key:
        return MISSING
    if key in CFS_LOOKUP:
        return CFS_LOOKUP[key]
    # XML identifiers become readable tokens after norm_text; title the result
    # while preserving CFS and common location acronyms consistently.
    readable = key.replace("cfs", "CFS")
    parts = []
    for token in readable.split():
        if token == "CFS":
            parts.append(token)
        elif token in {"ifo"}:
            parts.append(token.capitalize())
        else:
            parts.append(token.capitalize())
    return " ".join(parts)


DISABILITY_REVIEW = "Other (needs review)"

# Written-in "Other" answers are grouped onto the form's own categories by
# keyword. Order matters: the first category with a matching word wins, and
# the long form choice texts (Down syndrome mentions "eyes", Neurological
# mentions "learning disability") are matched before the body-part words.
# A keyword matches a whole word or the start of one ("mental" matches
# "mentally"); words of 3 letters or fewer must match exactly ("ear" does not
# match "early"). To regroup an answer, add a word to the right list.
DISABILITY_KEYWORDS = (
    ("Down syndrome", ("downsyndrome", "down syndrome", "trisomy")),
    ("Neurological impairments", (
        "neurological", "adhd", "autism", "autistic", "bipolar", "dyslexia", "intellectual", "learning",
        "mental", "psychiatric", "psychological", "psychosocial", "psycho", "trauma", "torture",
        "epilepsy", "epileptic", "seizure", "convulsion", "hyperactive", "slow learner",
        "fits", "slow", "behaviour", "behavior", "concentrat", "memory", "stress", "depress",
        "anxiety", "madness", "insane", "retard",
    )),
    ("Chronic illnesses", (
        "chronic", "diabetes", "diabetic", "blood pressure", "hypertension", "asthma", "sickle",
        "hiv", "heart", "kidney", "cancer", "tuberculosis", "anaemia", "anemia", "liver",
    )),
    ("Albinism", ("albinism", "albino")),
    ("Visual Impairment", (
        "visual", "vision", "eye", "eyes", "blind", "sight", "see", "seeing", "squint", "cataract",
    )),
    # "hear" also starts "heart", but Chronic illnesses is checked first.
    ("Hearing Impairment", ("hearing", "hear", "deaf", "ear", "ears")),
    ("Speech Difficulty", ("speech", "speak", "talk", "mute", "dumb", "stammer", "stutter", "voice")),
    ("Physical Disability", (
        "physical", "leg", "legs", "arm", "arms", "hand", "limb", "walk", "lame", "cripple", "paraly",
        "polio", "amputee", "amputat", "wheelchair", "mobility", "cerebral palsy", "spine", "spinal",
        "foot", "feet", "hip", "knee", "finger", "deform", "crawl", "fracture", "hunchback",
    )),
)
DISABILITY_FUZZY_WORDS = {
    word: category
    for category, words in DISABILITY_KEYWORDS
    for word in words
    if " " not in word and len(word) >= 5
}


def disability_keyword_category(key: str) -> Optional[str]:
    """Category for a normalised answer, or None when no keyword fits."""
    tokens = key.split()
    padded = f" {key} "
    for category, words in DISABILITY_KEYWORDS:
        for word in words:
            if " " in word:
                if f" {word} " in padded:
                    return category
            elif len(word) <= 3:
                if word in tokens:
                    return category
            elif any(token.startswith(word) for token in tokens):
                return category
    # Misspellings such as "mentaly", "epilepcy" or "visaul".
    for token in tokens:
        if len(token) >= 5:
            close = get_close_matches(token, DISABILITY_FUZZY_WORDS, n=1, cutoff=0.8)
            if close:
                return DISABILITY_FUZZY_WORDS[close[0]]
    return None


@memoize_scalar
def clean_disability_type(value) -> str:
    key = norm_text(value)
    if not key:
        return MISSING
    if key in {"other", "others", "specify other"}:
        return DISABILITY_REVIEW
    return disability_keyword_category(key) or DISABILITY_REVIEW


def disability_written_answers(data: pd.DataFrame) -> pd.DataFrame:
    """Written-in disability answers and the category each was grouped into."""
    columns = ["Written answer", "Grouped as", "Records"]
    needed = {"disability_type", "disability_type_source", "disability_type_display"}
    if data.empty or not needed.issubset(data.columns):
        return pd.DataFrame(columns=columns)
    written = data[data["disability_type"].map(norm_text).isin({"", "other", "others", "specify other"})]
    written = written[written["disability_type_display"].astype(str).ne(MISSING)]
    written = written[written["disability_type_source"].map(nonmissing_value).astype(bool)]
    if written.empty:
        return pd.DataFrame(columns=columns)
    out = (
        pd.DataFrame({
            "Written answer": written["disability_type_source"].map(smart_title),
            "Grouped as": written["disability_type_display"].astype(str),
        })
        .value_counts()
        .reset_index(name="Records")
    )
    # Answers needing review first, then the largest groups.
    out["_review"] = out["Grouped as"].ne(DISABILITY_REVIEW)
    out = out.sort_values(["_review", "Records", "Written answer"], ascending=[True, False, True])
    return out.drop(columns="_review").reset_index(drop=True)


@memoize_scalar
def is_game_placeholder(value) -> bool:
    return norm_text(value) in GAME_PLACEHOLDERS


@memoize_scalar
def clean_game_label(value) -> str:
    key = norm_text(value)
    if not key:
        return MISSING
    # "Other Option" is not an activity. It is only a trigger telling us to use
    # game_other_specify, so it must never appear as its own row in the table.
    if key in GAME_PLACEHOLDERS:
        return MISSING
    if key in GAME_LOOKUP:
        return GAME_LOOKUP[key]
    for pattern, label in GAME_KEYWORD_RULES:
        if re.search(pattern, key):
            return label
    harmonized = fuzzy_harmonize(value, GAME_LOOKUP, cutoff=0.78)
    return MISSING if norm_text(harmonized) in GAME_PLACEHOLDERS else harmonized


def extract_game_labels(*values) -> Tuple[str, ...]:
    """Game labels for one response, in the same order as before caching,
    so long tables and tie-breaks stay exactly as they were."""
    try:
        return _game_labels_cached(values)
    except TypeError:
        return tuple(_game_labels(*values))


@functools.lru_cache(maxsize=65536, typed=True)
def _game_labels_cached(values) -> Tuple[str, ...]:
    return tuple(_game_labels(*values))


def _game_labels(*values) -> Set[str]:
    labels: Set[str] = set()
    real_values = [v for v in values if pd.notna(v) and not is_game_placeholder(v)]
    combined = " ".join(str(v) for v in real_values)
    key_full = norm_text(combined)
    if not key_full:
        return labels
    if re.search(r"\bsee\s*-?\s*saw\b|\bseesaw\b", key_full) and re.search(r"\bslider?\b|\bsliding\b", key_full):
        labels.add("See-saw / Slider")
    for pattern, label in GAME_KEYWORD_RULES:
        if re.search(pattern, key_full):
            labels.add(label)
    for value in real_values:
        for part in split_multi_response_text(value):
            label = clean_game_label(part)
            if label not in {MISSING, REVIEW, "None"}:
                labels.add(label)
    if "See-saw" in labels and "Slider" in labels:
        labels.discard("See-saw"); labels.discard("Slider"); labels.add("See-saw / Slider")
    labels.discard("None")
    labels.discard("Other Option")
    labels.discard("Other")
    return labels


def clean_game(row: pd.Series) -> str:
    labels = extract_game_labels(row.get("games_played", None), row.get("game_other_specify", None))
    return "; ".join(sorted(labels)) if labels else MISSING


def file_slug(value: str) -> str:
    slug = re.sub(r"[^a-zA-Z0-9]+", "_", str(value)).strip("_").lower()
    return slug[:90] or "dashboard_export"


def df_signature(df: pd.DataFrame) -> str:
    if df.empty:
        return "empty"
    safe = df.astype(str).fillna("")
    meta = f"{safe.shape}|{'|'.join(safe.columns)}".encode("utf-8", errors="ignore")
    hashes = pd.util.hash_pandas_object(safe, index=True).values.tobytes()
    return hashlib.md5(meta + hashes).hexdigest()[:12]


def privacy_safe_export(data: pd.DataFrame) -> pd.DataFrame:
    """Return an export frame with direct identifiers removed."""
    sensitive = [column for column in data.columns if column in PII_COLUMNS or str(column).startswith("__")]
    public = data.drop(columns=sensitive, errors="ignore").copy()
    public.attrs.pop("private_reconciliation_audit", None)
    return public


@st.cache_data(show_spinner=False, max_entries=16)
def source_content_fingerprint(path: str, file_size: int, modified_time_ns: int) -> str:
    """Return a deployment-stable identity for the source workbook.

    The size and timestamp are cache arguments so ordinary Streamlit reruns do
    not reread the file.  The returned identity is based on file content, so a
    prepared cache remains valid when a deployment changes the checkout path or
    timestamp without changing the workbook itself.
    """
    digest = hashlib.sha256()
    with Path(path).open("rb") as source:
        for chunk in iter(lambda: source.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()

# -----------------------------------------------------------------------------
# Data loading and preparation
# -----------------------------------------------------------------------------
@st.cache_data(show_spinner=False, ttl=300)
def read_file_cached(path: str, modified_time: float) -> pd.DataFrame:
    p = Path(path)
    if p.suffix.lower() in {".xlsx", ".xls"}:
        return pd.read_excel(p)
    return pd.read_csv(p)



def harmonize_input_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Standardise the dataset to the analysis-column schema.

    The online form can export either raw question labels, transformed analysis
    column names, or both. If both exist, the analysis column is kept and missing
    values are filled from the raw column. This prevents a blank transformed
    column from overriding a populated raw survey column.
    """
    out = df.copy()
    out.columns = [str(c).strip() for c in out.columns]

    stripped_map = {str(k).strip(): v for k, v in RAW_TO_TRANSFORMED_COLUMNS.items()}
    normalized_map = {norm_text(k): v for k, v in RAW_TO_TRANSFORMED_COLUMNS.items()}

    def missing_mask(series: pd.Series) -> pd.Series:
        return (
            series.isna()
            | series.astype(str).str.strip().eq("")
            | series.astype(str).str.strip().str.lower().isin(["nan", "none", "na", "n/a", "missing / unspecified"])
        )

    # First pass: rename raw columns to analysis names when the analysis column
    # is not already present.
    rename_map = {}
    existing = set(out.columns)
    for col in list(out.columns):
        col_str = str(col).strip()
        target = stripped_map.get(col_str) or normalized_map.get(norm_text(col_str))
        if not target or col == target:
            continue
        if target not in existing:
            rename_map[col] = target
            existing.add(target)

    if rename_map:
        out = out.rename(columns=rename_map)

    # Second pass: if both raw and analysis columns exist, fill missing analysis
    # values from the raw column and then remove the duplicate raw column.
    for raw_col, target in stripped_map.items():
        raw_col = str(raw_col).strip()
        if raw_col in out.columns and target in out.columns and raw_col != target:
            mask = missing_mask(out[target])
            if mask.any():
                out.loc[mask, target] = out.loc[mask, raw_col]
            out = out.drop(columns=[raw_col])

    # Third pass: handle punctuation variants through normalized matching.
    for col in list(out.columns):
        target = normalized_map.get(norm_text(col))
        if target and target in out.columns and col != target:
            mask = missing_mask(out[target])
            if mask.any():
                out.loc[mask, target] = out.loc[mask, col]
            out = out.drop(columns=[col])
        elif target and target not in out.columns and col != target:
            out = out.rename(columns={col: target})

    # Enforce one deterministic column per analysis name. A newly introduced
    # Kobo attribute can therefore never shift fields by position or create
    # ambiguous duplicate targets. Earlier populated sources take precedence;
    # later duplicates only fill blanks.
    if out.columns.duplicated().any():
        coalesced = {}
        for position, column in enumerate(out.columns):
            source = out.iloc[:, position]
            if column not in coalesced:
                coalesced[column] = source.copy()
            else:
                mask = missing_mask(coalesced[column])
                coalesced[column] = coalesced[column].where(~mask, source)
        out = pd.DataFrame(coalesced, index=out.index)

    out.attrs["schema_contract_version"] = SCHEMA_CONTRACT_VERSION
    out.attrs["unmapped_source_columns"] = sorted(
        str(column) for column in out.columns if str(column) not in ANALYSIS_COLUMN_NAMES
        and str(column) not in INTERNAL_FIELDS and not str(column).startswith("__")
    )

    return out


def ensure_column(df: pd.DataFrame, column: str, default=None) -> None:
    """Create a missing expected column so preparation does not fail."""
    if column not in df.columns:
        df[column] = default


def split_multi_response_text(value) -> List[str]:
    if pd.isna(value) or str(value).strip() == "":
        return []
    text = str(value)
    # Keep slash inside known labels by first normalizing common XLSForm separators.
    parts = re.split(r"[;|\n\r]+|,(?=\s*[A-Za-z])", text)
    return [p.strip() for p in parts if p and p.strip()]


ISSUE_TEXT_ALIASES = {
    "new arrival lack of card": "New arrival / Lack of card",
    "new arrival": "New arrival / Lack of card",
    "lack of card": "New arrival / Lack of card",
    "persons in need of profiling registration by unhcr": "Needs profiling / registration by UNHCR",
    "person in need of profiling registration by unhcr": "Needs profiling / registration by UNHCR",
    "need profiling registration unhcr": "Needs profiling / registration by UNHCR",
    "parents seperated": "Parents separated",
    "parents separated": "Parents separated",
    "psychosocial support": "Psychosocial support",
    "reporting a protection concern": "Reporting a protection concern",
}


def extract_issue_labels_from_text(value) -> Tuple[str, ...]:
    """Issue labels for one response, in the same order as before caching."""
    return _issue_labels_cached(value)


@memoize_scalar
def _issue_labels_cached(value) -> Tuple[str, ...]:
    return tuple(_issue_labels(value))


def _issue_labels(value) -> Set[str]:
    labels: Set[str] = set()
    key_full = norm_text(value)
    if not key_full:
        return labels

    # Whole-cell alias and keyword checks first, because some exports keep multi-selects in one cell.
    for alias, label in ISSUE_TEXT_ALIASES.items():
        if alias in key_full:
            labels.add(label)
    for label in CORE_ISSUE_VALUES:
        if norm_text(label) in key_full:
            labels.add(label)
    for pattern, label in ISSUE_KEYWORD_RULES:
        if re.search(pattern, key_full):
            labels.add(label)

    # Then process individual separated tokens.
    for part in split_multi_response_text(value):
        cleaned = clean_issue_other(part)
        if cleaned not in {MISSING, REVIEW}:
            labels.add(cleaned)
    return labels


SUPPORT_TEXT_ALIASES = {
    "psychological first aid": "Psychological First Aid",
    "psychological firstaid": "Psychological First Aid",
    "psychological aid": "Psychological First Aid",
    "psychosocial first aid": "Psychological First Aid",
    "psycological first aid": "Psychological First Aid",
    "psychlogical first aid": "Psychological First Aid",
    "phychological first aid": "Psychological First Aid",
    "first aid": "Psychological First Aid",
    "pfa": "Psychological First Aid",
    "play and art therapy": "Play and art therapy",
    "play art therapy": "Play and art therapy",
    "art therapy": "Play and art therapy",
    "psychoeducation": "Psychoeducation",
    "psycho education": "Psychoeducation",
    "none": "None",
}


def extract_support_labels_from_text(value) -> Set[str]:
    labels: Set[str] = set()
    key_full = norm_text(value)
    if not key_full:
        return labels
    # Kobo select_multiple responses use XML choice codes and may combine them
    # in one space-separated string. Recognise both human labels and resilient
    # code/abbreviation patterns before processing individual display values.
    if re.search(r"\bpfa\b", key_full) or (
        "first aid" in key_full
        and any(token in key_full for token in ["psych", "psyc", "phych", "psychosocial"])
    ):
        labels.add("Psychological First Aid")
    for alias, label in SUPPORT_TEXT_ALIASES.items():
        if alias in key_full:
            labels.add(label)
    for part in split_multi_response_text(value):
        key = norm_text(part)
        if key in SUPPORT_TEXT_ALIASES:
            labels.add(SUPPORT_TEXT_ALIASES[key])
    return labels


def disability_type_source(row: pd.Series):
    dtype = row.get("disability_type", None)
    other = row.get("disability_type_other", None)
    if norm_text(dtype) in {"other", "others", "specify other"} and norm_text(other):
        return other
    return dtype if norm_text(dtype) else other


def prepare_data(raw_df: pd.DataFrame) -> Tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    df = harmonize_input_columns(raw_df)
    schema_extras = list(df.attrs.get("unmapped_source_columns", []))
    df.insert(0, "record_id", range(1, len(df) + 1))

    expected_defaults = {
        "today": None,
        "username": None,
        "deviceid": None,
        "phonenumber": None,
        "information_statement": None,
        "date": pd.NaT,
        "consent": "Yes",
        "staff_filling_form": MISSING,
        "child_gender": MISSING,
        "child_age": None,
        "child_living_with_disability": MISSING,
        "disability_type": None,
        "disability_type_other": None,
        "first_visit_tdh_cfs": MISSING,
        "referral_made": MISSING,
        "referral_destination": None,
        "external_referral_agency": None,
        "camp_of_information_seeking": None,
        "specific_camp_location": None,
        "camp_location_alt": None,
        "exact_registered_location": None,
        "child_friendly_space_visited": None,
        "cfs_visited": None,
        "games_played": None,
        "game_other_specify": None,
        "take5_activities_integrated": MISSING,
        "issue_other": None,
        "issue_other_specify": None,
        "nature_issues_reported_text": None,
        "support_offered_text": None,
        "child_name": None,
        "child_individual_number": None,
        "caregiver_parent_names": None,
        "caregiver_parent_phone": None,
        "end_note": None,
        "gps_location": None,
        "id": None,
        "uuid": None,
        "submission_time": None,
        "validation_status": None,
        "notes": None,
        "status": None,
        "submitted_by": None,
        "version": None,
        "tags": None,
        "root_uuid": None,
        "index": None,
    }
    for col, default in expected_defaults.items():
        ensure_column(df, col, default)

    first_visit_candidates = first_visit_candidate_columns(df)
    df["first_visit_source_raw"] = df.apply(lambda row: combine_first_visit_source(row, first_visit_candidates), axis=1)

    # Use Kobo's `today` value as the dashboard reporting date. Preserve the
    # manually entered date for audit, and fall back to server submission time
    # then entered date only where `today` is unavailable.
    df["entered_date"] = pd.to_datetime(df["date"], errors="coerce").dt.normalize()
    df["today_date"] = pd.to_datetime(df["today"], errors="coerce").dt.normalize()
    submission_date = (
        pd.to_datetime(df["submission_time"], errors="coerce", utc=True)
        .dt.tz_convert(None)
        .dt.normalize()
    )
    df["date"] = df["today_date"].combine_first(submission_date).combine_first(df["entered_date"])
    df["date_source"] = pd.Series("Entered date fallback", index=df.index, dtype="string")
    df.loc[submission_date.notna(), "date_source"] = "Submission time fallback"
    df.loc[df["today_date"].notna(), "date_source"] = "Kobo today"
    df["month"] = df["date"].dt.to_period("M").astype("string")
    df["consent_clean"] = df["consent"].map(yes_no)
    # Analyse only records where consent was given. Consent = No rows are skipped in the form.
    df = df[df["consent_clean"] == "Yes"].copy()

    df["staff_clean"] = df["staff_filling_form"].map(clean_staff)
    df["gender_clean"] = df["child_gender"].map(clean_gender)
    df["disability_status_clean"] = df["child_living_with_disability"].map(yes_no)
    # Use strict Yes/No semantics for this field: Yes = First visit, No = Repeat visit.
    df["first_visit_clean"] = df["first_visit_source_raw"].map(yes_no)
    unresolved_first_visit = df["first_visit_clean"].eq(MISSING) & df["first_visit_source_raw"].map(nonmissing_value)
    if unresolved_first_visit.any():
        df.loc[unresolved_first_visit, "first_visit_clean"] = df.loc[unresolved_first_visit, "first_visit_source_raw"].map(clean_first_visit)
    df["referral_made_clean"] = df["referral_made"].map(yes_no)
    df["referral_destination_grouped"] = df["referral_destination"].map(clean_referral_destination)
    # Fuzzy matching is relatively expensive. Most datasets repeat the same
    # locations/agencies many times, so harmonise each distinct value once.
    agency_values = df["external_referral_agency"].drop_duplicates()
    agency_map = {value: clean_referral_agency(value) for value in agency_values}
    df["external_referral_agency_clean"] = df["external_referral_agency"].map(agency_map)
    df["age_clean"] = df["child_age"].map(extract_numeric_age)
    df["age_group"] = df["child_age"].map(age_group)
    df["disability_type_source"] = df.apply(disability_type_source, axis=1)
    df["disability_type_display"] = df["disability_type_source"].map(clean_disability_type)
    df.loc[df["disability_status_clean"].astype(str) != "Yes", "disability_type_display"] = MISSING

    df["settlement_clean"] = df["camp_of_information_seeking"].map(clean_settlement)
    # The form uses different select-one location questions by settlement:
    # Dadaab -> specific_camp_location; Kalobeyei -> camp_location_alt.
    # Select conditionally so a skipped/legacy field can never override the
    # settlement's authoritative location question.
    dadaab_candidates = df[["specific_camp_location", "camp_location_alt", "exact_registered_location"]].replace(r"^\s*$", pd.NA, regex=True)
    kalobeyei_candidates = df[["camp_location_alt", "specific_camp_location", "exact_registered_location"]].replace(r"^\s*$", pd.NA, regex=True)
    df["location_raw"] = dadaab_candidates.bfill(axis=1).iloc[:, 0]
    kalobeyei_mask = df["settlement_clean"].map(norm_text).str.contains("kalobeyei", na=False)
    df.loc[kalobeyei_mask, "location_raw"] = kalobeyei_candidates.loc[kalobeyei_mask].bfill(axis=1).iloc[:, 0]
    location_values = df["location_raw"].drop_duplicates()
    location_map = {value: clean_location(value) for value in location_values}
    df["location_clean"] = df["location_raw"].map(location_map)

    # Dadaab and Kalobeyei use different CFS select-one questions. Respect the
    # settlement skip logic instead of relying on a fixed first-nonblank order.
    dadaab_cfs_candidates = df[["child_friendly_space_visited", "cfs_visited"]].replace(r"^\s*$", pd.NA, regex=True)
    kalobeyei_cfs_candidates = df[["cfs_visited", "child_friendly_space_visited"]].replace(r"^\s*$", pd.NA, regex=True)
    df["cfs_raw"] = dadaab_cfs_candidates.bfill(axis=1).iloc[:, 0]
    df.loc[kalobeyei_mask, "cfs_raw"] = kalobeyei_cfs_candidates.loc[kalobeyei_mask].bfill(axis=1).iloc[:, 0]
    cfs_values = df["cfs_raw"].drop_duplicates()
    cfs_map = {value: clean_cfs(value) for value in cfs_values}
    df["cfs_clean"] = df["cfs_raw"].map(cfs_map)
    df["games_played_clean"] = df.apply(clean_game, axis=1)
    df["take5_integrated_clean"] = df["take5_activities_integrated"].map(yes_no)

    for col, order in [
        ("age_group", AGE_GROUP_ORDER),
        ("gender_clean", GENDER_ORDER),
        ("first_visit_clean", YES_NO_ORDER),
        ("disability_status_clean", YES_NO_ORDER),
        ("referral_made_clean", YES_NO_ORDER),
        ("take5_integrated_clean", YES_NO_ORDER),
        ("consent_clean", YES_NO_ORDER),
    ]:
        df[col] = pd.Categorical(df[col].astype(str), categories=order, ordered=True)

    issue_frames = []
    for col, label in ISSUE_COLUMNS.items():
        if col in df.columns:
            tmp = df.loc[df[col].map(is_yes), ["record_id"]].copy()
            tmp["issue_clean"] = label
            issue_frames.append(tmp)
    if "issue_other" in df.columns and "issue_other_specify" in df.columns:
        mask = df["issue_other"].map(is_yes) & df["issue_other_specify"].notna()
        tmp = df.loc[mask, ["record_id", "issue_other_specify"]].copy()
        tmp["issue_clean"] = tmp["issue_other_specify"].map(clean_issue_other)
        tmp = tmp[~tmp["issue_clean"].isin([MISSING, REVIEW])]
        issue_frames.append(tmp[["record_id", "issue_clean"]])
    if "nature_issues_reported_text" in df.columns:
        text_rows = []
        for record_id, value in df[["record_id", "nature_issues_reported_text"]].itertuples(index=False):
            for label in extract_issue_labels_from_text(value):
                if label not in {MISSING, REVIEW}:
                    text_rows.append({"record_id": record_id, "issue_clean": label})
        if text_rows:
            issue_frames.append(pd.DataFrame(text_rows))
    issue_long = pd.concat(issue_frames, ignore_index=True).drop_duplicates() if issue_frames else pd.DataFrame(columns=["record_id", "issue_clean"])

    # Reconstruct the expanded 0/1 support-choice columns from the authoritative
    # select_multiple response. Kobo JSON does not consistently expose the
    # Excel export's expanded choice columns, so relying only on those columns
    # can incorrectly produce zero counts (notably for PFA).
    parsed_support = df["support_offered_text"].map(extract_support_labels_from_text)
    for col, label in SUPPORT_COLUMNS.items():
        existing_selected = df[col].map(is_yes) if col in df.columns else pd.Series(False, index=df.index)
        selected_from_multi = parsed_support.map(lambda labels: label in labels)
        df[col] = (existing_selected | selected_from_multi).astype("int8")

    support_frames = []
    for col, label in SUPPORT_COLUMNS.items():
        if col in df.columns:
            tmp = df.loc[df[col].map(is_yes), ["record_id"]].copy()
            tmp["support_clean"] = label
            support_frames.append(tmp)
    if "support_offered_text" in df.columns:
        text_rows = []
        for record_id, value in df[["record_id", "support_offered_text"]].itertuples(index=False):
            for label in extract_support_labels_from_text(value):
                if label not in {MISSING, REVIEW}:
                    text_rows.append({"record_id": record_id, "support_clean": label})
        if text_rows:
            support_frames.append(pd.DataFrame(text_rows))
    support_long = pd.concat(support_frames, ignore_index=True).drop_duplicates() if support_frames else pd.DataFrame(columns=["record_id", "support_clean"])

    game_rows = []
    for record_id, raw_game, other_game in df[["record_id", "games_played", "game_other_specify"]].itertuples(index=False):
        for label in extract_game_labels(raw_game, other_game):
            if label not in {MISSING, REVIEW, "None"}:
                game_rows.append({"record_id": record_id, "game_clean": label})
    game_long = pd.DataFrame(game_rows).drop_duplicates().reset_index(drop=True) if game_rows else pd.DataFrame(columns=["record_id", "game_clean"])

    df, issue_long, support_long, game_long = harmonise_display_labels(df, issue_long, support_long, game_long)
    issues_combined = issue_long.groupby("record_id")["issue_clean"].apply(lambda x: "; ".join(sorted(set(x)))).rename("issues_combined")
    support_combined = support_long.groupby("record_id")["support_clean"].apply(lambda x: "; ".join(sorted(set(x)))).rename("support_combined")
    games_combined = game_long.groupby("record_id")["game_clean"].apply(lambda x: "; ".join(sorted(set(x)))).rename("games_combined")
    df = df.merge(issues_combined, on="record_id", how="left").merge(support_combined, on="record_id", how="left").merge(games_combined, on="record_id", how="left")
    df["issues_combined"] = df["issues_combined"].fillna(MISSING)
    df["support_combined"] = df["support_combined"].fillna(MISSING)
    df["games_combined"] = df["games_combined"].fillna(MISSING)

    df.attrs["schema_contract_version"] = SCHEMA_CONTRACT_VERSION
    df.attrs["unmapped_source_columns"] = schema_extras
    return df, issue_long, support_long, game_long


@st.cache_data(show_spinner=False, persist="disk", max_entries=8)
def load_dashboard_data_cached(path: str, source_fingerprint: str) -> Tuple[int, pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """Read and prepare the dataset in one cached step keyed by file content.

    Performance strategy:
    1. Use a persisted prepared-data pickle where possible. This avoids reading
       and re-harmonising the Excel file after app/server restarts.
    2. Use Streamlit cache for fast in-session reruns when users change filters
       or dashboard sections.
    3. Invalidate automatically when the source file content changes.
    """
    p = Path(path)
    source_path = str(p.resolve())
    source_file_name = p.name
    source_size = p.stat().st_size if p.exists() else None

    try:
        if PREPARED_DATA_PATH.exists():
            payload = pd.read_pickle(PREPARED_DATA_PATH)
            if (
                payload.get("cache_version") == PREPARED_CACHE_VERSION
                and payload.get("source_file_name") == source_file_name
                and payload.get("source_size") == source_size
                and payload.get("source_fingerprint") == source_fingerprint
            ):
                return (
                    int(payload.get("raw_count", len(payload["df"]))),
                    payload["df"],
                    payload["issue_long"],
                    payload["support_long"],
                    payload["game_long"],
                )
    except Exception:
        pass

    try:
        if PREPARED_CACHE_PATH.exists():
            payload = pd.read_pickle(PREPARED_CACHE_PATH)
            if (
                payload.get("cache_version") == PREPARED_CACHE_VERSION
                and payload.get("source_file_name") == source_file_name
                and payload.get("source_size") == source_size
                and payload.get("source_fingerprint") == source_fingerprint
            ):
                return (
                    int(payload.get("raw_count", len(payload["df"]))),
                    payload["df"],
                    payload["issue_long"],
                    payload["support_long"],
                    payload["game_long"],
                )
    except Exception:
        try:
            PREPARED_CACHE_PATH.unlink(missing_ok=True)
        except Exception:
            pass

    if p.suffix.lower() in {".xlsx", ".xls"}:
        raw_df = pd.read_excel(p)
    else:
        raw_df = pd.read_csv(p)

    raw_count = int(len(raw_df))
    df, issue_long, support_long, game_long = prepare_data(raw_df)
    payload = {
        "cache_version": PREPARED_CACHE_VERSION,
        "source_file_name": source_file_name,
        "source_path": source_path,
        "source_size": source_size,
        "source_fingerprint": source_fingerprint,
        "raw_count": raw_count,
        "df": df,
        "issue_long": issue_long,
        "support_long": support_long,
        "game_long": game_long,
    }

    try:
        pd.to_pickle(payload, PREPARED_CACHE_PATH)
        if Path(path).resolve().parent == DATA_DIR.resolve():
            DATA_DIR.mkdir(parents=True, exist_ok=True)
            pd.to_pickle(payload, PREPARED_DATA_PATH)
    except Exception:
        pass

    return raw_count, df, issue_long, support_long, game_long

# -----------------------------------------------------------------------------
# Table and chart utilities
# -----------------------------------------------------------------------------
def ordered_unique(series: pd.Series, order: Optional[List] = None) -> list:
    values = [v for v in series.dropna().astype(str).unique().tolist() if str(v).strip()]
    # Missing/unspecified is intentionally excluded from user-facing dashboard filters.
    # Consent-refused forms are removed, and blank skipped fields should not drive analysis views.
    values = [v for v in values if v != MISSING]
    if order:
        order_map = {str(v): i for i, v in enumerate(order)}
        return sorted(values, key=lambda v: (order_map.get(str(v), 999), str(v)))
    return sorted(values, key=lambda v: str(v))


def remove_missing_dimension_values(data: pd.DataFrame, columns: List[str]) -> pd.DataFrame:
    """Remove Missing/unspecified values from analytical dimensions.

    Missing values are still counted in the Data Quality section, but they are
    not shown as categories in dashboard analysis tables/charts.
    """
    if data.empty:
        return data
    # One combined mask: the same rows the step-by-step filters kept, without
    # copying the whole frame four times per column.
    keep = pd.Series(True, index=data.index)
    for col in columns:
        if col in data.columns:
            values = data[col]
            text = values.astype(str)
            keep &= values.notna() & text.str.strip().ne("") & text.ne(MISSING) & text.ne(REVIEW)
    return data[keep.to_numpy()]


def drop_empty_missing_axes(table: pd.DataFrame) -> pd.DataFrame:
    """Safety net to remove zero-total Missing/unspecified rows/columns."""
    if table.empty:
        return table
    out = table.copy()

    def label_has_missing(label) -> bool:
        if isinstance(label, tuple):
            return any(str(x) == MISSING for x in label)
        return str(label) == MISSING

    keep_rows = []
    for idx, row in out.iterrows():
        numeric_sum = pd.to_numeric(row, errors="coerce").fillna(0).sum()
        keep_rows.append(not label_has_missing(idx) and numeric_sum > 0)
    out = out.loc[keep_rows]

    keep_cols = []
    for col in out.columns:
        numeric_sum = pd.to_numeric(out[col], errors="coerce").fillna(0).sum()
        keep_cols.append(not label_has_missing(col) and numeric_sum > 0)
    out = out.loc[:, keep_cols]
    return out


def count_table(data: pd.DataFrame, columns: List[str], order_col: Optional[str] = None) -> pd.DataFrame:
    if data.empty or not all(c in data.columns for c in columns):
        return pd.DataFrame(columns=columns + ["Count"])
    clean = remove_missing_dimension_values(data[list(dict.fromkeys(columns))], columns)
    if clean.empty:
        return pd.DataFrame(columns=columns + ["Count"])
    out = clean.groupby(columns, observed=True).size().reset_index(name="Count")
    out = out[out["Count"] > 0]
    if order_col and order_col in out.columns:
        if order_col == "age_group":
            out[order_col] = pd.Categorical(out[order_col].astype(str), categories=[v for v in AGE_GROUP_ORDER if v != MISSING], ordered=True)
        out = out.sort_values([order_col, "Count"], ascending=[True, False])
    else:
        out = out.sort_values("Count", ascending=False)
    return out.reset_index(drop=True)


def multi_response_selections(long_data: pd.DataFrame, value_col: str) -> pd.Series:
    """Each record's distinct selections, sorted; "None" and missing values left out."""
    if long_data.empty or value_col not in long_data.columns or "record_id" not in long_data.columns:
        return pd.Series(dtype=object)
    # Use the same analytical exclusions as the main by-gender tables so totals reconcile.
    required_cols = [value_col] + (["gender_clean"] if "gender_clean" in long_data.columns else [])
    analytical = remove_missing_dimension_values(long_data[["record_id"] + required_cols], required_cols)
    cleaned = analytical[["record_id", value_col]].dropna().drop_duplicates().copy()
    cleaned = cleaned[~cleaned[value_col].astype(str).isin([MISSING, REVIEW, "None"])]
    if cleaned.empty:
        return pd.Series(dtype=object)
    return cleaned.groupby("record_id", observed=True)[value_col].agg(
        lambda vals: sorted(set(str(v) for v in vals if str(v).strip()))
    )


def multi_response_profile(per_record: pd.Series, singular: str, plural: str, top: int = 8) -> Dict:
    """Headline figures, children per number of selections, and how often the
    most common selections are reported together."""
    sizes = per_record.map(len)
    children = int(sizes.shape[0])
    buckets = sizes.clip(upper=5)
    names = {1: f"1 {singular}", 2: f"2 {plural}", 3: f"3 {plural}", 4: f"4 {plural}", 5: "5 or more"}
    distribution = pd.DataFrame({
        "Number": [names[n] for n in range(1, 6)],
        "Count": [int((buckets == n).sum()) for n in range(1, 6)],
    })
    distribution = distribution[distribution["Count"] > 0].reset_index(drop=True)
    distribution["Share %"] = (distribution["Count"] / max(children, 1) * 100).round(1)

    exploded = per_record.explode()
    leaders = exploded.value_counts().head(top).index.tolist()
    together = pd.DataFrame()
    if len(leaders) >= 2:
        # One row per child, one 0/1 column per leading selection.
        picked = exploded[exploded.isin(leaders)]
        rows = pd.factorize(picked.index)[0]
        cols = pd.Categorical(picked, categories=leaders).codes
        flags = np.zeros((rows.max() + 1, len(leaders)), dtype=np.int64)
        flags[rows, cols] = 1
        both = pd.DataFrame(flags.T @ flags, index=leaders, columns=leaders)
        base = pd.Series(both.values.diagonal(), index=leaders)
        together = both.div(base, axis=0).mul(100).round(0).astype(float)
        for name in leaders:
            together.loc[name, name] = float("nan")
    return {
        "children": children,
        "multiple": int((sizes >= 2).sum()),
        "average": float(sizes.mean()) if children else 0.0,
        "distribution": distribution,
        "together": together,
    }


def together_heatmap(together: pd.DataFrame, title: str) -> None:
    """Rows read across: of children with the row item, % who also have the column item."""
    fig = px.imshow(
        together, color_continuous_scale="Blues", zmin=0, zmax=100, aspect="auto", title=title,
        labels=dict(x="Also reported", y="Children reporting", color="%"),
    )
    fig.update_traces(
        hovertemplate="Of children reporting %{y}, %{z:.0f}% also report %{x}<extra></extra>",
        xgap=2, ygap=2,
    )
    # Each number gets dark or white text to suit its own cell shade; the
    # diagonal (an item with itself) stays blank.
    for row in together.index:
        for col in together.columns:
            value = together.loc[row, col]
            if pd.isna(value):
                continue
            r, g, b = sample_colorscale("Blues", [float(value) / 100])[0].strip("rgb()").split(",")
            fill = "#{:02x}{:02x}{:02x}".format(*(int(float(c)) for c in (r, g, b)))
            fig.add_annotation(
                x=col, y=row, text=f"{value:.0f}%", showarrow=False,
                font=dict(size=12, color=readable_text_on(fill)),
            )
    style_figure(fig, max(380, 46 * len(together) + 170), grid=False)
    fig.update_layout(coloraxis_showscale=False, margin=dict(l=12, r=12, t=70, b=12))
    fig.update_xaxes(side="top", tickangle=-30, title_text="")
    fig.update_yaxes(title_text="")
    show_chart(fig)


MIN_CHILDREN_FOR_TOGETHER = 50


def render_multi_response(long_data: pd.DataFrame, value_col: str, label: str, singular: str, plural: str, key: str) -> None:
    """Headline figures, a chart of selections per child, which selections come
    together, and the most common combinations; the full list is downloadable."""
    per_record = multi_response_selections(long_data, value_col)
    if per_record.empty:
        st.info("No records available for this topic.")
        return
    profile = multi_response_profile(per_record, singular, plural)
    children = profile["children"]
    c1, c2, c3 = st.columns(3)
    with c1:
        metric_card(f"Children with {'an' if singular[:1] in 'aeiou' else 'a'} {singular}", f"{children:,}")
    with c2:
        share = profile["multiple"] / children
        shown = "<1%" if 0 < share < 0.005 else f"{share:.0%}"
        metric_card(f"Report 2 or more {plural}", shown, f"{profile['multiple']:,} children", tone="neutral")
    with c3:
        metric_card(f"{plural.capitalize()} per child, on average", f"{profile['average']:.1f}", tone="neutral")
    st.caption(
        f"Each child counts once, however many {plural} they report. 'None' answers are left out. "
        f"In the '{plural} reported together' grid, read across: of children reporting the row {singular}, "
        f"the share who also report the column {singular}."
    )

    dist = profile["distribution"].rename(columns={"Number": f"Number of {plural}"})
    fig = px.bar(
        dist, x=f"Number of {plural}", y="Count", title=f"How many {plural} each child reports",
        text=[f"{n:,} · {p:.0f}%" for n, p in zip(dist["Count"], dist["Share %"])],
        color_discrete_sequence=CHART_COLORS[:1],
        labels={"Count": "Children"},
    )
    fig.update_traces(textposition="outside", cliponaxis=False,
                      hovertemplate="%{x}: %{y:,} children<extra></extra>")
    style_figure(fig, 360, grid=False)
    fig.update_yaxes(showgrid=True, gridcolor=CHART_GRID, zeroline=False)
    show_chart(fig)
    # With only a handful of children reporting several, the shares would mislead.
    if profile["multiple"] >= MIN_CHILDREN_FOR_TOGETHER and not profile["together"].empty:
        together_heatmap(profile["together"], f"{plural.capitalize()} reported together")

    dist_table = dist.rename(columns={"Count": "Children"})
    total = pd.DataFrame([{f"Number of {plural}": "Grand Total", "Children": children, "Share %": 100.0}])
    render_table(pd.concat([dist_table, total], ignore_index=True), f"Children by Number of {plural.capitalize()}", f"{key}_per_child", precision=1)
    _, combos = multi_response_tables(long_data, value_col, label, top=None, per_record=per_record)
    combos = combos[combos[f"{label} combination"].ne("Grand Total")]
    top = combos.head(10).drop(columns=["Total mentions"]).copy()
    top["Share %"] = (top["Records"] / children * 100).round(1)
    render_table(top, f"Most Common {label} Combinations (top 10 of {len(combos):,})", f"{key}_combinations", precision=1)
    st.download_button(
        f"Download all {len(combos):,} combinations (CSV)",
        combos.to_csv(index=False).encode("utf-8"),
        file_name=f"{key}_combinations.csv", mime="text/csv", key=f"{key}_combinations_all",
    )


def multi_response_tables(long_data: pd.DataFrame, value_col: str, label: str, top: Optional[int] = 30, per_record: Optional[pd.Series] = None) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """Show both unique records and total mentions for multi-response fields.

    The main issue/activity tables count mentions. These supporting tables now
    show the same language by including a Total mentions column, while also
    showing how many unique records/children produced those mentions.
    """
    dist_cols = ["Selection count", "Records", "Total mentions"]
    combo_cols = [f"{label} combination", "Records", "Total mentions"]
    if per_record is None:
        per_record = multi_response_selections(long_data, value_col)
    if per_record.empty:
        return pd.DataFrame(columns=dist_cols), pd.DataFrame(columns=combo_cols)
    selection_counts = per_record.map(len)
    total_records = int(selection_counts.shape[0])
    total_mentions = int(selection_counts.sum())

    dist = selection_counts.value_counts().sort_index().rename_axis("selection_number").reset_index(name="Records")
    dist["Total mentions"] = dist["selection_number"].astype(int) * dist["Records"].astype(int)
    dist["Selection count"] = dist["selection_number"].map(lambda c: "1 selection" if int(c) == 1 else f"{int(c)} selections")
    dist = dist[["Selection count", "Records", "Total mentions"]]
    total_row = pd.DataFrame([{"Selection count": "Grand Total", "Records": total_records, "Total mentions": total_mentions}])
    dist = pd.concat([dist, total_row], ignore_index=True)

    combo_rows = []
    for values in per_record:
        combo = " + ".join(values)
        combo_rows.append({f"{label} combination": combo, "Selection number": len(values)})
    combo_src = pd.DataFrame(combo_rows)
    combos = combo_src.groupby([f"{label} combination", "Selection number"], observed=True).size().reset_index(name="Records")
    combos["Total mentions"] = combos["Selection number"].astype(int) * combos["Records"].astype(int)
    combos = combos.drop(columns=["Selection number"]).sort_values(["Records", "Total mentions"], ascending=False)
    if top is not None:
        combos = combos.head(top)
    combos = combos.reset_index(drop=True)
    combo_total = pd.DataFrame([{f"{label} combination": "Grand Total", "Records": total_records, "Total mentions": total_mentions}])
    combos = pd.concat([combos, combo_total], ignore_index=True)
    return dist, combos


def table_with_total(data: pd.DataFrame, index: List[str], columns: Optional[List[str]] = None, value_col: str = "record_id") -> pd.DataFrame:
    if data.empty or not all(c in data.columns for c in index):
        return pd.DataFrame()
    group_cols = index + (columns or [])
    if not all(c in data.columns for c in group_cols):
        return pd.DataFrame()

    needed = [c for c in dict.fromkeys(group_cols + [value_col]) if c in data.columns]
    clean = remove_missing_dimension_values(data[needed], group_cols)
    if clean.empty:
        return pd.DataFrame()

    grouped = clean.groupby(group_cols, observed=True)[value_col].count()
    table = grouped.unstack(columns, fill_value=0) if columns else grouped.to_frame("Count")
    if len(index) == 1:
        table.index.name = index[0]
    table = drop_empty_missing_axes(table)
    if table.empty:
        return table

    if isinstance(table.columns, pd.MultiIndex):
        table[("Total",) + ("",) * (table.columns.nlevels - 1)] = table.sum(axis=1)
        total_col = ("Total",) + ("",) * (table.columns.nlevels - 1)
    elif "Count" in table.columns and len(table.columns) == 1:
        total_col = "Count"
    else:
        table["Total"] = table.sum(axis=1)
        total_col = "Total"
    table = table.sort_values(total_col, ascending=False)
    table.loc["Grand Total"] = table.sum(numeric_only=True)
    return table


def support_table_with_all_choices(data: pd.DataFrame) -> pd.DataFrame:
    """Show every configured Support offered choice, including zero counts."""
    expected = list(dict.fromkeys(SUPPORT_COLUMNS.values()))
    observed_genders = ordered_unique(data.get("gender_clean", pd.Series(dtype=str)), GENDER_ORDER)
    table = table_with_total(data, ["support_clean"], ["gender_clean"])
    if table.empty:
        body = pd.DataFrame(0, index=expected, columns=observed_genders, dtype=int)
    else:
        body = table.drop(index="Grand Total", errors="ignore").drop(columns="Total", errors="ignore")
        body = body.reindex(index=expected, fill_value=0)
        if observed_genders:
            body = body.reindex(columns=observed_genders, fill_value=0)
    body.index.name = "support_clean"
    body["Total"] = body.sum(axis=1)
    body.loc["Grand Total"] = body.sum(numeric_only=True)
    return body


def support_chart_with_all_choices(data: pd.DataFrame) -> pd.DataFrame:
    """Retain configured zero-count choices on the support chart axis."""
    expected = list(dict.fromkeys(SUPPORT_COLUMNS.values()))
    observed_genders = ordered_unique(data.get("gender_clean", pd.Series(dtype=str)), GENDER_ORDER)
    if not observed_genders:
        return pd.DataFrame({"support_clean": expected, "gender_clean": ["All"] * len(expected), "Count": 0})
    complete = pd.MultiIndex.from_product(
        [expected, observed_genders], names=["support_clean", "gender_clean"]
    ).to_frame(index=False)
    observed = count_table(data, ["support_clean", "gender_clean"])
    return complete.merge(observed, on=["support_clean", "gender_clean"], how="left").fillna({"Count": 0})


FRIENDLY_COLUMN_NAMES = {
    "settlement_clean": "Camp Name",
    "location_clean": "Specific Camp Location",
    "cfs_clean": "CFS / Site",
    "staff_clean": "Staff / CPV",
    "gender_clean": "Gender",
    "age_group": "Age Group",
    "issue_clean": "Issue",
    "support_clean": "Support Type",
    "game_clean": "Game / Activity",
    "take5_integrated_clean": "Take 5 Integrated",
    "visit_type": "Visit Type",
    "first_visit_clean": "First Visit",
    "disability_status_clean": "Disability Status",
    "disability_type_display": "Type of Disability",
    "referral_destination_grouped": "Referral Destination",
    "external_referral_agency_clean": "External Referral Agency",
    "month_label": "Month",
}


def friendly_column_label(name: Optional[str], title: str = "") -> str:
    """Return a user-facing label; never return the generic word Category."""
    raw = "" if name is None else str(name).strip()
    if raw in FRIENDLY_COLUMN_NAMES:
        return FRIENDLY_COLUMN_NAMES[raw]
    if raw and raw.lower() not in {"category", "index", "none"}:
        # If the label is already presentation-friendly, keep its capitalization
        # e.g. "Staff / CPV" should not become "Staff / Cpv".
        if any(ch.isupper() for ch in raw) or "/" in raw:
            return raw.replace("_", " ")
        return raw.replace("_", " ").title()

    t = title.lower()
    if "camp" in t:
        return "Camp / Settlement"
    if "cfs" in t or "site" in t:
        return "CFS / Site"
    if "staff" in t or "cpv" in t:
        return "Staff / CPV"
    if "age" in t:
        return "Age Group"
    if "gender" in t:
        return "Gender"
    if "issue" in t:
        return "Issue"
    if "support" in t:
        return "Support Type"
    if "game" in t or "activit" in t:
        return "Game / Activity"
    if "disability" in t:
        return "Type of Disability"
    if "referral" in t and "agency" in t:
        return "External Referral Agency"
    if "referral" in t:
        return "Referral Destination"
    return "Item"


def add_display_numbering(display: pd.DataFrame, label_col: Optional[str] = None) -> pd.DataFrame:
    """Return a clean display frame without a non-analytical serial column."""
    del label_col  # Retained in the signature for compatibility with callers.
    return display.copy().reset_index(drop=True)


def flatten_table(table: pd.DataFrame, title: str = "") -> pd.DataFrame:
    """Flatten tables for CSV export without a redundant serial column."""
    flat = table.copy()
    row_label_col = None

    if isinstance(flat.columns, pd.MultiIndex):
        flat.columns = [" | ".join(str(p) for p in col if str(p) != "") for col in flat.columns]
    else:
        flat.columns = [friendly_column_label(str(c), title) for c in flat.columns]

    # Do not render an unnamed pandas integer index as a table column. After sorting,
    # pandas often keeps original row numbers, but they are not analytical data.
    default_range = (
        isinstance(flat.index, pd.RangeIndex)
        or (flat.index.name is None and not isinstance(flat.index, pd.MultiIndex))
    )
    if not default_range:
        if isinstance(flat.index, pd.MultiIndex):
            index_values = [" | ".join(str(p) for p in idx if str(p) != "") for idx in flat.index]
            index_names = [friendly_column_label(str(n), title) for n in flat.index.names if n]
            index_name = " | ".join(index_names) if index_names else friendly_column_label(None, title)
        else:
            index_values = [str(v) for v in flat.index]
            index_name = friendly_column_label(str(flat.index.name) if flat.index.name else None, title)
        flat.insert(0, index_name, index_values)
        row_label_col = index_name

    return add_display_numbering(flat, label_col=row_label_col)


def table_display_frame(table: pd.DataFrame, title: str = "") -> pd.DataFrame:
    """Convert any normal/MultiIndex dataframe into a clean display dataframe.

    Indexed summary tables retain only their descriptive row-label column;
    no separate numbering/index column is displayed.
    """
    display = table.copy()
    row_label_col = None

    if isinstance(display.columns, pd.MultiIndex):
        display.columns = [" | ".join(str(p) for p in col if str(p) != "") for col in display.columns]
    else:
        display.columns = [friendly_column_label(str(c), title) for c in display.columns]

    # Do not render an unnamed pandas integer index as a table column. After sorting,
    # pandas often keeps original row numbers, but they are not analytical data.
    default_range = (
        isinstance(display.index, pd.RangeIndex)
        or (display.index.name is None and not isinstance(display.index, pd.MultiIndex))
    )
    if not default_range:
        if isinstance(display.index, pd.MultiIndex):
            index_values = [" | ".join(str(p) for p in idx if str(p) != "") for idx in display.index]
            index_names = [friendly_column_label(str(n), title) for n in display.index.names if n]
            index_name = " | ".join(index_names) if index_names else friendly_column_label(None, title)
        else:
            index_values = [str(v) for v in display.index]
            index_name = friendly_column_label(str(display.index.name) if display.index.name else None, title)
        display.insert(0, index_name, index_values)
        row_label_col = index_name

    return add_display_numbering(display, label_col=row_label_col)


def is_percentage_column(column_name: str) -> bool:
    name = str(column_name).lower()
    return "%" in name or "percent" in name or "percentage" in name or "rate" in name


def format_table_value(value, column_name: str = "", precision: int = 0) -> str:
    if pd.isna(value):
        return ""
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        try:
            number = float(value)
            if is_percentage_column(column_name):
                return f"{number:,.1f}"
            return f"{number:,.0f}"
        except Exception:
            return str(value)
    return str(value)


def build_professional_table_html(
    table: pd.DataFrame,
    title: str,
    csv_data: bytes,
    precision: int = 0,
) -> Tuple[str, int]:
    """Build a self-contained, iframe-safe professional HTML table.

    This avoids Streamlit's dataframe styling limitations and makes the table
    look the same for all users in the deployed dashboard.
    """
    display = table_display_frame(table, title=title)
    row_count, col_count = display.shape
    csv_href = "data:text/csv;base64," + base64.b64encode(csv_data).decode("ascii")
    csv_filename = html_lib.escape(f"{file_slug(title)}.csv", quote=True)
    escaped_title = html_lib.escape(title)

    numeric_cols = []
    max_values = {}
    for col in display.columns:
        numeric = pd.to_numeric(display[col], errors="coerce")
        if numeric.notna().sum() and not str(col).lower() in {"record_id", "id", "no.", "no", "#"}:
            numeric_cols.append(col)
            max_values[col] = max(float(numeric.max()), 0.0)

    # Tables with four or fewer columns should fit the available pane. Allocate
    # most of the width to descriptive text and compact widths to numeric
    # measures, then wrap long responses instead of forcing horizontal scroll.
    fit_table_to_pane = col_count <= 4
    table_css_class = "fit-table" if fit_table_to_pane else "wide-table"
    colgroup = ""
    if fit_table_to_pane and col_count:
        numeric_count = sum(col in numeric_cols for col in display.columns)
        text_count = col_count - numeric_count
        if not text_count or not numeric_count:
            widths = [100 / col_count] * col_count
        else:
            numeric_width = 16 if numeric_count == 1 else 14
            text_width = (100 - numeric_width * numeric_count) / text_count
            widths = [
                numeric_width if col in numeric_cols else text_width
                for col in display.columns
            ]
        colgroup = "<colgroup>" + "".join(
            f'<col style="width:{width:.2f}%">' for width in widths
        ) + "</colgroup>"

    thead = "".join(f"<th>{html_lib.escape(str(col))}</th>" for col in display.columns)

    body_rows = []
    for i, row in display.iterrows():
        row_values = [str(v) for v in row.values]
        is_total = any(v == "Grand Total" for v in row_values)
        row_class = "total-row" if is_total else ("even-row" if i % 2 else "odd-row")
        cells = []
        for j, col in enumerate(display.columns):
            value = row[col]
            value_text = html_lib.escape(format_table_value(value, column_name=str(col), precision=precision))
            classes = []
            style_parts = []

            if j == 0:
                classes.append("first-col")

            if col in numeric_cols:
                classes.append("num-cell")
                numeric_value = pd.to_numeric(value, errors="coerce")

            col_name = str(col).lower()
            if "total" in col_name or "rate" in col_name or "%" in col_name:
                classes.append("emphasis-col")

            class_attr = f" class='{' '.join(classes)}'" if classes else ""
            style_attr = f" style='{''.join(style_parts)}'" if style_parts else ""
            cells.append(f"<td{class_attr}{style_attr}>{value_text}</td>")
        body_rows.append(f"<tr class='{row_class}'>" + "".join(cells) + "</tr>")

    tbody = "".join(body_rows)
    # Size the iframe to the rows that are actually visible. The former
    # 360-pixel minimum left a large blank area below short tables because the
    # card itself was much shorter than the reserved Streamlit component.
    visible_rows = max(1, min(row_count, 12))
    table_header_height = 43
    row_height = 56 if fit_table_to_pane else 41
    horizontal_scroll_allowance = 0 if fit_table_to_pane else 16
    card_header_height = 76
    desired_scroll_height = (
        table_header_height
        + visible_rows * row_height
        + horizontal_scroll_allowance
    )
    height = min(760, card_header_height + desired_scroll_height + 4)
    scroll_height = max(120, height - card_header_height - 4)

    html_doc = f"""
    <!doctype html>
    <html>
    <head>
      <meta charset="utf-8" />
      <style>
        :root {{
          --primary:#1d4ed8; --primary-dark:#172554; --border:#d9e2ef;
          --soft:#f8fafc; --text:#0f172a; --muted:#64748b;
        }}
        * {{ box-sizing:border-box; }}
        body {{ margin:0; background:transparent; font-family:Inter, Segoe UI, Roboto, Arial, sans-serif; color:var(--text); }}
        .table-card {{
          width:100%; background:#fff; border:1px solid var(--border); border-radius:16px;
          box-shadow:0 12px 30px rgba(15,23,42,.08); overflow:hidden;
        }}
        .table-card-header {{
          display:flex; justify-content:space-between; align-items:center; gap:1rem;
          padding:1rem 1.15rem; background:linear-gradient(135deg,#fff 0%,#eff6ff 100%);
          border-bottom:1px solid var(--border);
        }}
        .table-header-copy {{ min-width:0; }}
        .table-title {{
          overflow:hidden; color:var(--primary-dark); font-size:1.05rem; font-weight:950;
          letter-spacing:-.02em; text-overflow:ellipsis; white-space:nowrap;
        }}
        .table-subtitle {{
          overflow:hidden; margin-top:.2rem; color:var(--muted); font-size:.82rem;
          font-weight:650; text-overflow:ellipsis; white-space:nowrap;
        }}
        .table-download {{
          display:inline-flex; flex:0 0 auto; align-items:center; justify-content:center; gap:.38rem;
          min-height:34px; padding:.42rem .72rem; color:#1e40af; background:#eff6ff;
          border:1px solid #bfdbfe; border-radius:9px; font-size:.78rem; font-weight:850;
          line-height:1; text-decoration:none; transition:background .15s ease,border-color .15s ease,transform .15s ease;
        }}
        .table-download:hover {{
          background:#dbeafe; border-color:#60a5fa; transform:translateY(-1px);
        }}
        .table-download:focus-visible {{ outline:3px solid rgba(37,99,235,.24); outline-offset:2px; }}
        .table-download-icon {{ font-size:1rem; line-height:1; }}
        .table-scroll {{ max-height:{scroll_height}px; overflow:auto; background:#fff; }}
        table {{ width:max-content; min-width:100%; table-layout:auto; border-collapse:separate; border-spacing:0; font-size:.86rem; line-height:1.35; }}
        table.fit-table {{ width:100%; min-width:100%; table-layout:fixed; }}
        table.fit-table thead th,
        table.fit-table tbody td {{
          white-space:normal; overflow-wrap:anywhere; word-break:normal;
        }}
        table.fit-table tbody td.first-col {{ min-width:0; }}
        thead th {{
          position:sticky; top:0; z-index:5; padding:11px 13px; text-align:left; white-space:nowrap;
          color:#fff; font-weight:950; background:linear-gradient(180deg,#1e40af,#172554);
          border-right:1px solid #1e3a8a; border-bottom:1px solid #1e3a8a;
        }}
        thead th:first-child {{ left:0; z-index:7; }}
        tbody td {{
          padding:10px 13px; border-right:1px solid #e5edf5; border-bottom:1px solid #e5edf5;
          color:#1f2937; vertical-align:middle; background:#fff; white-space:nowrap;
        }}
        tbody tr.even-row td {{ background-color:#fbfdff; }}
        tbody tr:hover td {{ background-color:#eff6ff !important; }}
        tbody td.first-col {{
          position:sticky; left:0; z-index:2; min-width:max-content;
          color:#172554; font-weight:850; background:#f8fafc; box-shadow:1px 0 0 #e5edf5;
        }}
        tbody tr:hover td.first-col {{ background:#eaf2ff !important; }}
        td.num-cell {{ text-align:right; font-variant-numeric:tabular-nums; font-weight:750; }}
        td.emphasis-col {{ color:#172554; font-weight:900; }}
        tr.total-row td {{
          background:#eef2ff !important; color:#0f172a; font-weight:950;
          border-top:2px solid #1d4ed8; border-bottom:2px solid #1d4ed8;
        }}
        tr.total-row td.first-col {{ background:#dbeafe !important; color:#172554; }}
        @media (max-width:900px) {{
          .table-card-header {{ gap:.65rem; padding:.85rem .9rem; }}
          .table-download {{ width:34px; min-height:34px; padding:0; }}
          .table-download-text {{ display:none; }}
          table {{ min-width:100%; font-size:.82rem; }}
          tbody td, thead th {{ padding:9px 11px; }}
        }}
      </style>
    </head>
    <body>
      <div class="table-card">
        <div class="table-card-header">
          <div class="table-header-copy">
            <div class="table-title" title="{escaped_title}">{escaped_title}</div>
            <div class="table-subtitle">{row_count:,} rows · {col_count:,} columns · current filters applied</div>
          </div>
          <a class="table-download" href="{csv_href}" download="{csv_filename}" aria-label="Download {escaped_title} as CSV" title="Download table as CSV">
            <span class="table-download-icon" aria-hidden="true">&#8595;</span>
            <span class="table-download-text">Download CSV</span>
          </a>
        </div>
        <div class="table-scroll">
          <table class="{table_css_class}">
            {colgroup}
            <thead><tr>{thead}</tr></thead>
            <tbody>{tbody}</tbody>
          </table>
        </div>
      </div>
    </body>
    </html>
    """
    return html_doc, height


# -----------------------------------------------------------------------------
# Topic cards: each subheader in a section owns its tables and charts. When a
# topic has both, a Chart | Table switch shows one at a time instead of
# stacking the same numbers twice. Tables and charts are drawn into
# placeholders at their usual place and filled once the topic is complete.
# -----------------------------------------------------------------------------
TOPIC_VIEWS = ["Chart", "Table"]
_active_topic: Optional[Dict] = None


def topic_slug(title: str) -> str:
    return re.sub(r"[^a-z0-9]+", "_", str(title).lower()).strip("_")[:60] or "topic"


def topic_header(title: str, *args, default_view: str = "Chart", **kwargs) -> None:
    """Start a topic: draw its heading; its tables and charts follow."""
    global _active_topic
    finish_topic()
    st.subheader(title, *args, **kwargs)
    _active_topic = {
        "key": f"topic_view_{topic_slug(title)}",
        "default": default_view,
        "tables": [],
        "charts": [],
    }


def finish_topic() -> None:
    """Fill the current topic's placeholders according to its Chart | Table switch."""
    global _active_topic
    topic, _active_topic = _active_topic, None
    if topic is None:
        return
    if topic["charts"] and topic["tables"]:
        # Tabs switch in the browser without a rerun, so moving between the
        # chart and the table is instant. They sit where the first chart was
        # drawn, below any ranking controls that shape the chart.
        chart_tab, table_tab = topic["charts"][0][0].container().tabs(
            TOPIC_VIEWS, default=topic["default"], key=topic["key"]
        )
        with chart_tab:
            for _, fig in topic["charts"]:
                st.plotly_chart(fig, width="stretch", config=CHART_CONFIG)
        with table_tab:
            for _, args in topic["tables"]:
                draw_table(*args)
        return
    for slot, fig in topic["charts"]:
        slot.plotly_chart(fig, width="stretch", config=CHART_CONFIG)
    for slot, args in topic["tables"]:
        with slot.container():
            draw_table(*args)


def draw_table(table: pd.DataFrame, title: str, precision: int = 0) -> None:
    _, _, html_doc, height, _ = cached_table_assets(
        table, title, precision, TABLE_RENDER_CACHE_VERSION
    )
    components.html(html_doc, height=height, scrolling=False)


def show_chart(fig) -> None:
    if _active_topic is not None:
        _active_topic["charts"].append((st.empty(), fig))
    else:
        st.plotly_chart(fig, width="stretch", config=CHART_CONFIG)


def render_table(table: pd.DataFrame, title: str, key: str, precision: int = 0) -> None:
    if table.empty:
        st.info("No records available for this table.")
        return
    if _active_topic is not None:
        _active_topic["tables"].append((st.empty(), (table, title, precision)))
    else:
        draw_table(table, title, precision)


@st.cache_data(show_spinner=False, max_entries=128)
def cached_table_assets(table: pd.DataFrame, title: str, precision: int, cache_version: str) -> Tuple[pd.DataFrame, str, str, int, bytes]:
    """Reuse table HTML, signature, and CSV bytes across unchanged reruns."""
    del cache_version  # Cache-key version; bump whenever presentation rules change.
    flat = flatten_table(table, title=title)
    sig = df_signature(flat)
    csv_data = flat.to_csv(index=False).encode("utf-8")
    html_doc, height = build_professional_table_html(
        table,
        title=title,
        csv_data=csv_data,
        precision=precision,
    )
    return flat, sig, html_doc, height, csv_data


def add_top_n_control(data: pd.DataFrame, category_col: str, key: str, default: int = 10) -> pd.DataFrame:
    if data.empty or category_col not in data.columns or data[category_col].nunique(dropna=True) <= min(TOP_N_OPTIONS):
        return data
    c1, c2 = st.columns([1, 1])
    with c1:
        mode = st.radio("Rank", ["Highest", "Lowest"], horizontal=True, key=f"rank_{key}")
    with c2:
        n = st.selectbox("Number of categories", TOP_N_OPTIONS, index=TOP_N_OPTIONS.index(default) if default in TOP_N_OPTIONS else 1, key=f"topn_{key}")
    totals = data.groupby(category_col, observed=False)["Count"].sum().sort_values(ascending=(mode == "Lowest"))
    return data[data[category_col].isin(totals.head(n).index)].copy()


def horizontal_category_order(data: pd.DataFrame, category_col: str, value_col: str = "Count") -> List[str]:
    if data.empty or category_col not in data.columns or value_col not in data.columns:
        return []
    totals = (
        data.groupby(category_col, observed=False)[value_col]
        .sum()
        .sort_values(ascending=False)
    )
    # Plotly draws y-axis category arrays from bottom to top, so reverse the
    # descending list to keep the largest visible at the top of the chart.
    return [str(v) for v in reversed(totals.index.tolist())]


def bar_chart(data: pd.DataFrame, x: str, y: str, color: Optional[str] = None, title: str = "", horizontal: bool = False, height: int = 420, category_orders: Optional[Dict] = None) -> None:
    if data.empty:
        st.info("No records available for this chart.")
        return
    fig = px.bar(
        data,
        x=x,
        y=y,
        color=color,
        text="Count" if "Count" in data.columns else None,
        orientation="h" if horizontal else "v",
        title=title,
        color_discrete_sequence=CHART_COLORS,
        color_discrete_map=GENDER_COLORS if color == "gender_clean" else None,
        category_orders=category_orders or {},
        labels=chart_labels(data),
    )
    # Stacked bars carry their numbers inside each segment; single bars outside.
    fig.update_traces(texttemplate="%{text:,}", textposition="auto" if color else "outside", cliponaxis=False)
    style_figure(fig, height)
    set_inside_text_contrast(fig)
    if horizontal:
        order = horizontal_category_order(data, y, "Count" if "Count" in data.columns else x)
        if order:
            fig.update_yaxes(categoryorder="array", categoryarray=order)
    show_chart(fig)


def chart_labels(data: pd.DataFrame) -> Dict[str, str]:
    """Readable axis and legend names for every column in the chart data."""
    labels = {}
    for col in data.columns:
        name = str(col)
        labels[name] = CHART_LABELS.get(name) or re.sub(r"_(clean|grouped)$", "", name).replace("_", " ").strip().capitalize()
    return labels


def readable_text_on(fill: str) -> str:
    """Dark or white text, whichever contrasts more with a hex fill colour."""
    value = str(fill).lstrip("#")
    if len(value) != 6:
        return "#ffffff"
    channels = []
    for i in (0, 2, 4):
        c = int(value[i:i + 2], 16) / 255
        channels.append(c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4)
    luminance = 0.2126 * channels[0] + 0.7152 * channels[1] + 0.0722 * channels[2]
    return "#111827" if luminance > 0.25 else "#ffffff"


def set_inside_text_contrast(fig) -> None:
    """Numbers drawn inside bars follow the bar colour, not the page theme."""
    for trace in fig.data:
        fill = getattr(trace.marker, "color", None)
        if isinstance(fill, str):
            trace.insidetextfont = dict(color=readable_text_on(fill))


def style_figure(fig, height: int, grid: bool = True) -> None:
    """Shared look: legend above the plot so long names are never cut off."""
    fig.update_layout(
        height=height,
        margin=dict(l=12, r=30, t=92, b=24),
        # Transparent backgrounds and no fixed text colour: Streamlit's theme
        # supplies dark text in light mode and light text in dark mode, so
        # labels stay readable on the card behind the chart either way.
        plot_bgcolor="rgba(0,0,0,0)",
        paper_bgcolor="rgba(0,0,0,0)",
        title=dict(font=dict(size=18), y=0.98, yanchor="top"),
        font=dict(size=13),
        legend=dict(title_text="", orientation="h", yanchor="bottom", y=1.0, x=0, xanchor="left"),
        uniformtext=dict(minsize=11, mode="hide"),
    )
    if grid:
        fig.update_xaxes(showgrid=True, gridcolor=CHART_GRID, zeroline=False)
        fig.update_yaxes(showgrid=False, zeroline=False)


def pie_chart(data: pd.DataFrame, names: str, values: str, title: str) -> None:
    if data.empty:
        st.info("No records available for this chart.")
        return
    fig = px.pie(
        data, names=names, values=values, hole=0.42, title=title,
        color=names,
        color_discrete_sequence=CHART_COLORS,
        color_discrete_map=GENDER_COLORS if names == "gender_clean" else None,
        labels=chart_labels(data),
    )
    fig.update_traces(textposition="inside", textinfo="percent+label")
    style_figure(fig, 430, grid=False)
    show_chart(fig)


def line_chart(data: pd.DataFrame, x: str, y: str, color: Optional[str] = None, title: str = "", height: int = 380) -> None:
    if data.empty:
        st.info("No records available for this chart.")
        return
    fig = px.line(
        data, x=x, y=y, color=color, markers=True, title=title,
        color_discrete_sequence=CHART_COLORS,
        color_discrete_map=GENDER_COLORS if color == "gender_clean" else None,
        labels=chart_labels(data),
    )
    fig.update_traces(line_shape="spline", line_smoothing=0.5)
    style_figure(fig, height)
    fig.update_yaxes(showgrid=True, gridcolor=CHART_GRID)
    show_chart(fig)

# -----------------------------------------------------------------------------
# UI helpers
# -----------------------------------------------------------------------------
def page_header(title: str, subtitle: Optional[str] = None) -> None:
    """Render the title panel with the Tdh logo inside the panel."""
    logo_uri = image_to_data_uri(LOGO_PATH)
    logo_html = (
        f'<img src="{logo_uri}" alt="Tdh logo" '
        'style="width:clamp(76px,9vw,126px);height:auto;object-fit:contain;flex:0 0 auto;" />'
        if logo_uri
        else ""
    )
    subtitle_html = f"<p>{html_lib.escape(subtitle)}</p>" if subtitle else ""
    st.markdown(
        f"""
        <div class="dashboard-title" style="display:flex;align-items:center;justify-content:space-between;gap:1.5rem;">
            <div style="min-width:0;">
                <h1>{html_lib.escape(title)}</h1>
                {subtitle_html}
            </div>
            {logo_html}
        </div>
        """,
        unsafe_allow_html=True,
    )


def section_header(title: str, subtitle: Optional[str] = None) -> None:
    subtitle_html = (
        f"<div class='section-subtitle'>{html_lib.escape(subtitle)}</div>"
        if subtitle
        else ""
    )
    st.markdown(
        "<div class='section-header-block'>"
        f"<div class='section-heading'>{html_lib.escape(title)}</div>"
        f"{subtitle_html}"
        "</div>",
        unsafe_allow_html=True,
    )


def metric_card(label, value, helper=None, tone="primary") -> None:
    tone_map = {"primary": "#1d4ed8", "success": "#15803d", "warning": "#d97706", "danger": "#dc2626", "neutral": "#64748b"}
    border = tone_map.get(tone, tone_map["primary"])
    helper_html = f"<div class='metric-helper'>{helper}</div>" if helper else ""
    st.markdown(f"<div class='metric-card' style='border-top:4px solid {border};'><div class='metric-label'>{label}</div><div class='metric-value'>{value}</div>{helper_html}</div>", unsafe_allow_html=True)


def insight_card(label, value, helper=None) -> None:
    helper_html = f"<div class='insight-helper'>{helper}</div>" if helper else ""
    st.markdown(f"<div class='insight-card'><div class='insight-label'>{label}</div><div class='insight-value'>{value}</div>{helper_html}</div>", unsafe_allow_html=True)


SECTION_META = {
    "Overview": {"icon": "🏠", "label": "Overview", "desc": "Coverage, age profile, top issues and top activities for the active filters."},
    "Monthly Trends": {"icon": "📈", "label": "Trends Over Time", "desc": "Use this section to follow monthly visits, gender patterns, referrals and first visits."},
    "CPVs KPIs": {"icon": "👥", "label": "Staff / CPV Performance", "desc": "Use this section to review staff activity, submissions, referrals and operating coverage."},
    "Demographics": {"icon": "🧒", "label": "Demographics", "desc": "First vs repeat visits, gender, age group and site-level beneficiary profile."},
    "Games & Activities": {"icon": "🎲", "label": "Games & Activities", "desc": "Harmonised games, activities, multiple-activity combinations and engagement patterns."},
    "Protection & Support": {"icon": "🛡️", "label": "Protection Needs & Support", "desc": "Use this section to understand disability, reported issues and support provided."},
    "Referrals": {"icon": "🔁", "label": "Referrals", "desc": "Referral rates, destinations and external referral agency breakdowns."},
    "Data Quality": {"icon": "✅", "label": "Data Quality", "desc": "Completeness checks and harmonisation review for operational data quality."},
    "Raw Data": {"icon": "📄", "label": "Filtered Records", "desc": "Inspect filtered, non-identifying records in a read-only view. Downloads are intentionally disabled."},
}

SECTION_OPTIONS = ["Overview", "Monthly Trends", "CPVs KPIs", "Demographics", "Games & Activities", "Protection & Support", "Referrals", "Data Quality", "Raw Data"]
SECTION_CATEGORY = {
    "Overview": "Executive summary",
    "Monthly Trends": "Time and trends",
    "CPVs KPIs": "Workforce performance",
    "Demographics": "Child profile",
    "Games & Activities": "Participation and activities",
    "Protection & Support": "Protection needs and response",
    "Referrals": "Referral pathway",
    "Data Quality": "Data governance",
    "Raw Data": "Read-only record review",
}

SECTION_NAV_TONES = {
    "Overview": ("#1d4ed8", "#dbeafe"),
    "Monthly Trends": ("#7c3aed", "#ede9fe"),
    "CPVs KPIs": ("#0e7490", "#cffafe"),
    "Demographics": ("#0f766e", "#ccfbf1"),
    "Games & Activities": ("#b45309", "#fef3c7"),
    "Protection & Support": ("#be123c", "#ffe4e6"),
    "Referrals": ("#047857", "#d1fae5"),
    "Data Quality": ("#6d28d9", "#ede9fe"),
    "Raw Data": ("#475569", "#e2e8f0"),
}


def section_label(option: str) -> str:
    meta = SECTION_META.get(option, {"icon": "📌", "label": option})
    return f"{meta['icon']} {meta['label']}"


def nav_menu(options: List[str], key: str = "dashboard_section") -> str:
    if key not in st.session_state or st.session_state[key] not in options:
        st.session_state[key] = options[0]

    return st.selectbox(
        "Dashboard section",
        options,
        key=key,
        format_func=section_label,
        help="Choose the analysis you need. Active filters remain in place.",
    )


def go_to_overview() -> None:
    """Navigation callback executed before Streamlit recreates the widgets."""
    st.session_state["dashboard_section"] = "Overview"


def section_intro_card(section: str) -> None:
    meta = SECTION_META.get(section, {"icon": "📌", "label": section, "desc": "Explore the selected analytical view."})
    st.markdown(
        f"""
        <div class="section-intro-card">
            <div class="section-intro-icon">{meta['icon']}</div>
            <div>
                <div class="section-intro-title">{meta['label']}</div>
                <div class="section-intro-desc">{meta['desc']}</div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def multiselect_filter(
    label: str,
    data: pd.DataFrame,
    column: str,
    all_label: str,
    order: Optional[List] = None,
    help_text: Optional[str] = None,
) -> List[str]:
    """One always-visible, labelled multi-select whose options show record counts.

    An empty selection means "all values". Options are limited to records that
    survive the earlier filters, so the cascade stays explicit to the user.
    """
    options = ordered_unique(data[column], order=order) if column in data.columns else []
    key = re.sub(r"[^a-zA-Z0-9]+", "_", column).strip("_").lower()
    values_key = f"filter_values_{key}"
    # Drop selections that are no longer reachable after an earlier filter changed.
    if values_key in st.session_state:
        st.session_state[values_key] = [v for v in st.session_state[values_key] if v in options]
    if not options:
        st.selectbox(label, ["No values for the earlier filters"], disabled=True, key=f"filter_empty_{key}", help=help_text)
        return []
    counts = data[column].astype(str).value_counts()
    return st.multiselect(
        label,
        options,
        key=values_key,
        format_func=lambda value: f"{value} · {int(counts.get(str(value), 0)):,}",
        placeholder=f"{all_label} ({len(options):,})",
        help=help_text,
    )


def filter_if_selected(data: pd.DataFrame, column: str, selected: List[str]) -> pd.DataFrame:
    if not selected or column not in data.columns:
        return data
    return data[data[column].astype(str).isin([str(v) for v in selected])].copy()


def top_category(data: pd.DataFrame, column: str, exclude: Optional[List] = None) -> Tuple[str, int]:
    if data.empty or column not in data.columns:
        return "N/A", 0
    s = data[column].astype(str)
    if exclude:
        s = s[~s.isin(set(exclude))]
    counts = s.value_counts(dropna=True)
    return (str(counts.index[0]), int(counts.iloc[0])) if not counts.empty else ("N/A", 0)


def yes_count(data: pd.DataFrame, column: str) -> int:
    return int(data[column].astype(str).eq("Yes").sum()) if column in data.columns else 0


def build_section_takeaways(
    section: str,
    records: pd.DataFrame,
    issues: pd.DataFrame,
    support: pd.DataFrame,
    games: pd.DataFrame,
) -> str:
    """Create one concise, auditable narrative for the selected section."""
    total = len(records)
    if total == 0:
        return "No records match the current filters, so no descriptive findings can be generated."

    findings: List[str] = []

    def leading(data: pd.DataFrame, column: str, excluded: Optional[Set[str]] = None) -> Tuple[str, int]:
        if data.empty or column not in data.columns:
            return "", 0
        values = data[column].dropna().astype(str)
        if excluded:
            values = values[~values.isin(excluded)]
        counts = values.value_counts()
        return (str(counts.index[0]), int(counts.iloc[0])) if not counts.empty else ("", 0)

    if section == "Overview":
        camp, camp_count = leading(records, "settlement_clean", {MISSING, REVIEW})
        if camp:
            findings.append(f"Of the {total:,} filtered records, {camp} contributes the largest share at {camp_count:,} ({camp_count / total:.1%}).")
        issue, issue_count = leading(issues, "issue_clean", {MISSING, REVIEW})
        if issue:
            findings.append(f"{issue} is the most frequently recorded issue with {issue_count:,} mentions; these are multi-response mentions rather than unique children.")

    elif section == "Monthly Trends":
        dated = records.dropna(subset=["date"]).copy()
        if not dated.empty:
            monthly = dated.assign(period=dated["date"].dt.to_period("M")).groupby("period", observed=False).size().sort_index()
            peak_period = monthly.idxmax()
            findings.append(f"Across {total:,} filtered records, the highest monthly volume is {int(monthly.max()):,} in {peak_period.strftime('%b %Y')}.")
            if len(monthly) >= 2 and int(monthly.iloc[-2]) > 0:
                change = (int(monthly.iloc[-1]) - int(monthly.iloc[-2])) / int(monthly.iloc[-2])
                direction = "higher" if change > 0 else "lower" if change < 0 else "unchanged"
                findings.append(f"The latest month is {abs(change):.1%} {direction} than the preceding month, indicating a descriptive change in recorded activity rather than a causal effect.")

    elif section == "CPVs KPIs":
        staff, staff_count = leading(records, "staff_clean", {MISSING, REVIEW})
        if staff:
            findings.append(f"Among {total:,} filtered records, {staff} has the largest submission count at {staff_count:,} ({staff_count / total:.1%}).")
        findings.append(f"Overall, {records['staff_clean'].astype(str).loc[lambda s: ~s.isin([MISSING, REVIEW])].nunique():,} staff / CPVs are represented.")

    elif section == "Demographics":
        age, age_count = leading(records, "age_group", {MISSING, REVIEW})
        if age:
            findings.append(f"The largest age group is {age}, comprising {age_count:,} records ({age_count / total:.1%}).")
        known_visit = records["first_visit_clean"].astype(str).isin(["Yes", "No"])
        if known_visit.sum() >= 5:
            rate = records.loc[known_visit, "first_visit_clean"].astype(str).eq("Yes").mean()
            findings.append(f"Among {int(known_visit.sum()):,} records with a valid Yes/No response, the first-visit rate is {rate:.1%}.")

    elif section == "Games & Activities":
        game, game_count = leading(games, "game_clean", {MISSING, REVIEW})
        if game:
            findings.append(f"{game} is the leading activity with {game_count:,} mentions among {len(games):,} activity mentions across {games['record_id'].nunique():,} records.")
            findings.append("Activity totals exceed record totals when children participated in more than one activity.")

    elif section == "Protection & Support":
        disability_rate = records["disability_status_clean"].astype(str).eq("Yes").mean()
        findings.append(f"Within the {total:,} filtered records, {disability_rate:.1%} are marked as living with a disability.")
        issue, issue_count = leading(issues, "issue_clean", {MISSING, REVIEW})
        support_label, support_count = leading(support, "support_clean", {MISSING, REVIEW})
        if issue:
            findings.append(f"{issue} is the leading reported issue with {issue_count:,} mentions.")
        if support_label:
            findings.append(f"{support_label} is the most recorded support response with {support_count:,} mentions.")

    elif section == "Referrals":
        referral_rate = records["referral_made_clean"].astype(str).eq("Yes").mean()
        referral_count = int(records["referral_made_clean"].astype(str).eq("Yes").sum())
        findings.append(f"Of {total:,} filtered records, {referral_count:,} are marked as referred, giving a descriptive referral rate of {referral_rate:.1%}.")
        referred = records[records["referral_made_clean"].astype(str).eq("Yes")]
        destination, destination_count = leading(referred, "referral_destination_grouped", {MISSING, REVIEW, "Unknown"})
        if destination:
            findings.append(f"{destination} is the most recorded destination, accounting for {destination_count:,} referred records.")

    elif section == "Data Quality":
        checks = {
            "date": records["date"].isna(),
            "CFS / site": records["cfs_clean"].astype(str).eq(MISSING),
            "location": records["location_clean"].astype(str).isin([MISSING, REVIEW]),
            "age": records["age_clean"].isna(),
        }
        worst_label, worst_count = max(((label, int(mask.sum())) for label, mask in checks.items()), key=lambda item: item[1])
        if worst_count:
            findings.append(f"Across {total:,} filtered records, the largest monitored completeness gap is {worst_label}, affecting {worst_count:,} records ({worst_count / total:.1%}).")
        else:
            findings.append(f"All {total:,} filtered records pass the four headline completeness checks for date, CFS/site, location and age.")

    elif section == "Raw Data":
        findings.append(f"This view contains {total:,} filtered records for validation and review rather than causal interpretation.")
        findings.append("The table is read-only, excludes configured direct identifiers, and intentionally provides no CSV export.")

    # Add one consistent gender-disaggregation sentence when usable values are
    # present. It reports the actual denominator and does not infer causation.
    gender_values = records["gender_clean"].dropna().astype(str)
    gender_values = gender_values[~gender_values.isin([MISSING, REVIEW])]
    gender_counts = gender_values.value_counts()
    gender_sentence = ""
    if not gender_counts.empty:
        gender_denominator = int(gender_counts.sum())
        gender_parts = [
            f"{label}: {int(count):,} ({int(count) / gender_denominator:.1%})"
            for label, count in gender_counts.items()
        ]
        gender_sentence = (
            f"By recorded gender, among {gender_denominator:,} records with a usable response, "
            + "; ".join(gender_parts)
            + "."
        )

    narrative_parts = findings[:2]
    if gender_sentence:
        narrative_parts.append(gender_sentence)
    return " ".join(narrative_parts) if narrative_parts else "The available filtered data do not support a sufficiently clear descriptive finding for this section."


def build_table_driven_narrative(
    section: str,
    records: pd.DataFrame,
    issues: pd.DataFrame,
    support: pd.DataFrame,
    games: pd.DataFrame,
) -> str:
    """Summarise the full family of analytical tables used by a section."""
    total = len(records)
    if total == 0:
        return "No records match the current filters, so the section tables do not support a finding."

    excluded = {MISSING, REVIEW, "Unknown", "None"}

    def counts(data: pd.DataFrame, column: str) -> pd.Series:
        if data.empty or column not in data.columns:
            return pd.Series(dtype="int64")
        values = data[column].dropna().astype(str)
        values = values[~values.isin(excluded)]
        return values.value_counts()

    def leader(data: pd.DataFrame, column: str) -> Tuple[str, int]:
        result = counts(data, column)
        return (str(result.index[0]), int(result.iloc[0])) if not result.empty else ("", 0)

    def gender_summary(data: pd.DataFrame = records) -> str:
        result = counts(data, "gender_clean")
        denominator = int(result.sum())
        if not denominator:
            return "Gender disaggregation is unavailable because no usable gender responses remain."
        parts = [f"{label}: {int(value):,} ({int(value) / denominator:.1%})" for label, value in result.items()]
        return f"Among {denominator:,} usable gender responses, " + "; ".join(parts) + "."

    def leaders_by_gender(data: pd.DataFrame, category: str, unit: str) -> str:
        if data.empty or category not in data.columns or "gender_clean" not in data.columns:
            return ""
        parts = []
        for gender in GENDER_ORDER:
            if gender == MISSING:
                continue
            scoped = data[data["gender_clean"].astype(str).eq(gender)]
            label, value = leader(scoped, category)
            if label:
                parts.append(f"for {gender}, {label} leads with {value:,} {unit}")
        return "; ".join(parts) + "." if parts else ""

    def positive_rate_by_gender(data: pd.DataFrame, column: str, positive_label: str) -> str:
        """Describe a meaningful positive outcome instead of saying Yes/No 'leads'."""
        if data.empty or column not in data.columns or "gender_clean" not in data.columns:
            return ""
        parts = []
        for gender in GENDER_ORDER:
            if gender == MISSING:
                continue
            scoped = data[
                data["gender_clean"].astype(str).eq(gender)
                & data[column].astype(str).isin(["Yes", "No"])
            ]
            denominator = len(scoped)
            if denominator < 5:
                continue
            positive = int(scoped[column].astype(str).eq("Yes").sum())
            parts.append(f"{gender}: {positive:,} of {denominator:,} ({positive / denominator:.1%})")
        if not parts:
            return "Gender-specific rates are not shown because each available group has fewer than five valid responses."
        return f"By gender, {positive_label} was recorded for " + "; ".join(parts) + "."

    def selection_pattern(data: pd.DataFrame, category: str, noun: str) -> str:
        if data.empty or "record_id" not in data.columns:
            return f"No usable {noun.lower()} selections are available."
        per_record = data.groupby("record_id").size()
        selected_records = int(per_record.size)
        multiple = int(per_record.gt(1).sum())
        multiple_rate = multiple / selected_records if selected_records else 0
        combos = (
            data.groupby("record_id")[category]
            .apply(lambda values: " + ".join(sorted(set(map(str, values)))))
            .value_counts()
        )
        combo_text = ""
        if not combos.empty:
            combo_text = f" The most common recorded combination is {combos.index[0]} ({int(combos.iloc[0]):,} records)."
        return (
            f"The {len(data):,} {noun.lower()} mentions come from {selected_records:,} records; "
            f"{multiple:,} ({multiple_rate:.1%}) contain more than one selection.{combo_text}"
        )

    blocks: List[Tuple[str, str]] = []

    if section == "Overview":
        camp, camp_n = leader(records, "settlement_clean")
        age, age_n = leader(records, "age_group")
        issue, issue_n = leader(issues, "issue_clean")
        overall = f"The section covers {total:,} filtered records"
        if camp:
            overall += f"; {camp} contributes the largest camp share at {camp_n:,} ({camp_n / total:.1%})"
        if age:
            overall += f", and {age} is the largest age group at {age_n:,} ({age_n / total:.1%})"
        overall += "."
        blocks.append(("Coverage and profile", overall))
        blocks.append(("Gender", gender_summary()))
        if issue:
            blocks.append(("Protection signal", f"{issue} leads the issue table with {issue_n:,} mentions. {leaders_by_gender(issues, 'issue_clean', 'mentions')}"))

    elif section == "Monthly Trends":
        dated = records.dropna(subset=["date"]).copy()
        if dated.empty:
            blocks.append(("Trend", "No valid dates remain for monthly analysis."))
        else:
            dated["period"] = dated["date"].dt.to_period("M")
            monthly = dated.groupby("period", observed=False).size().sort_index()
            peak = monthly.idxmax()
            trend = f"The peak month is {peak.strftime('%b %Y')} with {int(monthly.max()):,} visits."
            if len(monthly) >= 2 and int(monthly.iloc[-2]):
                delta = (int(monthly.iloc[-1]) - int(monthly.iloc[-2])) / int(monthly.iloc[-2])
                trend += f" The latest month is {abs(delta):.1%} {'higher' if delta > 0 else 'lower' if delta < 0 else 'unchanged'} than the previous month."
            blocks.append(("Visit trend", trend))
            latest = dated[dated["period"].eq(monthly.index[-1])]
            blocks.append(("Latest-month gender profile", gender_summary(latest)))
        known_first = records["first_visit_clean"].astype(str).isin(["Yes", "No"])
        known_referral = records["referral_made_clean"].astype(str).isin(["Yes", "No"])
        rate_text = []
        if known_first.any():
            rate_text.append(f"first visits are {records.loc[known_first, 'first_visit_clean'].astype(str).eq('Yes').mean():.1%} of {int(known_first.sum()):,} valid responses")
        if known_referral.any():
            rate_text.append(f"referrals are {records.loc[known_referral, 'referral_made_clean'].astype(str).eq('Yes').mean():.1%} of {int(known_referral.sum()):,} valid responses")
        if rate_text:
            blocks.append(("Service indicators", "; ".join(rate_text).capitalize() + "."))

    elif section == "CPVs KPIs":
        staff_counts = counts(records, "staff_clean")
        if not staff_counts.empty:
            blocks.append(("Workload", f"{len(staff_counts):,} staff / CPVs are represented; {staff_counts.index[0]} leads with {int(staff_counts.iloc[0]):,} submissions ({int(staff_counts.iloc[0]) / total:.1%})."))
        referral_by_staff = records.groupby("staff_clean", observed=False).agg(records=("record_id", "count"), referrals=("referral_made_clean", lambda s: s.astype(str).eq("Yes").sum()))
        referral_by_staff = referral_by_staff[referral_by_staff["records"] >= 5]
        if not referral_by_staff.empty:
            referral_by_staff["rate"] = referral_by_staff["referrals"] / referral_by_staff["records"]
            top = referral_by_staff["rate"].idxmax()
            blocks.append(("Referral pattern", f"Among staff with at least five records, {top} has the highest descriptive referral rate at {referral_by_staff.loc[top, 'rate']:.1%} ({int(referral_by_staff.loc[top, 'referrals']):,} of {int(referral_by_staff.loc[top, 'records']):,})."))

    elif section == "Demographics":
        age, age_n = leader(records, "age_group")
        blocks.append(("Population profile", f"{age} is the largest age group at {age_n:,} records ({age_n / total:.1%}). {gender_summary()}" if age else gender_summary()))
        known = records[records["first_visit_clean"].astype(str).isin(["Yes", "No"])]
        if not known.empty:
            first_n = int(known["first_visit_clean"].astype(str).eq("Yes").sum())
            blocks.append(("Visit history", f"First visits account for {first_n:,} of {len(known):,} valid responses ({first_n / len(known):.1%}). {positive_rate_by_gender(known, 'first_visit_clean', 'a first visit')}"))
        site, site_n = leader(records, "cfs_clean")
        if site:
            blocks.append(("Site reach", f"{site} records the largest beneficiary volume at {site_n:,} ({site_n / total:.1%})."))

    elif section == "Games & Activities":
        game, game_n = leader(games, "game_clean")
        if game:
            blocks.append(("Activity profile", f"{game} leads with {game_n:,} mentions. {leaders_by_gender(games, 'game_clean', 'mentions')}"))
        blocks.append(("Multiple activities", selection_pattern(games, "game_clean", "Activity")))
        take5 = records[records["take5_integrated_clean"].astype(str).isin(["Yes", "No"])]
        if not take5.empty:
            yes_n = int(take5["take5_integrated_clean"].astype(str).eq("Yes").sum())
            blocks.append(("Take 5", f"Take 5 integration is recorded as Yes in {yes_n:,} of {len(take5):,} valid responses ({yes_n / len(take5):.1%}). {positive_rate_by_gender(take5, 'take5_integrated_clean', 'Take 5 integration')}"))

    elif section == "Protection & Support":
        disability = records[records["disability_status_clean"].astype(str).eq("Yes")]
        disability_type, disability_type_n = leader(disability, "disability_type_display")
        text = f"Disability is recorded in {len(disability):,} of {total:,} records ({len(disability) / total:.1%})."
        if disability_type:
            text += f" {disability_type} is the leading recorded type ({disability_type_n:,})."
        blocks.append(("Disability", text + " " + positive_rate_by_gender(records, "disability_status_clean", "living with a disability")))
        issue, issue_n = leader(issues, "issue_clean")
        if issue:
            blocks.append(("Issues", f"{issue} leads with {issue_n:,} mentions. {leaders_by_gender(issues, 'issue_clean', 'mentions')} {selection_pattern(issues, 'issue_clean', 'Issue')}"))
        support_label, support_n = leader(support, "support_clean")
        if support_label:
            blocks.append(("Support", f"{support_label} is the leading response with {support_n:,} mentions. {leaders_by_gender(support, 'support_clean', 'mentions')}"))

    elif section == "Referrals":
        referred = records[records["referral_made_clean"].astype(str).eq("Yes")]
        blocks.append(("Referral rate", f"{len(referred):,} of {total:,} records are marked as referred ({len(referred) / total:.1%}). {positive_rate_by_gender(records, 'referral_made_clean', 'a referral')}"))
        site_rates = records.groupby("cfs_clean", observed=False).agg(total=("record_id", "count"), referred=("referral_made_clean", lambda s: s.astype(str).eq("Yes").sum()))
        site_rates = site_rates[site_rates["total"] >= 5]
        if not site_rates.empty:
            site_rates["rate"] = site_rates["referred"] / site_rates["total"]
            site = site_rates["rate"].idxmax()
            blocks.append(("Site comparison", f"Among sites with at least five records, {site} has the highest descriptive referral rate at {site_rates.loc[site, 'rate']:.1%}."))
        destination, destination_n = leader(referred, "referral_destination_grouped")
        agency, agency_n = leader(referred, "external_referral_agency_clean")
        detail = []
        if destination:
            detail.append(f"{destination} is the leading destination ({destination_n:,})")
        if agency:
            detail.append(f"{agency} is the leading named external agency ({agency_n:,})")
        if detail:
            blocks.append(("Referral destinations", "; ".join(detail) + ". " + leaders_by_gender(referred, "referral_destination_grouped", "records")))

    elif section == "Data Quality":
        fields = {
            "date": records["date"].notna(), "gender": ~records["gender_clean"].astype(str).isin([MISSING, REVIEW]),
            "age": records["age_clean"].notna(), "CFS / site": ~records["cfs_clean"].astype(str).isin([MISSING, REVIEW]),
            "location": ~records["location_clean"].astype(str).isin([MISSING, REVIEW]),
            "first visit": records["first_visit_clean"].astype(str).isin(["Yes", "No"]),
            "referral": records["referral_made_clean"].astype(str).isin(["Yes", "No"]),
        }
        completeness = sorted(((label, int(mask.sum()) / total) for label, mask in fields.items()), key=lambda item: item[1])
        blocks.append(("Completeness", f"The lowest headline completeness is {completeness[0][0]} at {completeness[0][1]:.1%}; the highest is {completeness[-1][0]} at {completeness[-1][1]:.1%}."))
        blocks.append(("Gender", gender_summary()))
        schema_missing = [column for column in CORE_ANALYSIS_COLUMNS if column not in records.columns]
        blocks.append(("Schema", "All required analysis columns are available." if not schema_missing else f"{len(schema_missing):,} required analysis columns are missing: {', '.join(schema_missing[:5])}."))

    else:  # Records & Export
        blocks.append(("Records", f"The table contains {total:,} rows after applying the current filters. {gender_summary()}"))
        blocks.append(("Export", "The optional CSV export excludes direct identifiers, sensitive locations, device/user identifiers, notes and UUID fields."))

    if not blocks:
        return "The available filtered tables do not support a sufficiently clear descriptive finding."
    return "\n\n".join(f"**{heading}.** {text.strip()}" for heading, text in blocks)


@st.cache_data(show_spinner=False, max_entries=2)
def cached_schema_readiness(fingerprint: str, raw_rows: int, rows: int, columns: tuple, _data: pd.DataFrame) -> pd.DataFrame:
    """Uses the full dataset, so it only changes when the data does."""
    return schema_readiness_table(_data)


def schema_readiness_table(data: pd.DataFrame) -> pd.DataFrame:
    rows = []
    for col in CORE_ANALYSIS_COLUMNS:
        present = col in data.columns
        filled = 0
        if present:
            filled = int((data[col].notna() & data[col].astype(str).str.strip().ne("") & data[col].astype(str).ne(MISSING)).sum())
        rows.append({
            "Analysis column": col,
            "Status": "Available" if present else "Missing",
            "Records filled": filled,
        })
    out = pd.DataFrame(rows)
    return out.sort_values(["Status", "Analysis column"], ascending=[True, True]).reset_index(drop=True)

def finalize_dashboard_records(df):
    """Apply the established display rules once per combined source snapshot."""
    if not df.empty:
        # Re-enforce the reporting-date contract after every cache load so a
        # previously prepared dataframe cannot retain the manual-entry date.
        if "entered_date" not in df.columns:
            df["entered_date"] = pd.to_datetime(df.get("date"), errors="coerce").dt.normalize()
        df["today_date"] = pd.to_datetime(df.get("today"), errors="coerce").dt.normalize()
        cached_submission_date = (
            pd.to_datetime(df.get("submission_time"), errors="coerce", utc=True)
            .dt.tz_convert(None)
            .dt.normalize()
        )
        df["date"] = df["today_date"].combine_first(cached_submission_date).combine_first(df["entered_date"])
        df["month"] = df["date"].dt.to_period("M").astype("string")
        df["date_source"] = pd.Series("Entered date fallback", index=df.index, dtype="string")
        df.loc[cached_submission_date.notna(), "date_source"] = "Submission time fallback"
        df.loc[df["today_date"].notna(), "date_source"] = "Kobo today"
        if "age_clean" in df.columns:
            enforced_age_groups = df["age_clean"].map(age_group)
        elif "child_age" in df.columns:
            enforced_age_groups = df["child_age"].map(age_group)
        else:
            enforced_age_groups = pd.Series(MISSING, index=df.index)
        df["age_group"] = pd.Categorical(
            enforced_age_groups.astype(str),
            categories=AGE_GROUP_ORDER,
            ordered=True,
        )
        if "camp_of_information_seeking" in df.columns:
            df["settlement_clean"] = df["camp_of_information_seeking"].map(clean_settlement)
        # Enforce location labels after every load, including data returned from an
        # older in-memory/persisted prepared cache. This prevents XML codes and
        # legacy labels from resurfacing in filters without requiring a data reload.
        if "location_raw" in df.columns:
            location_source = df["location_raw"].where(
                df["location_raw"].notna() & df["location_raw"].astype(str).str.strip().ne(""),
                df.get("location_clean", pd.Series(MISSING, index=df.index)),
            )
        else:
            location_source = df.get("location_clean", pd.Series(MISSING, index=df.index))
        df["location_clean"] = location_source.map(clean_location)
        if "cfs_raw" in df.columns:
            cfs_source = df["cfs_raw"].where(
                df["cfs_raw"].notna() & df["cfs_raw"].astype(str).str.strip().ne(""),
                df.get("cfs_clean", pd.Series(MISSING, index=df.index)),
            )
        else:
            cfs_source = df.get("cfs_clean", pd.Series(MISSING, index=df.index))
        df["cfs_clean"] = cfs_source.map(clean_cfs)
    return df


def clear_value_caches() -> None:
    """Release the per-value lookup caches once a dataset is prepared. They
    only speed up building it, and would otherwise hold memory until restart."""
    for function in (norm_text, smart_title, yes_no, clean_first_visit, clean_gender, clean_staff,
                     clean_issue_other, clean_referral_destination, clean_location, clean_settlement,
                     clean_cfs, clean_disability_type, is_game_placeholder, clean_game_label,
                     _issue_labels_cached, nonmissing_value, source_blank, source_comparable):
        function.cache_clear()
    _game_labels_cached.cache_clear()


def dashboard_render_frame(snapshot):
    """Copy values for one rerun without deep-copying the private audit.

    The cached snapshot retains its complete audit. Constructing from a frame
    deliberately omits attrs; .copy() would recursively duplicate those attrs.
    An independent value copy prevents page edits changing the shared cache.
    """
    return pd.DataFrame(snapshot, copy=True)


# One entry: each 30-minute refresh window replaces the previous dataset
# instead of keeping up to four full copies in memory.
@st.cache_resource(show_spinner=False, ttl=KOBO_CACHE_TTL_SECONDS, max_entries=1)
def load_combined_dashboard(base_url, asset_uid, token, signatures, archive_timezone="UTC", refresh_nonce=0,
                            use_live=True, version=COMBINED_SOURCE_VERSION, refresh_window=0):
    """Reconcile raw sources before running the established calculations once."""
    del version, refresh_window
    frames, archive_errors = [], []
    primary_available = False
    for position, signature in enumerate(signatures):
        source_file_label = f"{'Primary' if position == 0 else 'Secondary'} / {Path(signature[0]).name}"
        try:
            raw = load_archive(signature)
            normalized = normalize_source(raw, "Historical archive", source_file_label,
                                          RAW_TO_TRANSFORMED_COLUMNS, norm_text, ANALYSIS_COLUMN_NAMES, archive_timezone,
                                          yes_no_parser=yes_no)
        except Exception as error:
            archive_errors.append({"file": source_file_label, "error_type": type(error).__name__})
        else:
            primary_available = primary_available or position == 0
            frames.append(normalized)
    fetched_at, pages = None, 0
    if use_live:
        raw_live, fetched_at, pages = fetch_kobo_submissions(base_url, asset_uid, token, refresh_nonce)
        frames.append(normalize_source(raw_live, "Live Kobo", "Kobo API", RAW_TO_TRANSFORMED_COLUMNS,
                                       norm_text, ANALYSIS_COLUMN_NAMES, yes_no_parser=yes_no))
    elif not frames:
        raise RuntimeError("No readable historical or local archive was found.")
    combined, metadata = reconcile(frames)
    private_audit = combined.attrs.pop("private_reconciliation_audit", [])
    # Preserve prepare_data's numeric record_id and all four related tables.
    df, issues, supports, games = prepare_data(combined)
    df = finalize_dashboard_records(df)
    # Locations and sites are re-derived above, so unify their labels again.
    df, issues, supports, games = harmonise_display_labels(df, issues, supports, games)
    for long_frame in (issues, supports, games):
        for field in PUBLIC_SOURCE_FIELDS:
            long_frame[field] = long_frame["record_id"].map(df.set_index("record_id")[field])
    dates = pd.to_datetime(df["date"], errors="coerce")
    metadata.update({
        "mode": "Historical archive + Live Kobo" if use_live and metadata["historical_rows"] else
                ("Live Kobo only" if use_live else "Historical archive only"),
        "archive_errors": archive_errors, "primary_archive_available": primary_available,
        "dashboard_rows": len(df), "excluded_rows": len(combined) - len(df),
        "earliest_reporting_date": dates.min().isoformat() if dates.notna().any() else None,
        "latest_reporting_date": dates.max().isoformat() if dates.notna().any() else None,
        "fetched_at": fetched_at or datetime.now(timezone.utc).isoformat(), "api_pages": pages,
    })
    for frame in (df, issues, supports, games):
        frame.attrs["source_metadata"] = metadata
    df.attrs["private_reconciliation_audit"] = private_audit
    assert df["record_id"].is_unique
    for frame in (issues, supports, games):
        assert set(frame["record_id"]).issubset(set(df["record_id"]))
    clear_value_caches()
    return len(combined), df, issues, supports, games, metadata["fetched_at"], pages


def combined_session_snapshot(context, signatures, archive_timezone, refresh_nonce, use_live):
    """Retain a complete same-source snapshot after a failed refresh."""
    source_identity = (*context[:2], hashlib.sha256(context[2].encode()).hexdigest(), use_live)
    refresh_window = int(time.time() // KOBO_CACHE_TTL_SECONDS)
    identity = (source_identity, signatures, archive_timezone, refresh_nonce, COMBINED_SOURCE_VERSION, refresh_window)
    saved = st.session_state.get("cfs_combined_snapshot")
    if saved is not None and saved[0][0] != source_identity:
        saved = None
        st.session_state.pop("cfs_combined_snapshot", None)
    if saved is None or saved[0] != identity:
        try:
            result = load_combined_dashboard(*context, signatures, archive_timezone, refresh_nonce, use_live,
                                            COMBINED_SOURCE_VERSION, refresh_window)
        except Exception:
            if saved is None:
                raise
            st.session_state["cfs_source_refresh_failed"] = True
        else:
            saved = (identity, result)
            st.session_state["cfs_combined_snapshot"] = saved
            st.session_state.pop("cfs_source_refresh_failed", None)
    return saved[1]


def render_reconciliation(metadata):
    """Routine diagnostics live inside this collapsed sidebar panel."""
    st.caption(metadata.get("mode", "Unknown"))
    st.dataframe(pd.DataFrame([
        {"Measure": "Historical rows received", "Rows": metadata["historical_rows"]},
        {"Measure": "Live Kobo rows received", "Rows": metadata["live_rows"]},
        {"Measure": "Equivalent duplicates removed", "Rows": metadata["duplicates_removed"]},
        {"Measure": "Combined rows / versions retained", "Rows": metadata["combined_rows"]},
        {"Measure": "Conflicting versions retained", "Rows": metadata["conflict_rows"]},
        {"Measure": "Dashboard rows (existing consent rule)", "Rows": metadata["dashboard_rows"]},
        {"Measure": "Excluded by existing consent rule", "Rows": metadata["excluded_rows"]},
    ]), hide_index=True, width="stretch")
    st.caption("Historical + live − equivalent duplicates = combined rows. Retained versions are not necessarily unique original submissions.")
    st.write("Historical input by file:", metadata["per_file_rows"])
    st.write("Retained source ownership:", metadata["source_breakdown"])
    st.write("Source membership:", metadata["source_membership_breakdown"])
    st.caption(f"Distinct version UUIDs: {metadata['distinct_uuids']:,}; distinct root UUIDs: {metadata['distinct_root_uuids']:,}.")
    st.caption(f"Equivalent UUID groups: {metadata['duplicate_uuid_groups']:,}; root revision groups: {metadata['root_revision_groups']:,}; ID collision groups: {metadata['id_collision_groups']:,}.")
    st.caption(f"Unresolved identities: {metadata['identity_unresolved_rows']:,}; possible duplicates without UUID: {metadata['possible_duplicates_without_uuid']:,} (retained).")
    st.caption(f"Submission timestamps (UTC): {metadata.get('earliest_submission_utc')} to {metadata.get('latest_submission_utc')}; missing dates: {metadata['missing_submission_dates']:,}.")
    st.caption(f"Reporting dates (today first): {metadata.get('earliest_reporting_date')} to {metadata.get('latest_reporting_date')}.")
    for diagnostic in metadata.get("source_diagnostics", []):
        if not diagnostic.get("rows"):
            continue
        st.markdown(f"**{diagnostic['file']}**")
        if diagnostic["missing_fields"] or diagnostic["extra_fields"] or diagnostic["conversion_issues"] or diagnostic["alias_conflicts"]:
            st.warning("This source differs from the expected schema; missing values stay empty and alternate values remain private.")
        st.write("Missing fields:", diagnostic["missing_fields"])
        st.write("Extra fields:", diagnostic["extra_fields"])
        st.write("Source data types:", diagnostic["original_types"])
        st.write("Parsing issues:", diagnostic["conversion_issues"])
        st.write("Contradictory aliases:", diagnostic["alias_conflicts"])
        if diagnostic["timezone_note"]:
            st.warning(diagnostic["timezone_note"])
    if metadata.get("archive_errors"):
        st.write("Unavailable archives:", metadata["archive_errors"])


# -----------------------------------------------------------------------------
# Streamlit app
# -----------------------------------------------------------------------------
st.set_page_config(page_title="Tdh Kenya CFS Dashboard", page_icon="📊", layout="wide", initial_sidebar_state="expanded")
load_external_css(CSS_PATH)

# Optional OIDC protection for public/multi-user hosting. Set AUTH_REQUIRED=true
# and configure Streamlit's [auth] secrets to activate it.
auth_required = str(setting("AUTH_REQUIRED", "false")).strip().lower() in {"1", "true", "yes", "on"}
if auth_required and not st.user.is_logged_in:
    st.title("Tdh Kenya CFS Dashboard")
    st.info("Sign in with your organisation account to access this dashboard.")
    st.button("Sign in", type="primary", on_click=st.login)
    st.stop()

page_header(
    "Tdh Kenya Child Friendly Spaces Dashboard",
    "Professional monitoring dashboard for CFS visits, demographics, protection issues, support, activities, referrals, and data quality.",
)

def clear_filter_keys(*keys: str) -> None:
    """Return filter widgets to "all". Values are assigned, not deleted, so the
    browser shows the cleared widget too; deleting a live widget's key leaves
    the old selection visible even though the data is no longer filtered."""
    for state_key in keys:
        if state_key.startswith("filter_values_"):
            st.session_state[state_key] = []
        elif state_key == "filter_date_preset":
            st.session_state[state_key] = "All time"
        else:
            st.session_state.pop(state_key, None)


def reset_dashboard_filters() -> None:
    """Clear every filter before the widgets are recreated on the next run."""
    clear_filter_keys(*[
        state_key for state_key in list(st.session_state.keys())
        if state_key.startswith(("filter_", "staff_device_audit_"))
        or state_key in {"date_from_filter", "date_to_filter"}
    ])


# Filters come first in the sidebar. Source status, reconciliation and app
# details are rendered later and therefore appear below the filters.
filter_panel = st.sidebar.container()

data_path = Path(os.environ.get("CFS_DATA_PATH") or HISTORICAL_PRIMARY_PATH)
secondary_paths = list(HISTORICAL_SECONDARY_PATHS)
# Retain the old local fallback only when none of the explicit archives exists.
if not any(path.exists() for path in [data_path, *secondary_paths]):
    fallback_path = resolve_data_path()
    if fallback_path.exists():
        secondary_paths.append(fallback_path)
signatures = archive_signatures(data_path, secondary_paths)
archive_timezone = str(setting("ARCHIVE_SUBMISSION_TIMEZONE", "UTC"))
st.session_state.setdefault("kobo_refresh_nonce", 0)
st.session_state.setdefault("cfs_archive_only_requested", False)
uses_live_data = kobo_configured() and not st.session_state.cfs_archive_only_requested
context = (str(setting("KOBO_BASE_URL", "https://kf.kobotoolbox.org")).rstrip("/"),
           str(setting("KOBO_ASSET_UID", "")), str(setting("KOBO_TOKEN", "")))
load_started_at = time.perf_counter()
# The loading indicator disappears once data is ready; load time is listed in
# the sidebar's "Live data & performance" panel instead of the page body.
startup_slot = st.empty()
startup_status = startup_slot.status("Loading combined historical and live dashboard data…", expanded=False)
try:
    raw_count, df, issue_long, support_long, game_long, fetched_at, page_count = combined_session_snapshot(
        context, signatures, archive_timezone, st.session_state.kobo_refresh_nonce, uses_live_data
    )
except Exception:
    startup_status.update(label="Dashboard sources could not be loaded completely", state="error")
    st.error("The dashboard could not load a complete dataset from the selected sources.")
    st.info("Check source files, archive timezone, Kobo server, asset UID, token permissions and network. Raw responses/credentials are not displayed.")
    readable_archive = False
    for signature in signatures:
        try:
            load_archive(signature)
        except Exception:
            continue
        readable_archive = True
        break
    if uses_live_data and readable_archive:
        st.warning("Archive-only mode excludes current Kobo submissions and is incomplete.")
        if st.button("Use historical archive only", key="cfs_choose_archive_only"):
            st.session_state.cfs_archive_only_requested = True
            st.rerun()
    elif kobo_configured() and st.button("Retry live Kobo", key="cfs_retry_live_error"):
        st.session_state.cfs_archive_only_requested = False
        st.session_state.kobo_refresh_nonce += 1
        st.rerun()
    st.stop()
source_metadata = df.attrs.get("source_metadata", {})
# Page filters must not carry the large private audit or mutate cached frames.
df = dashboard_render_frame(df)
source_mode = source_metadata.get("mode", "Unknown")
source_label = source_mode
source_fingerprint = source_metadata.get("fingerprint", "")
source_stat = None
source_modified = pd.to_datetime(fetched_at, utc=True).tz_convert("Africa/Nairobi").strftime("%d %b %Y %H:%M EAT")
if st.session_state.get("cfs_source_refresh_failed"):
    st.warning(f"Refresh failed. Showing the last complete combined snapshot loaded at {source_modified}; data may be out of date.")
if not uses_live_data:
    st.warning("Historical archive only — current Kobo submissions are unavailable in this view.")
    if kobo_configured() and st.button("Retry live Kobo", key="cfs_retry_live"):
        st.session_state.cfs_archive_only_requested = False
        st.session_state.kobo_refresh_nonce += 1
        st.rerun()
if not source_metadata.get("primary_archive_available"):
    st.warning("The supplied primary historical archive is missing or unreadable. Any available older snapshots and live Kobo are shown; historical coverage may be incomplete.")
with st.sidebar.expander("Historical + live reconciliation", expanded=False):
    render_reconciliation(source_metadata)

load_elapsed_seconds = time.perf_counter() - load_started_at
startup_slot.empty()


if df.empty:
    st.error("The dataset was loaded, but no analysable records remained after preparation.")
    st.info("This usually means the consent field or transformed column mapping changed. Check Data Quality → Analysis Schema Readiness after verifying the source file.")

# One quiet status line replaces the load banner, the revision warning and the
# source caption. Revision rows stay visible here and in the sidebar panel.
source_bits = [html_lib.escape(str(source_mode)), f"Updated {html_lib.escape(source_modified)}"]
if source_metadata.get("conflict_rows"):
    source_bits.append(
        f"<span class='source-flag'>{source_metadata['conflict_rows']:,} revision rows kept — counts may include "
        "repeat versions of a submission (see Historical + live reconciliation)</span>"
    )
st.markdown(f"<div class='source-line'>{' · '.join(source_bits)}</div>", unsafe_allow_html=True)

with st.sidebar.expander("ℹ Live data & performance", expanded=False):
    st.caption(f"Source: {source_label}")
    st.caption(f"Refresh window: {KOBO_CACHE_TTL_SECONDS} seconds" if uses_live_data else "Refresh mode: file change")
    if uses_live_data:
        st.caption(f"API pages fetched: {page_count:,}")
    elif source_stat is not None:
        st.caption(f"Workbook size: {source_stat.st_size / (1024 * 1024):.2f} MB")
        st.caption(f"Source fingerprint: {source_fingerprint[:12]}")
    st.caption(f"Load/cache lookup: {load_elapsed_seconds:.3f} seconds")
    st.caption(f"Raw records: {raw_count:,}")
    st.caption(f"Analysable records: {len(df):,}")
    if st.button("Fetch latest Kobo data" if uses_live_data else "Refresh data cache", key="admin_refresh_data_cache", use_container_width=True):
        if uses_live_data:
            st.session_state.kobo_refresh_nonce += 1
            fetch_kobo_submissions.clear()
            load_kobo_dashboard_data.clear()
            fetch_kobo_schema_map.clear()
            fetch_kobo_support_choice_map.clear()
            fetch_kobo_location_choice_maps.clear()
            fetch_kobo_cfs_choice_maps.clear()
        else:
            load_archive.clear()
            st.session_state.kobo_refresh_nonce += 1
        load_combined_dashboard.clear()
        st.rerun()

# App details sit below the filters and source status.
st.sidebar.divider()
st.sidebar.caption(APP_VERSION)
if auth_required:
    st.sidebar.caption(f"Signed in: {getattr(st.user, 'email', getattr(st.user, 'name', 'Authenticated user'))}")
    st.sidebar.button("Sign out", on_click=st.logout, use_container_width=True)
with st.sidebar.expander("How to use this dashboard", expanded=False):
    st.markdown(
        "1. Set **filters** at the top of this panel; the record count updates as you go.\n"
        "2. Choose a **dashboard section** above the analysis; filters carry across sections.\n"
        "3. Remove one filter from the chips above the analysis, or use **Reset all**.\n\n"
        "**CPV:** Community-based protection volunteer  \n"
        "**First-visit rate:** Share recorded as visiting for the first time  \n"
        "**Mention count:** One record may contain several selected responses"
    )

DATE_PRESETS = {"All time": None, "Last 30 days": 30, "Last 90 days": 90, "Custom": "custom"}

with filter_panel:
    # Choosing what to look at comes first; the filters below apply to every section.
    section = nav_menu(SECTION_OPTIONS)
    filter_header_slot = st.container()

    valid_dates = df["date"].dropna()
    filtered = df.copy()
    with st.container(border=True):
        if not valid_dates.empty:
            min_date, max_date = valid_dates.min().date(), valid_dates.max().date()
            date_preset = st.segmented_control(
                "Date submitted",
                list(DATE_PRESETS),
                default="All time",
                key="filter_date_preset",
                help="Quick ranges count back from the latest record in the data.",
            ) or "All time"
            if date_preset == "Custom":
                c1, c2 = st.columns(2)
                with c1:
                    from_date = st.date_input("From", value=min_date, min_value=min_date, max_value=max_date, key="date_from_filter", format="DD/MM/YYYY")
                with c2:
                    to_date = st.date_input("To", value=max_date, min_value=min_date, max_value=max_date, key="date_to_filter", format="DD/MM/YYYY")
                if from_date > to_date:
                    from_date, to_date = to_date, from_date
            else:
                preset_days = DATE_PRESETS[date_preset]
                from_date = max(min_date, max_date - pd.Timedelta(days=preset_days - 1).to_pytimedelta()) if preset_days else min_date
                to_date = max_date
                st.caption(f"{from_date:%d %b %Y} – {to_date:%d %b %Y}")
            filtered = filtered[filtered["date"].between(pd.to_datetime(from_date), pd.to_datetime(to_date), inclusive="both")].copy()
            date_label = f"{from_date:%d %b %Y} – {to_date:%d %b %Y}"
            date_is_filtered = from_date != min_date or to_date != max_date
        else:
            st.caption("Date submitted: no dates recorded in the current data.")
            date_label = "All available dates"
            date_is_filtered = False

    with st.container(border=True):
        st.markdown("<div class='filter-group-label'>Location</div>", unsafe_allow_html=True)
        st.caption("Narrow from camp to a single site. Each list only offers values inside your earlier choices. Leave a list empty to include everything.")
        selected_camp = multiselect_filter("Camp", filtered, "settlement_clean", "All camps")
        filtered = filter_if_selected(filtered, "settlement_clean", selected_camp)
        selected_location = multiselect_filter("Specific location", filtered, "location_clean", "All locations")
        filtered = filter_if_selected(filtered, "location_clean", selected_location)
        selected_cfs = multiselect_filter("CFS / site", filtered, "cfs_clean", "All sites")
        filtered = filter_if_selected(filtered, "cfs_clean", selected_cfs)

    with st.container(border=True):
        selected_staff = multiselect_filter(
            "Staff / CPV", filtered, "staff_clean", "All staff",
            help_text="Type a name to search. Leave empty to include every staff member.",
        )
        filtered = filter_if_selected(filtered, "staff_clean", selected_staff)

    active_filter_count = int(date_is_filtered) + sum(bool(values) for values in [selected_camp, selected_location, selected_cfs, selected_staff])
    with filter_header_slot:
        title_col, reset_col = st.columns([3, 2], vertical_alignment="center")
        with title_col:
            badge_class = "filter-badge is-active" if active_filter_count else "filter-badge"
            st.markdown(
                f"<div class='filter-panel-title'>Filters <span class='{badge_class}'>{active_filter_count} active</span></div>",
                unsafe_allow_html=True,
            )
        with reset_col:
            st.button(
                "Reset all", key="reset_all_filters", on_click=reset_dashboard_filters,
                disabled=active_filter_count == 0, width="stretch",
                help="Clear every filter. Your dashboard section stays the same.",
            )
        st.markdown(
            f"<div class='filter-result-card' role='status' aria-live='polite'>"
            f"<span>Matching records</span><b>{len(filtered):,} <small>of {len(df):,}</small></b></div>",
            unsafe_allow_html=True,
        )
        if filtered.empty and active_filter_count:
            st.warning("No records match these filters. Remove the most recent filter or use Reset all.")

ctx_cols = ["record_id", "settlement_clean", "location_clean", "cfs_clean", "staff_clean", "gender_clean", "age_group"]
# Build only the multi-response datasets required by the active section. These
# merges were previously performed three times on every navigation/filter rerun.
needs_issues = section in {"Overview", "Protection & Support"}
needs_support = section in {"Overview", "Protection & Support"}
needs_games = section in {"Overview", "Games & Activities"}
issue_context = issue_long.merge(filtered[ctx_cols], on="record_id", how="inner") if needs_issues and not filtered.empty else issue_long.iloc[0:0]
support_context = support_long.merge(filtered[ctx_cols], on="record_id", how="inner") if needs_support and not filtered.empty else support_long.iloc[0:0]
game_context = game_long.merge(filtered[ctx_cols], on="record_id", how="inner") if needs_games and not filtered.empty else game_long.iloc[0:0]

st.markdown(
    f"<div class='record-status' role='status'>Showing {len(filtered):,} of {len(df):,} records · {html_lib.escape(date_label)}</div>",
    unsafe_allow_html=True,
)


active_filter_chips = []
if date_is_filtered:
    active_filter_chips.append((f"Date: {date_label}", ("filter_date_preset", "date_from_filter", "date_to_filter")))
for label, values, column in [
    ("Camp", selected_camp, "settlement_clean"), ("Location", selected_location, "location_clean"),
    ("CFS", selected_cfs, "cfs_clean"), ("Staff", selected_staff, "staff_clean"),
]:
    if values:
        display_values = ", ".join(map(str, values[:2])) + (f" +{len(values) - 2}" if len(values) > 2 else "")
        active_filter_chips.append((f"{label}: {display_values}", (f"filter_values_{column}",)))
if active_filter_chips:
    with st.container(horizontal=True, gap="small", key="active_filter_chips"):
        for position, (label, keys) in enumerate(active_filter_chips):
            st.button(
                label, key=f"remove_filter_chip_{position}", icon=":material/close:",
                on_click=clear_filter_keys, args=keys, help=f"Remove filter — {label}",
            )
        st.button("Clear all filters", key="clear_all_filters_main", type="tertiary", on_click=reset_dashboard_filters)
else:
    st.caption("No filters applied · showing the full analysable dataset")

# A concise, filter-aware warning surfaces material data-quality issues without
# changing any analytical section or excluding additional records.
dq_checks = {
    "missing dates": int(filtered["date"].isna().sum()),
    "missing CFS/site": int(filtered["cfs_clean"].astype(str).eq(MISSING).sum()),
    "unresolved locations": int(filtered["location_clean"].astype(str).isin([MISSING, REVIEW]).sum()),
    "invalid/missing ages": int(filtered["age_clean"].isna().sum()),
}
dq_alert_threshold = max(5, round(len(filtered) * 0.05)) if len(filtered) else 1
dq_issues = [f"{count:,} {label}" for label, count in dq_checks.items() if count >= dq_alert_threshold]
if dq_issues:
    st.warning("Data-quality notice for the current filters: " + "; ".join(dq_issues) + ". Review the Data Quality section for details.")

# The complete landing-page summary appears only on Overview. Other sections
# already retain the compact record/date status and active-filter chips above,
# allowing users to reach section-specific analysis without repeated scrolling.
if section == "Overview":
    referral_rate = filtered["referral_made_clean"].astype(str).eq("Yes").mean() if len(filtered) else 0
    first_visit_rate = filtered["first_visit_clean"].astype(str).eq("Yes").mean() if len(filtered) else 0
    disability_rate = filtered["disability_status_clean"].astype(str).eq("Yes").mean() if len(filtered) else 0
    avg_age = filtered["age_clean"].mean() if len(filtered) else None

    k1, k2, k3, k4, k5, k6 = st.columns(6)
    with k1:
        metric_card("Total CFS visits", f"{len(filtered):,}", "Filtered records", "primary")
    with k2:
        metric_card("Referral rate", f"{referral_rate:.1%}", "Referral marked Yes", "success")
    with k3:
        metric_card("First visit rate", f"{first_visit_rate:.1%}", "First visit marked Yes", "primary")
    with k4:
        metric_card("Disability prevalence", f"{disability_rate:.1%}", "Children recorded as Yes", "warning")
    with k5:
        metric_card("Issue mentions", f"{len(issue_context):,}", "Multi-response count", "warning")
    with k6:
        metric_card("Avg child age", f"{avg_age:.1f}" if pd.notna(avg_age) else "N/A", "Years", "neutral")

    section_header("Quick Insights", "Fast outlook for the currently filtered dataset.")
    qi1, qi2, qi3, qi4, qi5 = st.columns(5)
    top_camp, top_camp_count = top_category(filtered, "settlement_clean", [MISSING])
    top_site, top_site_count = top_category(filtered, "cfs_clean", [MISSING])
    top_staff, top_staff_count = top_category(filtered, "staff_clean", [MISSING])
    top_issue, top_issue_count = top_category(issue_context, "issue_clean", [MISSING])
    top_game, top_game_count = top_category(game_context, "game_clean", [MISSING])
    staff_represented = filtered.loc[~filtered["staff_clean"].astype(str).isin([MISSING, REVIEW]), "staff_clean"].nunique() if "staff_clean" in filtered.columns else 0
    with qi1:
        insight_card("Camp with most records", top_camp, f"{top_camp_count:,} records")
    with qi2:
        insight_card("Leading CFS / site", top_site, f"{top_site_count:,} records")
    with qi3:
        insight_card("Staff represented", f"{staff_represented:,}", f"Top: {top_staff} ({top_staff_count:,})")
    with qi4:
        insight_card("Most reported issue", top_issue, f"{top_issue_count:,} mentions")
    with qi5:
        insight_card("Top game / activity", top_game, f"{top_game_count:,} records")

active_meta = SECTION_META[section]
if section != "Overview":
    st.button("← Overview", key="back_to_overview", on_click=go_to_overview)
section_intro_card(section)

with st.expander("Findings from the current tables", expanded=(section == "Overview")):
    st.caption("Automatically generated, filter-aware descriptive findings. They summarize observed patterns and do not establish causes.")
    if section == "Overview":
        section_narrative = build_table_driven_narrative(section, filtered, issue_context, support_context, game_context)
        st.markdown(section_narrative)
    elif st.button("Generate findings", key=f"generate_findings_{section}", use_container_width=False):
        section_narrative = build_table_driven_narrative(section, filtered, issue_context, support_context, game_context)
        st.markdown(section_narrative)
    else:
        st.caption("Generate this narrative only when needed to keep section navigation fast.")

# -----------------------------------------------------------------------------
# Sections
# -----------------------------------------------------------------------------
if section == "Overview":
    st.caption("Records where consent was 'No' are excluded from all dashboard analytics.")

    with st.expander("Quick guide to dashboard views", expanded=False):
        st.markdown(
            "**Summary:** current results and change over time  \n"
            "**People & Services:** children reached, staff delivery and activities  \n"
            "**Protection Pathway:** reported needs, support and referrals  \n"
            "**Data Management:** quality review, records and privacy-safe exports"
        )

    st.divider()
    topic_header("Coverage: Camp Records by Gender")
    camp_table = table_with_total(filtered, ["settlement_clean"], ["gender_clean"])
    render_table(camp_table, "Camp Records by Gender", "overview_camp")
    camp_chart = count_table(filtered, ["settlement_clean", "gender_clean"])
    camp_chart = add_top_n_control(camp_chart, "settlement_clean", "overview_camp", default=5)
    bar_chart(camp_chart, "Count", "settlement_clean", "gender_clean", "Overview: camp records by gender", horizontal=True, height=420)

    st.divider()
    topic_header("Beneficiary Profile: Age Group by Gender")
    age_table = table_with_total(filtered, ["age_group"], ["gender_clean"])
    render_table(age_table, "Age Group by Gender", "overview_age")
    age_chart = count_table(filtered, ["age_group", "gender_clean"], order_col="age_group")
    if not age_chart.empty:
        # Plotly renders plain strings more reliably than pandas categorical
        # values after the expanded age-band ordering is applied.
        age_chart = age_chart.copy()
        age_chart["age_group"] = age_chart["age_group"].astype(str)
        age_chart["gender_clean"] = age_chart["gender_clean"].astype(str)
        age_chart = age_chart[
            age_chart["age_group"].isin(
                [value for value in AGE_GROUP_ORDER if value != MISSING]
            )
            & age_chart["gender_clean"].isin(
                [value for value in GENDER_ORDER if value != MISSING]
            )
            & age_chart["Count"].gt(0)
        ].copy()
    bar_chart(
        age_chart,
        "age_group",
        "Count",
        "gender_clean",
        "Overview: age group by gender",
        height=480,
        category_orders={
            "age_group": [value for value in AGE_GROUP_ORDER if value != MISSING],
            "gender_clean": [value for value in GENDER_ORDER if value != MISSING],
        },
    )

    st.divider()
    topic_header("Protection: Top Reported Issues")
    issue_table = table_with_total(issue_context, ["issue_clean"], ["gender_clean"])
    render_table(issue_table, "Top Issues by Gender", "overview_issues")
    issue_chart = count_table(issue_context, ["issue_clean", "gender_clean"])
    issue_chart = add_top_n_control(issue_chart, "issue_clean", "overview_issues", default=10)
    bar_chart(issue_chart, "Count", "issue_clean", "gender_clean", "Overview: top issues by gender", horizontal=True, height=540)

elif section == "Monthly Trends":
    topic_header("Monthly Visit Trends")
    monthly = filtered.dropna(subset=["date"]).copy()
    if monthly.empty:
        st.info("No dated records available for the current filters.")
    else:
        monthly["month_label"] = monthly["date"].dt.to_period("M").astype(str)
        monthly["Month"] = monthly["date"].dt.strftime("%b %Y")
        vpm = monthly.groupby(["month_label", "Month"], observed=False).size().rename("Visits").reset_index().sort_values("month_label")
        line_chart(vpm, "Month", "Visits", title="Total CFS visits per month")

        gm = monthly.groupby(["month_label", "Month", "gender_clean"], observed=False).size().rename("Visits").reset_index().sort_values("month_label")
        gm = gm[gm["Visits"] > 0]
        line_chart(gm, "Month", "Visits", color="gender_clean", title="CFS visits by gender per month")

        summary = monthly.groupby(["month_label", "Month"], observed=False).agg(
            Total_Visits=("record_id", "count"),
            Girls=("gender_clean", lambda s: s.astype(str).eq("Girls").sum()),
            Boys=("gender_clean", lambda s: s.astype(str).eq("Boys").sum()),
            First_Visit_Yes=("first_visit_clean", lambda s: s.astype(str).eq("Yes").sum()),
            Referrals_Yes=("referral_made_clean", lambda s: s.astype(str).eq("Yes").sum()),
            Avg_Age=("age_clean", "mean"),
        ).reset_index().sort_values("month_label")
        summary["First Visit Rate %"] = (summary["First_Visit_Yes"] / summary["Total_Visits"] * 100).round(1)
        summary["Referral Rate %"] = (summary["Referrals_Yes"] / summary["Total_Visits"] * 100).round(1)
        summary["Avg_Age"] = summary["Avg_Age"].round(1)
        summary = summary.drop(columns=["month_label"]).rename(columns={"Total_Visits": "Total Visits", "First_Visit_Yes": "First-Visit Children", "Referrals_Yes": "Referrals Made", "Avg_Age": "Avg Age (yrs)"}).set_index("Month")
        summary.loc["Grand Total", ["Total Visits", "Girls", "Boys", "First-Visit Children", "Referrals Made"]] = summary[["Total Visits", "Girls", "Boys", "First-Visit Children", "Referrals Made"]].sum()
        render_table(summary, "Monthly Trends Summary", "monthly_summary", precision=1)

elif section == "CPVs KPIs":
    topic_header("CPV / Staff Performance Summary", default_view="Table")
    cpv = filtered.groupby("staff_clean", observed=False).agg(
        Records=("record_id", "count"),
        First_Visit_Yes=("first_visit_clean", lambda s: s.astype(str).eq("Yes").sum()),
        Referrals_Yes=("referral_made_clean", lambda s: s.astype(str).eq("Yes").sum()),
        Disability_Yes=("disability_status_clean", lambda s: s.astype(str).eq("Yes").sum()),
        Unique_CFS=("cfs_clean", "nunique"),
        First_Date=("date", "min"),
        Last_Date=("date", "max"),
    ).reset_index().sort_values("Records", ascending=False)
    if not cpv.empty:
        cpv["First Visit Rate %"] = (cpv["First_Visit_Yes"] / cpv["Records"] * 100).round(1)
        cpv["Referral Rate %"] = (cpv["Referrals_Yes"] / cpv["Records"] * 100).round(1)
        cpv["First_Date"] = pd.to_datetime(cpv["First_Date"], errors="coerce").dt.strftime("%d %b %Y").fillna("")
        cpv["Last_Date"] = pd.to_datetime(cpv["Last_Date"], errors="coerce").dt.strftime("%d %b %Y").fillna("")
    render_table(cpv.rename(columns={"staff_clean": "Staff / CPV", "First_Visit_Yes": "First Visits", "Referrals_Yes": "Referrals", "Disability_Yes": "Disability Count", "Unique_CFS": "Unique CFS", "First_Date": "First Date", "Last_Date": "Last Date"}), "CPV Performance Summary", "cpv_summary", precision=1)

    device_audit_password = configured_staff_device_password()
    try:
        device_audit_unlocked_until = float(
            st.session_state.get(STAFF_DEVICE_UNLOCK_UNTIL_KEY, 0) or 0
        )
    except (TypeError, ValueError):
        device_audit_unlocked_until = 0
    device_audit_unlocked = bool(
        device_audit_password and device_audit_unlocked_until > time.time()
    )
    if device_audit_unlocked_until and not device_audit_unlocked:
        lock_staff_device_audit()

    with st.expander(
        "🔒 Staff submission devices",
        expanded=device_audit_unlocked,
    ):
        st.caption(
            "Restricted operational view linking harmonised staff names to Kobo device and account metadata. "
            "Values follow the current dashboard filters and are not downloadable from this panel."
        )

        if not device_audit_password:
            st.warning(
                "This panel is disabled until STAFF_DEVICE_AUDIT_PASSWORD is configured in Streamlit Secrets."
            )
        elif not device_audit_unlocked:
            with st.form("staff_device_audit_unlock_form", clear_on_submit=False):
                st.text_input(
                    "Panel password",
                    type="password",
                    key=STAFF_DEVICE_PASSWORD_INPUT_KEY,
                )
                st.form_submit_button(
                    "Unlock staff device view",
                    type="primary",
                    on_click=unlock_staff_device_audit,
                )
            if st.session_state.get(STAFF_DEVICE_AUTH_ERROR_KEY, False):
                st.error("The password is incorrect. Access remains locked.")
        else:
            access_col, lock_col = st.columns([5, 1])
            with access_col:
                minutes_remaining = max(
                    1, int((device_audit_unlocked_until - time.time() + 59) // 60)
                )
                st.success(
                    f"Restricted view unlocked for this browser session ({minutes_remaining} minute(s) remaining)."
                )
            with lock_col:
                st.button(
                    "Lock now",
                    key="staff_device_audit_lock_button",
                    use_container_width=True,
                    on_click=lock_staff_device_audit,
                )

            device_source = filtered.loc[
                ~filtered["staff_clean"].astype(str).isin([MISSING, REVIEW]),
                [
                    "record_id",
                    "staff_clean",
                    "deviceid",
                    "username",
                    "submitted_by",
                    "submission_time",
                    "date",
                ],
            ].copy()

            if device_source.empty:
                st.info("No staff submissions match the current filters.")
            else:
                raw_device_id = device_source["deviceid"].fillna("").astype(str).str.strip()
                device_id_captured = ~raw_device_id.str.lower().isin(
                    {"", "nan", "none", "n/a", MISSING.lower()}
                )
                device_source["Device ID"] = raw_device_id.where(
                    device_id_captured, "Not captured"
                )

                submission_timestamp = pd.to_datetime(
                    device_source["submission_time"], errors="coerce", utc=True
                ).dt.tz_convert("Africa/Nairobi").dt.tz_localize(None)
                fallback_date = pd.to_datetime(device_source["date"], errors="coerce")
                device_source["_submission_timestamp"] = submission_timestamp.fillna(
                    fallback_date
                )

                def joined_device_metadata(series: pd.Series) -> str:
                    values = {
                        str(value).strip()
                        for value in series
                        if pd.notna(value)
                        and str(value).strip()
                        and str(value).strip().lower()
                        not in {"nan", "none", "n/a", MISSING.lower()}
                    }
                    return ", ".join(sorted(values)) if values else "Not captured"

                device_summary = (
                    device_source.groupby(
                        ["staff_clean", "Device ID"], observed=True, dropna=False
                    )
                    .agg(
                        Records=("record_id", "count"),
                        Kobo_Username=("username", joined_device_metadata),
                        Kobo_Submitted_By=("submitted_by", joined_device_metadata),
                        First_Submission=("_submission_timestamp", "min"),
                        Last_Submission=("_submission_timestamp", "max"),
                    )
                    .reset_index()
                    .rename(
                        columns={
                            "staff_clean": "Staff / CPV",
                            "Kobo_Username": "Kobo username",
                            "Kobo_Submitted_By": "Kobo submitted by",
                            "First_Submission": "First submission",
                            "Last_Submission": "Latest submission",
                        }
                    )
                    .sort_values(["Records", "Staff / CPV"], ascending=[False, True])
                )
                for timestamp_col in ["First submission", "Latest submission"]:
                    device_summary[timestamp_col] = (
                        pd.to_datetime(device_summary[timestamp_col], errors="coerce")
                        .dt.strftime("%d %b %Y %H:%M")
                        .fillna("Not captured")
                    )

                captured_records = int(device_id_captured.sum())
                unique_devices = int(
                    raw_device_id.loc[device_id_captured].replace("", pd.NA).nunique()
                )
                coverage = captured_records / len(device_source) if len(device_source) else 0
                d1, d2, d3 = st.columns(3)
                with d1:
                    st.metric("Devices captured", f"{unique_devices:,}")
                with d2:
                    st.metric("Records with device ID", f"{captured_records:,}")
                with d3:
                    st.metric("Device ID coverage", f"{coverage:.1%}")

                st.markdown("**Search protected table**")
                with st.form("staff_device_audit_search_form", clear_on_submit=False):
                    search_input_col, search_button_col = st.columns([5, 1])
                    with search_input_col:
                        st.text_input(
                            "Search staff or device metadata",
                            key=STAFF_DEVICE_SEARCH_INPUT_KEY,
                            placeholder="Enter staff name, device ID or Kobo account",
                            label_visibility="collapsed",
                        )
                    with search_button_col:
                        st.form_submit_button(
                            "Search",
                            type="primary",
                            use_container_width=True,
                            on_click=apply_staff_device_search,
                        )

                active_device_search = str(
                    st.session_state.get(STAFF_DEVICE_SEARCH_ACTIVE_KEY, "")
                ).strip()
                displayed_device_summary = device_summary
                if active_device_search:
                    search_matches = device_summary.apply(
                        lambda column: column.astype(str).str.contains(
                            active_device_search,
                            case=False,
                            regex=False,
                            na=False,
                        )
                    ).any(axis=1)
                    displayed_device_summary = device_summary.loc[search_matches].copy()
                    search_status_col, clear_search_col = st.columns([5, 1])
                    with search_status_col:
                        st.caption(
                            f"{len(displayed_device_summary):,} matching row(s) for “{active_device_search}”."
                        )
                    with clear_search_col:
                        st.button(
                            "Clear search",
                            key="staff_device_audit_clear_search_button",
                            use_container_width=True,
                            on_click=clear_staff_device_search,
                        )

                if displayed_device_summary.empty:
                    st.info("No staff/device records match this search.")
                else:
                    st.markdown(
                        '<div class="read-only-raw-table-marker" aria-hidden="true"></div>',
                        unsafe_allow_html=True,
                    )
                    st.dataframe(
                        displayed_device_summary,
                        use_container_width=True,
                        hide_index=True,
                        height=min(
                            560, max(180, 38 * len(displayed_device_summary) + 42)
                        ),
                    )

    staff_chart_source = filtered[
        ~filtered["staff_clean"].astype(str).isin([MISSING, REVIEW])
    ].copy()
    staff_chart = count_table(staff_chart_source, ["staff_clean"])
    staff_chart = add_top_n_control(staff_chart, "staff_clean", "staff_chart", default=15)
    staff_chart = staff_chart.sort_values("Count", ascending=False)
    st.caption(
        "Ranked by total records submitted under the current filters; gender is not used in this workload view."
    )
    bar_chart(
        staff_chart,
        "Count",
        "staff_clean",
        title="Total submissions by staff / CPV",
        horizontal=True,
        height=max(420, min(760, len(staff_chart) * 38 + 120)),
    )

elif section == "Demographics":
    topic_header("Demographics")
    demo_source = repair_first_visit_columns(filtered)
    fvr = demo_source[demo_source["first_visit_clean"].astype(str).isin(["Yes", "No"])].copy()
    if not fvr.empty:
        fvr["visit_type"] = fvr["first_visit_clean"].astype(str).map({"Yes": "First visit", "No": "Repeat visit"})
    else:
        candidate_cols = [c for c in demo_source.columns if "first" in norm_text(c) and "visit" in norm_text(c)]
        with st.expander("First-visit data diagnostic", expanded=True):
            st.warning("No Yes/No values were detected for first-visit analysis after applying the current filters.")
            st.caption("Candidate first-visit columns detected: " + (", ".join(map(str, candidate_cols)) if candidate_cols else "None"))
            if candidate_cols:
                diag_cols = ["record_id"] + candidate_cols[:5]
                st.dataframe(demo_source[diag_cols].head(20), use_container_width=True, hide_index=True)

    c1, c2 = st.columns([1, 1])
    with c1:
        visit_split = count_table(fvr, ["visit_type"]) if "visit_type" in fvr.columns else pd.DataFrame(columns=["visit_type", "Count"])
        pie_chart(visit_split, "visit_type", "Count", "First vs repeat visit split")
    with c2:
        pie_chart(count_table(filtered, ["gender_clean"]), "gender_clean", "Count", "Overall gender split")

    st.divider()
    topic_header("First Visit and Repeat Visit Summary")
    st.caption("This table distinguishes children visiting the CFS for the first time from repeat visitors. Missing first-visit responses are excluded from this view.")
    render_table(table_with_total(fvr, ["visit_type"], ["gender_clean"]), "First Visit and Repeat Visit by Gender", "first_repeat_gender")

    st.divider()
    topic_header("First Visit and Repeat Visit by CFS / Site")
    render_table(table_with_total(fvr, ["cfs_clean"], ["visit_type", "gender_clean"]), "First Visit and Repeat Visit by CFS Site", "first_repeat_site")
    fv_chart = count_table(fvr, ["cfs_clean", "visit_type"])
    fv_chart = add_top_n_control(fv_chart, "cfs_clean", "first_repeat_site_chart", default=15)
    bar_chart(fv_chart, "Count", "cfs_clean", "visit_type", "First and repeat visits by CFS / site", horizontal=True, height=620)

    st.divider()
    topic_header("Age Group Breakdown by Gender")
    st.caption(
        "Uses the same valid First Visit and Repeat Visit records as the CFS / Site "
        "table above, with age group replacing CFS / site as the row dimension."
    )
    render_table(
        table_with_total(fvr, ["age_group"], ["visit_type", "gender_clean"]),
        "First Visit and Repeat Visit by Age Group and Gender",
        "age_gender",
    )
    achart = count_table(fvr, ["age_group", "visit_type"], order_col="age_group")
    bar_chart(
        achart,
        "age_group",
        "Count",
        "visit_type",
        "First and repeat visits by age group",
        category_orders={
            "age_group": AGE_GROUP_ORDER,
            "visit_type": ["First visit", "Repeat visit"],
        },
    )

    st.divider()
    topic_header(
        "Disability Prevalence by Age Group for First Visit and Repeat Visit by CFS / Site"
    )
    st.caption(
        "Uses the same valid First Visit and Repeat Visit records as the CFS / Site "
        "analysis, then retains only children recorded as living with disability."
    )
    disability_fvr_age = fvr[
        fvr["disability_status_clean"].astype(str).eq("Yes")
    ].copy()
    if disability_fvr_age.empty:
        st.info(
            "No children with disability and a valid First/Repeat Visit response "
            "match the current filters."
        )
    else:
        render_table(
            table_with_total(
                disability_fvr_age,
                ["age_group"],
                ["visit_type", "gender_clean"],
            ),
            "Disability: First and Repeat Visits by Age Group and Gender",
            "disability_first_repeat_age_gender",
        )

elif section == "Games & Activities":
    topic_header("Games / Activities Engagement")
    render_table(table_with_total(game_context, ["game_clean"], ["gender_clean"]), "Games Activities by Gender", "games")
    gchart = count_table(game_context, ["game_clean", "gender_clean"])
    gchart = add_top_n_control(gchart, "game_clean", "games_chart", default=15)
    bar_chart(gchart, "Count", "game_clean", "gender_clean", "Games / activities by gender", horizontal=True, height=680)

    st.divider()
    topic_header("Take 5 Activities for Participants with Disabilities")
    st.caption(
        "Uses the same activity mentions as the Games / Activities Engagement "
        "table, retaining the harmonized Take 5 activity and only participants "
        "recorded as living with disability. The separate integration Yes/No "
        "field is not used for this table."
    )
    disability_participant_ids = set(
        filtered.loc[
            filtered["disability_status_clean"].astype(str).eq("Yes"),
            "record_id",
        ].astype(str)
    )
    take5_disability_games = game_context[
        game_context["record_id"].astype(str).isin(disability_participant_ids)
        & game_context["game_clean"].astype(str).eq("Take 5")
    ].copy()
    if take5_disability_games.empty:
        st.info(
            "No harmonized Take 5 activity mentions for participants with "
            "disabilities match the current filters."
        )
    else:
        render_table(
            table_with_total(
                take5_disability_games,
                ["game_clean"],
                ["gender_clean"],
            ),
            "Take 5 Activities for Participants with Disabilities by Gender",
            "take5_disability_games",
        )

    st.divider()
    topic_header("Take 5 Integration into Play Sessions")
    st.caption("This uses the new survey field: 'Was Take 5 activities integrated into play sessions?'")
    take5_scope = filtered[filtered["take5_integrated_clean"].astype(str).isin(["Yes", "No"])].copy()
    render_table(
        table_with_total(take5_scope, ["take5_integrated_clean"], ["gender_clean"]),
        "Take 5 Integration by Gender",
        "take5_integration_gender",
    )
    take5_chart = count_table(take5_scope, ["take5_integrated_clean", "gender_clean"])
    bar_chart(
        take5_chart,
        "Count",
        "take5_integrated_clean",
        "gender_clean",
        "Take 5 integration into play sessions by gender",
        horizontal=True,
        height=360,
        category_orders={"take5_integrated_clean": YES_NO_ORDER, "gender_clean": GENDER_ORDER},
    )

    st.divider()
    topic_header("Multiple Games / Activities per Child")
    render_multi_response(game_context, "game_clean", "Activity", "activity", "activities", "game")

elif section == "Protection & Support":
    topic_header("Disability Prevalence")
    render_table(table_with_total(filtered, ["disability_status_clean"], ["gender_clean"]), "Disability Prevalence", "disability")
    dchart = count_table(filtered, ["disability_status_clean", "gender_clean"])
    bar_chart(dchart, "Count", "disability_status_clean", "gender_clean", "Disability prevalence by gender", horizontal=True, height=360)

    st.divider()
    topic_header("Disability Prevalence by Age Group")
    st.caption(
        "Includes only children recorded as living with disability. Children "
        "recorded as No or with a missing disability response are excluded."
    )
    disability_age = filtered[
        filtered["disability_status_clean"].astype(str).eq("Yes")
    ].copy()
    if disability_age.empty:
        st.info("No children with disability match the current filters.")
    else:
        render_table(
            table_with_total(disability_age, ["age_group"], ["gender_clean"]),
            "Disability Prevalence by Age Group and Gender",
            "disability_age_gender",
        )

    st.divider()
    topic_header("Type of Disability")
    st.caption("This view is limited to children recorded as living with a disability. Missing disability-type entries are excluded from the analytical table and chart, but remain visible through Data Quality completeness checks.")
    disability_yes = filtered[filtered["disability_status_clean"].astype(str).eq("Yes")].copy()
    disability_type_data = disability_yes[
        disability_yes["disability_type_display"].notna()
        & disability_yes["disability_type_display"].astype(str).str.strip().ne("")
        & ~disability_yes["disability_type_display"].astype(str).isin([MISSING, REVIEW])
    ].copy()
    render_table(
        table_with_total(disability_type_data, ["disability_type_display"], ["gender_clean"]),
        "Type of Disability by Gender",
        "disability_type_gender",
    )
    disability_type_chart = count_table(disability_type_data, ["disability_type_display", "gender_clean"])
    disability_type_chart = add_top_n_control(disability_type_chart, "disability_type_display", "disability_type_chart", default=10)
    bar_chart(
        disability_type_chart,
        "Count",
        "disability_type_display",
        "gender_clean",
        "Type of disability by gender",
        horizontal=True,
        height=500,
    )

    st.divider()
    topic_header("Nature of Issues Reported")
    render_table(table_with_total(issue_context, ["issue_clean"], ["gender_clean"]), "Issues Reported by Gender", "issues")
    ichart = count_table(issue_context, ["issue_clean", "gender_clean"])
    ichart = add_top_n_control(ichart, "issue_clean", "issues_chart", default=15)
    bar_chart(ichart, "Count", "issue_clean", "gender_clean", "Issues reported by gender", horizontal=True, height=720)

    st.divider()
    topic_header("Multiple Issues per Child / Record")
    render_multi_response(issue_context, "issue_clean", "Issue", "issue", "issues", "issue")

    st.divider()
    topic_header("Support Offered")
    st.caption("All configured Kobo choices are shown. A zero indicates that no record under the current filters was counted for that choice.")
    render_table(support_table_with_all_choices(support_context), "Support Offered by Gender", "support")
    schart = support_chart_with_all_choices(support_context)
    bar_chart(schart, "Count", "support_clean", "gender_clean", "Support offered by gender", horizontal=True, height=420)

elif section == "Referrals":
    topic_header("Referral Rate by CFS / Site")
    rrs = filtered.groupby("cfs_clean", observed=False).agg(Total_Records=("record_id", "count"), Referrals_Yes=("referral_made_clean", lambda s: s.astype(str).eq("Yes").sum())).reset_index()
    if not rrs.empty:
        rrs["Referrals_No"] = rrs["Total_Records"] - rrs["Referrals_Yes"]
        rrs["Referral Rate %"] = (rrs["Referrals_Yes"] / rrs["Total_Records"] * 100).round(1)
        rrs = rrs.sort_values("Referral Rate %", ascending=True)
    bar_chart(rrs.rename(columns={"Referral Rate %": "Count"}), "Count", "cfs_clean", title="Referral Rate (%) by CFS / Site", horizontal=True, height=max(360, len(rrs) * 34 + 100))
    render_table(rrs.rename(columns={"cfs_clean": "CFS / Site", "Total_Records": "Total Records", "Referrals_Yes": "Referrals Yes", "Referrals_No": "Referrals No"}), "Referral Rate by CFS Site", "referral_rate", precision=1)

    st.divider()
    topic_header("Referral Destination")
    referrals = filtered[filtered["referral_made_clean"].astype(str).eq("Yes")].copy()
    render_table(table_with_total(referrals, ["referral_destination_grouped"], ["gender_clean"]), "Referral Destination by Gender", "ref_dest")
    rdchart = count_table(referrals, ["referral_destination_grouped", "gender_clean"])
    bar_chart(rdchart, "Count", "referral_destination_grouped", "gender_clean", "Referral destination by gender", horizontal=True, height=420)

    st.divider()
    topic_header("External Referral Agencies")
    st.caption(
        "Every referral sent to an external agency, so the Grand Total matches 'External referrals' in the "
        f"table above. '{AGENCY_NOT_RECORDED}' covers external referrals with no usable agency name."
    )
    ext = external_agency_referrals(referrals)
    render_table(table_with_total(ext, ["external_referral_agency_clean"], ["gender_clean"]), "External Referral Agencies by Gender", "ext_agencies")

elif section == "Data Quality":
    topic_header("Data Quality & Harmonisation Review")
    st.info("Records where consent was 'No' are excluded because they typically contain skipped form fields.")
    with st.expander("Retained submission conflicts", expanded=False):
        st.caption("Eligible conflicting/revision rows across the full snapshot. All versions are retained; review original source records before resolving them.")
        conflict_columns = [c for c in ("record_id", "data_source", "source_membership", "date", "staff_clean",
                                       "cfs_clean", "gender_clean", "age_group", "submission_conflict") if c in df]
        conflicts = df.loc[df["submission_conflict"].fillna(False).astype(bool), conflict_columns]
        st.caption(f"{len(conflicts):,} retained eligible rows need source reconciliation.")
        st.dataframe(conflicts, hide_index=True, width="stretch")

    st.markdown("#### Written-in Disability Answers")
    st.caption(
        "Answers typed under 'Other' are grouped onto the form's categories by keyword "
        "(for example 'Mentally torture' → Neurological impairments, 'Eyes problem' → Visual Impairment). "
        f"Answers that match no category are counted as '{DISABILITY_REVIEW}' and listed first."
    )
    render_table(disability_written_answers(filtered), "Written-in Disability Answers", "disability_written")

    st.markdown("#### Written-in Referral Agencies")
    st.caption(
        "Agency names typed by staff are grouped under one name per partner (for example 'Dras', 'DrA' and "
        "'Dr's' → DRS). Answers naming several partners become one combination, such as 'DRS + UNHCR'. "
        f"Answers that name no known partner count as '{AGENCY_REVIEW}' and are listed first, followed by "
        "answers with words that matched no partner."
    )
    agency_source = filtered[filtered["referral_made_clean"].astype(str).eq("Yes")] if "referral_made_clean" in filtered else filtered
    render_table(agency_written_answers(agency_source), "Written-in Referral Agencies", "agency_written")

    st.markdown("#### Analysis Schema Readiness")
    st.caption("This checks whether the transformed analysis-column structure required by the dashboard is present after raw-to-analysis column harmonisation.")
    readiness = (
        cached_schema_readiness(source_fingerprint, raw_count, len(df), tuple(map(str, df.columns)), df)
        if source_fingerprint else schema_readiness_table(df)
    )
    render_table(readiness, "Analysis Schema Readiness", "schema_readiness")
    schema_extras = list(df.attrs.get("unmapped_source_columns", []))
    st.caption(f"Schema contract: {SCHEMA_CONTRACT_VERSION}")
    if schema_extras:
        st.info(
            f"Kobo contains {len(schema_extras):,} additional/unmapped field(s). They are isolated from existing analytics, "
            "so they cannot shift contracted dashboard fields. Review and map them only when they should become analytical fields."
        )
        render_table(
            pd.DataFrame({"Additional / unmapped Kobo field": schema_extras}).set_index("Additional / unmapped Kobo field"),
            "Kobo Schema Additions",
            "kobo_schema_additions",
        )
    else:
        st.success("No unmapped Kobo fields were detected against the current schema contract.")

    st.markdown("#### Staff Name Harmonisation Audit")
    st.caption(
        "This reconciles each staff name submitted through Kobo with the canonical staff / CPV name used throughout the dashboard."
    )
    if {"staff_filling_form", "staff_clean"}.issubset(filtered.columns):
        staff_audit_source = filtered[["staff_filling_form", "staff_clean"]].copy()
        staff_audit_source["Kobo raw staff name"] = (
            staff_audit_source["staff_filling_form"].fillna("<blank>").astype(str)
        )
        staff_audit_source["Dashboard staff / CPV"] = staff_audit_source["staff_clean"].astype(str)
        staff_audit = (
            staff_audit_source.groupby(
                ["Kobo raw staff name", "Dashboard staff / CPV"], observed=True
            )
            .size()
            .reset_index(name="Records")
            .sort_values(["Dashboard staff / CPV", "Records"], ascending=[True, False])
        )
        render_table(
            staff_audit.set_index(["Kobo raw staff name", "Dashboard staff / CPV"]),
            "Raw Kobo Staff Names → Harmonised Staff / CPV Names",
            "staff_name_harmonisation_audit",
        )

    st.markdown("#### Gender Classification Audit")
    st.caption("This reconciles the exact Kobo response/code with the category used in every dashboard table and chart.")
    if "child_gender" in filtered.columns:
        gender_audit_source = filtered[["child_gender", "gender_clean"]].copy()
        gender_audit_source["Kobo raw response"] = gender_audit_source["child_gender"].fillna("<blank>").astype(str)
        gender_audit_source["Dashboard category"] = gender_audit_source["gender_clean"].astype(str)
        gender_audit = (
            gender_audit_source.groupby(["Kobo raw response", "Dashboard category"], observed=True)
            .size()
            .reset_index(name="Records")
            .sort_values("Records", ascending=False)
        )
        render_table(
            gender_audit.set_index(["Kobo raw response", "Dashboard category"]),
            "Raw Kobo Gender Responses → Dashboard Categories",
            "gender_classification_audit",
        )
        unresolved_gender = gender_audit[gender_audit["Dashboard category"].eq(MISSING)]
        if not unresolved_gender.empty:
            st.warning(
                f"{int(unresolved_gender['Records'].sum()):,} gender responses remain unmapped. "
                "Use the raw values in this table to extend clean_gender() without guessing."
            )

    st.markdown("#### Support Classification Audit")
    st.caption("This reconciles Kobo's raw Support offered response/code with the support categories used in tables and charts.")
    if "support_offered_text" in filtered.columns:
        support_audit_source = filtered[["support_offered_text", "support_combined"]].copy()
        support_audit_source["Kobo raw support response"] = support_audit_source["support_offered_text"].fillna("<blank>").astype(str)
        support_audit_source["Dashboard support categories"] = support_audit_source["support_combined"].fillna(MISSING).astype(str)
        support_audit = (
            support_audit_source.groupby(["Kobo raw support response", "Dashboard support categories"], observed=True)
            .size()
            .reset_index(name="Records")
            .sort_values("Records", ascending=False)
        )
        render_table(
            support_audit.set_index(["Kobo raw support response", "Dashboard support categories"]),
            "Raw Kobo Support Responses → Dashboard Categories",
            "support_classification_audit",
        )
        suspected_pfa = support_audit[
            support_audit["Kobo raw support response"].map(norm_text).str.contains(r"\bpfa\b|first aid", regex=True)
        ]
        unresolved_pfa = suspected_pfa[
            ~suspected_pfa["Dashboard support categories"].str.contains("Psychological First Aid", case=False, na=False)
        ]
        if not unresolved_pfa.empty:
            st.error(
                f"{int(unresolved_pfa['Records'].sum()):,} response(s) appear to contain PFA/First Aid but are not classified as Psychological First Aid."
            )

    # Its own topic, so the completeness chart and table share one switch
    # without hiding the audit tables above.
    topic_header("Field Completeness")
    q1, q2, q3, q4 = st.columns(4)
    with q1:
        metric_card("Missing location", f"{filtered['location_clean'].astype(str).eq(MISSING).sum():,}", tone="danger")
    with q2:
        metric_card("Missing CFS / site", f"{filtered['cfs_clean'].astype(str).eq(MISSING).sum():,}", tone="danger")
    with q3:
        metric_card("Missing age", f"{filtered['age_clean'].isna().sum():,}", tone="warning")
    with q4:
        metric_card("Raw records loaded", f"{raw_count:,}", tone="primary")

    fields = [
        ("Child name", "child_name"),
        ("Gender", "gender_clean"),
        ("Age", "age_clean"),
        ("Disability status", "disability_status_clean"),
        ("First visit", "first_visit_clean"),
        ("Referral made", "referral_made_clean"),
        ("Settlement / camp", "settlement_clean"),
        ("Location", "location_clean"),
        ("CFS / site", "cfs_clean"),
        ("Games played", "games_played_clean"),
        ("Take 5 integrated", "take5_integrated_clean"),
        ("Staff", "staff_clean"),
    ]
    rows = []
    total = len(filtered)
    for label, col in fields:
        filled = int((filtered[col].notna() & filtered[col].astype(str).ne("") & filtered[col].astype(str).ne(MISSING)).sum()) if col in filtered.columns else 0
        rows.append({"Field": label, "Records Filled": filled, "Total Records": total, "Completeness %": round(filled / total * 100, 1) if total else 0})
    completeness = pd.DataFrame(rows).sort_values("Completeness %")
    fig = px.bar(completeness, x="Completeness %", y="Field", orientation="h", title="Field Completeness (%)", text="Completeness %", color="Completeness %", color_continuous_scale=[(0, "#dc2626"), (0.6, "#f59e0b"), (0.8, "#16a34a"), (1, "#15803d")], range_color=[0, 100])
    fig.update_traces(texttemplate="%{text:.1f}%", textposition="outside", cliponaxis=False)
    fig.update_layout(height=max(360, len(completeness) * 38 + 90), margin=dict(l=12, r=24, t=58, b=18), plot_bgcolor="rgba(0,0,0,0)", paper_bgcolor="rgba(0,0,0,0)", coloraxis_showscale=False, title_font=dict(size=18), font=dict(size=13))
    fig.update_xaxes(range=[0, 105], showgrid=True, gridcolor=CHART_GRID, zeroline=False)
    fig.update_yaxes(showgrid=False, zeroline=False)
    show_chart(fig)
    render_table(completeness.set_index("Field"), "Field Completeness Summary", "completeness", precision=1)

elif section == "Raw Data":
    topic_header("Filtered Raw Data")
    display_cols = [
        "record_id", "data_source", "source_membership", "submission_conflict", "identity_unresolved", "date", "settlement_clean", "location_clean", "cfs_clean", "staff_clean", "gender_clean", "age_clean", "age_group", "disability_status_clean", "first_visit_source_raw", "first_visit_clean", "referral_made_clean", "issues_combined", "support_combined", "games_played_clean", "take5_integrated_clean",
    ]
    display_cols = [c for c in display_cols if c in filtered.columns]
    st.caption(
        "Read-only inspection view. Names, telephone numbers, individual identifiers, "
        "device/user identifiers, GPS data, notes, and UUID fields are excluded. "
        "CSV export is disabled for this table."
    )
    with st.container():
        st.markdown(
            '<div class="read-only-raw-table-marker" aria-hidden="true"></div>',
            unsafe_allow_html=True,
        )
        st.dataframe(
            filtered[display_cols],
            use_container_width=True,
            hide_index=True,
            height=560,
        )


    from protected_records import render_protected_records
    render_protected_records(filtered, setting)


# Footer
finish_topic()
render_app_footer()
