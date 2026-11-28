# config.py

# ==========================================
# 1. WEEKLY REPORT (OSS) SETTINGS & METRIC NAMES
# ==========================================
WEEKLY_CONFIG = {
    "sheet_name": "2G-3G Data",
    "date_col": ["DATE_ID", "Date", "Timestamp"],
    "network_col": ["Network", "Tech", "Technology"],
    "networks": ["2G", "3G"],

    # Custom Metric Display Names / Chart Titles
    "metric_titles": {
        "Avail_Active": "Average Availability",
        "CFR": "CFR%",
        "CDR_CELL": "CDR%",
        "Calls": "Total Calls",
        "DATA_MB": "Data Volume (MB)",
        "SPEECH_TRAFFIC": "Speech Traffic"
    },

    # Mapping: Placeholder Tag -> (Column Alias Key, Aggregation, Is_Percentage, Network_Filter)
    "charts": {
        "{{CHART_2G_AVAIL}}":         ("Avail_Active",   "mean", False, "2G"),
        "{{CHART_2G_CFR}}":           ("CFR",            "mean", True,  "2G"),
        "{{CHART_2G_CDR}}":           ("CDR_CELL",       "mean", True,  "2G"),
        "{{CHART_2G_CALLS}}":         ("Calls",          "sum",  False, "2G"),
        "{{CHART_2G_DATAMB}}":        ("DATA_MB",        "sum",  False, "2G"),
        "{{CHART_2G_SPEECHTRAFFIC}}": ("SPEECH_TRAFFIC", "sum",  False, "2G"),

        "{{CHART_3G_AVAIL}}":         ("Avail_Active",   "mean", False, "3G"),
        "{{CHART_3G_CFR}}":           ("CFR",            "mean", True,  "3G"),
        "{{CHART_3G_CDR}}":           ("CDR_CELL",       "mean", True,  "3G"),
        "{{CHART_3G_CALLS}}":         ("Calls",          "sum",  False, "3G"),
        "{{CHART_3G_DATAMB}}":        ("DATA_MB",        "sum",  False, "3G"),
        "{{CHART_3G_SPEECHTRAFFIC}}": ("SPEECH_TRAFFIC", "sum",  False, "3G"),
    },

    # Optional alias lists for Weekly OSS columns
    "column_aliases": {
        "Avail_Active":   ["Avail_Active", "Availability"],
        "CFR":            ["CFR", "CFR%"],
        "CDR_CELL":       ["CDR_CELL", "CDR%"],
        "Calls":          ["Calls", "Total Calls"],
        "DATA_MB":        ["DATA_MB", "Data Volume"],
        "SPEECH_TRAFFIC": ["SPEECH_TRAFFIC", "Speech Traffic"]
    }
}

# ==========================================
# 2. CHART VISUAL STYLING
# ==========================================
CHART_STYLE = {
    "fig_width": 8.5,
    "fig_height": 4.4,                # <-- Reduced height from 4.5 to 4.0 (~10% shorter)
    "dpi": 300,
    "line_color": "#0F5C7E",          # Deep teal line
    "line_width": 2.8,
    "title_color": "#FF0000",         # Red chart title
    "title_size": 14,
    "border_color": "#BFBFBF",        # Grey outer border around chart
    "border_width": 1.5,
    "border_pad_inches": 0.25,
    "x_tick_interval": 1,             # 1 = Show every weekly date point
    "x_label_rotation": 45,           # Tilted date labels
    "y_axis_bins": 12,                # Denser Y-axis ticks & gridlines
    "word_image_width_inches": 6.1
}

# ==========================================
# 3. COLUMN MATCHING RULES
# ==========================================
COLUMN_MATCHING = {
    "enable_fuzzy": True,
    "similarity_cutoff": 0.65,
    "warn_on_fallback": True,
    "prompt_on_missing": True         # Opens interactive column-picker dialog if all tiers fail
}

# ==========================================
# 4. DRIVE TEST (DT) REPORT SETTINGS & PLACEHOLDERS
# ==========================================
DT_CONFIG = {
    "sheets": {
        "cdr_cbr":    "CDR & CBR",
        "rx_2g":      "2G Idle - received level",
        "rx_3g":      "3G Idle- received level",
        "polqa":      "Polqa",
        "data_exp":   "Data Export",
        "setup_time": "session setup time "
    },
    # Each key can be a single string OR a list of known column aliases
    "columns": {
        "attempt":     ["Call Attempt", "Call Attempt CSFB"],
        "setup":       ["Call Setup"],
        "established": ["Call Established"],
        "end":         ["Call End"],
        "rx_2g_val":   ["RxLevSub (dBm) - .Server", "RxLevSub"],
        "rx_3g_val":   ["Categorized RSCP:A1", "RSCP"],
        "polqa_val":   ["POLQA SWB Score DL", "POLQA"],
        "setup_val":   ["session setup time ", "Setup_Time_sec"],
        "http_start":  ["HTTP Start"],
        "http_end":    ["HTTP End"],
        "post_start":  ["HTTP Post Start"],
        "post_end":    ["HTTP Post End"]
    },
    "thresholds": {
        "rx_min_dbm": -90.0,
        "polqa_min_mos": 2.8
    },
    "placeholders": {
        "{{DT_ATTEMPTS}}": "attempts",
        "{{DT_BLOCKS}}": "blocks",
        "{{DT_BLOCKS_%}}": "blocks_pct",
        "{{DT_DROPS}}": "drops",
        "{{DT_DROPS_%}}": "drops_pct",
        "{{DT_SIGNAL_AVG_2G}}": "avg_2g",
        "{{DT_TOTAL_SAMPLES_2G}}": "total_2g",
        "{{DT_BAD_SAMPLES_2G}}": "bad_2g",
        "{{DT_GOOD_SAMPLES_2G}}": "good_2g",
        "{{DT_SIGNAL_AVG_3G}}": "avg_3g",
        "{{DT_TOTAL_SAMPLES_3G}}": "total_3g",
        "{{DT_BAD_SAMPLES_3G}}": "bad_3g",
        "{{DT_GOOD_SAMPLES_3G}}": "good_3g",
        "{{DT_SESSION_BLOCK_%}}": "session_block_pct",
        "{{DT_SESSION_SETUP_TIME_AVG}}": "avg_setup",
        "{{DT_VOICE_SAMPLES_BELOW_2.8_%}}": "bad_polqa_pct"
    }
}

# ==========================================
# 5. PREVIOUS YEAR REPORT (auto-detected next to the Weekly OSS file)
# ==========================================
PREVIOUS_REPORT = {
    "enabled": True,
    # File name must contain this (Arabic-normalized + fuzzy matched)
    "name_keyword": "مؤشرات الجودة",
    "name_fuzzy_cutoff": 0.8,
    # Everything after this phrase is deleted, then the filled template is inserted right after it
    "anchor_phrase": "short and long calls measurements that are intended to assess Call Drop Rate and Call Block Rate.",
    # Year ordinals in file names, in order. The output name bumps to the next one.
    "ordinals": [
        "الأولى", "الثانية", "الثالثة", "الرابعة", "الخامسة",
        "السادسة", "السابعة", "الثامنة", "التاسعة", "العاشرة"
    ]
}

# ==========================================
# 6. GOOGLE EARTH EXPORT (2G Drive Test points -> .txt + EDITED .kmz + screenshot)
# ==========================================
GOOGLE_EARTH = {
    # Columns read from the DT '2G Idle - received level' sheet (RxLev uses DT_CONFIG "rx_2g_val" aliases)
    "columns": {
        "gps_time": ["Time"],
        "gps_date": ["Date"],
        "gps_lat":  ["Latitude", "Lat"],
        "gps_lon":  ["Longitude", "Lon", "Long"]
    },
    # Icon of the drive-test points (no color = Google Earth's default white)
    "icon_href": "http://maps.google.com/mapfiles/kml/shapes/placemark_circle.png",
    "icon_scale": 1.0,
    "kmz_edited_suffix": " - EDITED",
    "exe_paths": [
        r"C:\Program Files\Google\Google Earth Pro\client\googleearth.exe",
        r"C:\Program Files (x86)\Google\Google Earth Pro\client\googleearth.exe"
    ]
}

# ==========================================
# 7. OUTLOOK REPLY-ALL (attach the deliverables to the request email)
# ==========================================
OUTLOOK = {
    # Inbox -> KPIs (add more names for deeper sub-folders, e.g. ["KPIs", "2026"])
    "inbox_subfolder": ["KPIs"],
    # Subject vs job-folder name (Arabic-normalized, RE:/FW: removed). The year ordinal must also match.
    "subject_fuzzy_cutoff": 0.85,
    # Optional: only consider emails whose sender name/address contains this text ("" = anyone)
    "sender_filter": "Amr",
    "max_emails_scanned": 500,
    # Reply-All: To / CC / BCC addresses outside these domains are ALWAYS removed (e.g. the contractor's people)
    "allowed_reply_domains": ["tra.gov.eg"],
    # Second deliverable .docx: its name must contain this word (plus _EDITED)
    "final_report_keyword": "نهائى",
    # The email (or quoted reply) that delivered a year's KPIs: its 'Sent' date fills the two request dates of
    # the final report (FINAL_REPORT highlight_phrases). Not found -> the dates stay highlighted.
    "kpi_delivery": {
        # Example phrases (the year can be any: 2nd / 3rd / second / year 2 ...), fuzzy compared
        "phrases": [
            "Kindly find the attached DT & KPIs for the 2nd year of opex.",
            "Kindly find the attached KPIs & DT for the 3rd year of Opex"
        ],
        "phrase_fuzzy_cutoff": 0.8,
        # Any other line counts too if it has one of each list below AND exactly one year (2nd year, السنة الثانية ...)
        "attach_words": ["attached", "attachment", "enclosed", "مرفق", "مرفقة", "مرفقا"],
        "data_words": ["kpi", "kpis", "dt", "drive test", "مؤشرات", "قياسات"]
    },
    # Text placed above the quoted email. Placeholders: {folder_name}, {subject}
    "reply_body": "Dear all,\n\nPlease find attached the KPI report for {folder_name}.\n\nBest regards,"
}

# ==========================================
# 8. FINAL COMMITTEE REPORT (تقرير نهائى) - auto-detected next to the Weekly OSS file
# ==========================================
FINAL_REPORT = {
    "enabled": True,
    # File name must contain one of these (Arabic-normalized) AND a year ordinal (السنة الثانية ...)
    "name_keywords": ["نهائى", "نهائي", "النهائى", "النهائي"],
    # ...and its text must contain this phrase
    "content_phrase": "لجنة استلام الشركات",
    # Period phrases '<start> D/M/Y <joiner> D/M/Y' -> both years shifted by year_shift
    "period_start": "في الفترة من",
    "period_joiners": ["حتى", "الي", "إلى"],
    "year_shift": 1,
    # The (shifted) period must match the Weekly OSS file's first/last date: warn when either end is this many days off
    "period_max_gap_days": 7,
    # The date right after this phrase is set to TODAY on every generation (warning if the phrase is missing)
    "report_date_phrase": "قامت اللجنة بإعداد هذا التقرير بتاريخ",
    # The date right after each of these phrases is highlighted (to be changed later by someone else)
    "highlight_phrases": ["طلب اللجنة بتاريخ", "الواردة من الشركة بتاريخ"],
    "highlight_color": "yellow"
}

# ==========================================
# 9. OUTPUT FOLDER - every generated file is saved in this sub-folder of the job folder
# ==========================================
OUTPUT = {
    "subfolder": "Edited",
    # When the generated report's name has a year ordinal, the folder is named after it, e.g. 'Edited - السنة الثالثة'
    # A report whose name / text / folder years disagree is moved to the plain 'subfolder' instead.
    "ordinal_folder_format": "{subfolder} - السنة {ordinal}"
}

# ==========================================
# 10. DOWNLOAD NEW JOBS FROM OUTLOOK (Inbox -> OUTLOOK "inbox_subfolder")
# ==========================================
DOWNLOAD = {
    # New job folders go to <jobs_root>\<current month number>\<email subject>  (e.g. Gawda\11\...)
    "jobs_root": r"C:\Users\LENOVO\OneDrive - NTRA-EG\Gawda",
    "max_jobs_listed": 40
}
