# config.py

# ==========================================
# 0. REPORT TEMPLATES (2G-3G or 2G-4G)
# ==========================================
# Each report type has its OWN Weekly + Drive Test settings below (a sheet / column name can change for one only).
# The app picks the type from the KPI report (see "detect") or you choose it under "Output year (ordinal)".
TEMPLATES = {
    "2G-3G": {"weekly": "WEEKLY_CONFIG_2G_3G", "dt": "DT_CONFIG_2G_3G",
              "template_file": "KPIs_Template_2G-3G.docx",
              # No drive test (security reasons): Weekly data only - template without the DT tables / placeholders
              "template_file_no_dt": "KPIs_Template_2G-3G_no_kpi.docx"},
    "2G-4G": {"weekly": "WEEKLY_CONFIG_2G_4G", "dt": "DT_CONFIG_2G_4G",
              "template_file": "KPIs_Template_2G-4G.docx",
              "template_file_no_dt": "KPIs_Template_2G-4G_no_kpi.docx",
              # In the kept part of last year's KPI report every '3G' becomes '4G'
              "replace_words": {"3G": "4G"},
              # 'The area is covered by 1 site (2G)' -> '... 1 site (2G – 4G)' (number of sites kept)
              "covered_by": {"phrase": "The area is covered by", "old": "2G", "new": "(2G – 4G)"}},
}
TEMPLATE_DEFAULT = "2G-3G"
# The KPI report (not the final report) is a 2G-4G one when this word is written at least min_count times
TEMPLATE_DETECT = {"word": "4G", "min_count": 2, "template": "2G-4G"}

# No drive test for the job (Weekly data only): what is cut from last year's KPI report
NO_DRIVE_TEST = {
    # Removed with last year's calls table and the anchor sentence ('The below table summarizes ... calls ...')
    "cut_phrases": ["The results of the drive test"],
    # First heading of the KPI charts: where a report made without a drive test is cut the next year
    "kpi_heading": "Key Performance Indicators"
}

# ==========================================
# 1. WEEKLY REPORT (OSS) SETTINGS & METRIC NAMES - 2G-3G reports
# ==========================================
WEEKLY_CONFIG_2G_3G = {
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
# 1b. WEEKLY REPORT (OSS) - 2G-4G reports
# ==========================================
WEEKLY_CONFIG_2G_4G = {
    "sheet_name": "2G-3G",
    # A network that is not in the selected sheet is read from its own sheet (these names first, then any
    # sheet whose Network column has it)
    "network_sheets": {"4G": ["4G", "4G Data"]},
    "date_col": ["DATE_ID", "Date", "Timestamp"],
    "network_col": ["Network", "Tech", "Technology"],
    "networks": ["2G", "4G"],
    "metric_titles": {
        "Avail_Active": "Average Availability",
        "CFR": "CFR%",
        "CDR_CELL": "CDR%",
        "Calls": "Total Calls",
        "DATA_MB": "Data Volume (MB)",
        "SPEECH_TRAFFIC": "Speech Traffic"
    },
    "charts": {
        "{{CHART_2G_AVAIL}}":         ("Avail_Active",   "mean", False, "2G"),
        "{{CHART_2G_SPEECHTRAFFIC}}": ("SPEECH_TRAFFIC", "sum",  False, "2G"),
        "{{CHART_2G_CDR}}":           ("CDR_CELL",       "mean", True,  "2G"),
        "{{CHART_2G_CFR}}":           ("CFR",            "mean", True,  "2G"),

        "{{CHART_4G_AVAIL}}":         ("Avail_Active",   "mean", False, "4G"),
        "{{CHART_4G_DATAMB}}":        ("DATA_MB",        "sum",  False, "4G"),
        "{{CHART_4G_SPEECHTRAFFIC}}": ("SPEECH_TRAFFIC", "sum",  False, "4G"),
        "{{CHART_4G_CALLS}}":         ("Calls",          "sum",  False, "4G"),
    },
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
# 4. DRIVE TEST (DT) REPORT SETTINGS & PLACEHOLDERS - 2G-3G reports
# ==========================================
DT_CONFIG_2G_3G = {
    "sheet_labels": {
        "cdr_cbr":    "DT - CDR & CBR Sheet:",
        "rx_2g":      "DT - 2G Rx Level Sheet:",
        "rx_3g":      "DT - 3G Rx Level Sheet:",
        "data_exp":   "DT - Data Export Sheet:",
        "setup_time": "DT - Session Setup Time Sheet:",
        "polqa":      "DT - POLQA Voice Sheet:"
    },
    # Which column keys live on which sheet
    "sheet_columns": {
        "cdr_cbr":    ["attempt", "setup", "established", "end"],
        "rx_2g":      ["rx_2g_val"],
        "rx_3g":      ["rx_3g_val"],
        "data_exp":   ["http_start", "http_end", "post_start", "post_end"],
        "setup_time": ["setup_val"],
        "polqa":      ["polqa_val"],
    },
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
        "polqa_min_mos": 2.8,
        "red_flag_pct": 10.0,         # 🚩 when call drops or call failures (blocks) are above this %
        "duplicate_event_seconds": 3.0  # the same call event again sooner than this = logged twice (glitch)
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
# 4b. DRIVE TEST (DT) - 2G-4G reports
# ==========================================
DT_CONFIG_2G_4G = {
    "sheet_labels": {
        "cbr":        "DT - Calls (CBR) Sheet:",
        "rx_2g":      "DT - 2G Rx Level Sheet:",
        "setup_time": "DT - Call Setup Time Sheet:",
        "polqa":      "DT - POLQA Score Sheet:",
        "http_dl":    "DT - HTTP Download Sheet:",
        "http_ul":    "DT - HTTP Upload Sheet:"
    },
    "sheet_columns": {
        "cbr":        ["attempt", "setup", "end"],
        "rx_2g":      ["rx_2g_val"],
        "setup_time": ["setup_val"],
        "polqa":      ["polqa_val"],
        "http_dl":    ["dl_val"],
        "http_ul":    ["ul_val"],
    },
    # Sheet names are only a first guess: when the sheet does not have its column (or its dates are not the
    # drive test day), every other sheet is searched for that column.
    "sheets": {
        "cbr":        "CBR",
        "rx_2g":      "Rxlevel",
        "setup_time": "PolQa Auto Call Setup time",
        "polqa":      "POLQA Score",
        "http_dl":    "HTTP_DL",
        "http_ul":    "HTTP_UL"
    },
    "columns": {
        "attempt":   ["Call Attempt"],
        "setup":     ["Call Setup"],
        "end":       ["Call End"],
        # Optional: a column of drop events, when the file has one (else drops come from the event order)
        "drop":      ["Call Drop", "Call Dropped", "Dropped Call"],
        "rx_2g_val": ["RxLevSub (dBm) - .Server", "RxLevSub (dBm)", "RxLevSub"],
        "polqa_val": ["POLQA SWB Score DL", "POLQA"],
        "setup_val": ["Call_Setup_Time_sec", "Call Setup Time"],
        "dl_val":    ["HTTP_Download_Average_Throughput", "HTTP Download Throughput"],
        "ul_val":    ["HTTP_Upload_Average_Throughput", "HTTP Upload Throughput"]
    },
    "thresholds": {
        "red_flag_pct": 10.0,         # 🚩 when call drops or call failures (blocks) are above this %
        "rx_min_dbm": -90.0,          # samples below this are 'bad'
        "polqa_min_mos": 1.6,         # % of samples below this
        "setup_max_sec": 15.0,        # % of call setups longer than this
        "same_call_seconds": 1.0,     # setup time rows this close together are the same call (you are told)
        "min_call_seconds": 5.0,      # 🚩 ANOMALY: a 'drop' whose next attempt comes sooner than this after the setup
        "duplicate_event_seconds": 3.0,  # the same call event again sooner than this = logged twice (glitch)
        "percentile": 10,             # HTTP DL / UL 10th percentile throughput
        # 'inclusive' = Excel PERCENTILE / PERCENTILE.INC, 'exclusive' = PERCENTILE.EXC
        "percentile_method": "inclusive",
        "kbps_per_mbps": 1024         # throughput columns are in kbps
    },
    # The template's results table: a 🚩 RED FLAG for every requirement that is not met
    "rfp_checks": [
        {"label": "1. Average 2G signal strength not less than -90 dBm", "value": "avg_2g", "op": ">=", "limit": -90.0, "unit": " dBm"},
        {"label": "2. Call Setup Access rate not less than 98%", "value": "setup_success_pct", "op": ">=", "limit": 98.0, "unit": "%"},
        {"label": "3. Call drop rate not greater than 2%", "value": "drops_pct", "op": "<=", "limit": 2.0, "unit": "%"},
        {"label": "4. Voice samples below 1.6 MOS not greater than 3%", "value": "bad_polqa_pct", "op": "<=", "limit": 3.0, "unit": "%"},
        {"label": "5. Calls with setup time over 15 s less than 2%", "value": "slow_setup_pct", "op": "<", "limit": 2.0, "unit": "%"},
        {"label": "6. HTTP DL 10th percentile throughput not less than 7 Mbps", "value": "dl_p10", "op": ">=", "limit": 7.0, "unit": " Mbps"},
        {"label": "7. HTTP UL 10th percentile throughput not less than 2 Mbps", "value": "ul_p10", "op": ">=", "limit": 2.0, "unit": " Mbps"},
    ],
    "placeholders": {
        "{{DT_ATTEMPTS}}": "attempts",
        "{{DT_BLOCKS}}": "blocks",
        "{{DT_DROPS}}": "drops",
        "{{DT_AUTOCALLS_%}}": "setup_success_pct",
        "{{DT_DROPS_%}}": "drops_pct",
        "{{DT_SIGNAL_AVG_2G}}": "avg_2g",
        "{{DT_TOTAL_SAMPLES_2G}}": "total_2g",
        "{{DT_BAD_SAMPLES_2G}}": "bad_2g",
        "{{DT_GOOD_SAMPLES_2G}}": "good_2g",
        "{{DT_VOICE_SAMPLES_BELOW_1.6_%}}": "bad_polqa_pct",
        "{{DT_SETUP_TIME_ABOVE_2_%}}": "slow_setup_pct",
        "{{DT_DL_10TH_PERCENTILE}}": "dl_p10",
        "{{DT_UL_10TH_PERCENTILE}}": "ul_p10"
    }
}

# The ACTIVE report type's settings (the app switches these between the sections above)
WEEKLY_CONFIG = WEEKLY_CONFIG_2G_3G
DT_CONFIG = DT_CONFIG_2G_3G

# ==========================================
# 5. PREVIOUS YEAR REPORT (auto-detected next to the Weekly OSS file)
# ==========================================
PREVIOUS_REPORT = {
    "enabled": True,
    # File name must contain this (Arabic-normalized + fuzzy matched)
    "name_keyword": "مؤشرات الجودة",
    "name_fuzzy_cutoff": 0.8,
    # Everything after this phrase is deleted, then the filled template is inserted right after it.
    # It may go on with ', 2G & 4G short & long calls.' (anchor_tail; a 3G there becomes 4G in 2G-4G reports)
    "anchor_phrase": "short and long calls measurements that are intended to assess Call Drop Rate and Call Block Rate.",
    "anchor_tail": "2G & 4G short & long calls",
    # A table with one of these words right BEFORE the phrase (only empty lines between) is last year's
    # results table too (first-year reports): it is deleted as well
    "remove_tables_before_anchor": ["Call Attempts"],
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
    # Step 4 'Custom Map' window: color ranges offered for a metric. A preset is picked when the metric column
    # name contains one of its keywords. Ranges: [from (>=), to (<), color] - None = open end.
    # The ranges you last used for a metric are remembered (user_settings.json) and win over these.
    "custom_map_presets": [
        {"name": "Signal level (dBm)", "keywords": ["rxlev", "rscp", "rsrp", "dbm"],
         "ranges": [[-75, None, "#00B050"], [-85, -75, "#92D050"], [-90, -85, "#FFFF00"],
                    [-100, -90, "#FFC000"], [None, -100, "#FF0000"]]},
        {"name": "Call setup time (sec)", "keywords": ["setup"],
         "ranges": [[None, 5, "#00B050"], [5, 10, "#FFFF00"], [10, 15, "#FFC000"], [15, None, "#FF0000"]]},
        {"name": "POLQA (MOS)", "keywords": ["polqa", "mos"],
         "ranges": [[3.5, None, "#00B050"], [2.8, 3.5, "#FFFF00"], [1.6, 2.8, "#FFC000"], [None, 1.6, "#FF0000"]]},
        {"name": "Throughput (kbps)", "keywords": ["throughput", "kbps"],
         "ranges": [[20000, None, "#00B050"], [7000, 20000, "#92D050"], [2000, 7000, "#FFC000"],
                    [None, 2000, "#FF0000"]]}
    ],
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
    # Every Outlook folder searched for job emails (download, reply, KPI dates): [] = the Inbox itself.
    # An email that is in two of them (e.g. Inbox and KPIs) is used once and shows both folder names.
    # Download list: only subjects with at least one email in a sub-folder (KPIs); Inbox-only ones are hidden.
    "mail_folders": [["KPIs"], []],
    # Subject vs job-folder name (Arabic-normalized, RE:/FW: removed). The year ordinal must also match.
    "subject_fuzzy_cutoff": 0.85,
    # Optional: only consider emails whose sender name/address contains this text ("" = anyone)
    "sender_filter": "Amr",
    "max_emails_scanned": 500,
    # Reply-All: To / CC / BCC addresses outside these domains are ALWAYS removed (e.g. the contractor's people)
    "allowed_reply_domains": ["tra.gov.eg"],
    # Reply-All: only these people in 'To' (added if the thread doesn't have them); everyone else goes to 'CC'
    "reply_to_only": ["aabdelhafiz@tra.gov.eg"],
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
    "highlight_color": "yellow",
    # WHO MADE THE DRIVE TEST (مرفق-2). The sentence is 'نتائج القياس الميداني <who> بتاريخ D/M/Y (مرفق-2)'.
    # DT from the company -> the 'by_us' wording is replaced by 'by_company' (its date after 'طلب اللجنة بتاريخ' =
    # the day the company sent its reports, from the KPI email). DT from us -> nothing is changed, you are asked to check it.
    "drive_test": {
        "heading": "نتائج القياس الميداني",
        "by_us": "الذي قام به الجهاز",
        "by_company": ("الذي قامت به الشركة نظراً لتعذر قيام الجهاز بإجراء القياسات الميدانية لأسباب أمنية "
                       "والوارد من الشركة بناءاً على طلب اللجنة بتاريخ"),
        # Enough to see that a report already has the company wording (spelling of the rest may vary)
        "by_company_marker": "الذي قامت به الشركة",
        # Sheet names / column headers found ONLY in OUR OWN drive test files (case-insensitive, part of the name).
        # Empty for now: every recognized DT file is treated as the company's.
        "ours_markers": [],
        # Other company DT layouts (not read for KPIs yet): 2+ of these sheet names -> from the company
        "company_sheets": ["DashBoard", "Rxlevel", "RSCP", "PolQa Auto Call Setup time", "POLQA Score",
                           "HTTP_DL", "HTTP_UL"]
    },
    # FIRST-YEAR jobs: the final report has no year ordinal yet. Instead this phrase (the number in brackets
    # after it can be anything and is kept) is followed by the day the site went live, e.g.
    #   '... بالجودة المطلوبة طبقاً لكراسة ... رقم (20 – 23/24) بدءً من تاريخ 6 ابريل 2025.'
    # It becomes '... رقم (20 – 23/24) لتشغيل السنة الأولى في الفترة من 6/4/2025 حتى 5/4/2026.'
    "golive": {
        "phrase": "بالجودة المطلوبة طبقاً لكراسة الشروط والمواصفات الخاصة بالممارسة المحدودة رقم",
        # 'بالجودة المطلوبة' must occur this many times; the FIRST one gets the same period added after it
        "quality_phrase": "بالجودة المطلوبة",
        "quality_count": 3,
        # ...preferably the first one after one of these words in the same paragraph ('من إنشاء وتشغيل ... بالجودة المطلوبة')
        "quality_anchors": ["إنشاء وتشغيل", "انشاء وتشغيل"],
        # {period} = 'في الفترة من <start> حتى <end>' (period_start + first period_joiner)
        "year_text": "لتشغيل السنة {ordinal} {period}",
        # Added as a new paragraph after that sentence when the report does not have it yet ("" = never)
        "closing_line": "والأمر معروض على سيادتكم لاتخاذ ما ترونه مناسباً.",
        # Word in the file name replaced by '(السنة الأولى)' (e.g. 'تقرير نهائي ... (انشاء).docx')
        "name_words": ["انشاء", "إنشاء"],
        "months": {"يناير": 1, "فبراير": 2, "مارس": 3, "ابريل": 4, "أبريل": 4, "إبريل": 4, "مايو": 5,
                   "يونيو": 6, "يونية": 6, "يوليو": 7, "يولية": 7, "اغسطس": 8, "أغسطس": 8, "سبتمبر": 9,
                   "اكتوبر": 10, "أكتوبر": 10, "نوفمبر": 11, "ديسمبر": 12}
    }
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

# ==========================================
# 11. USO SHEET - which project (المشروع) a downloaded job's area / village / road belongs to
# ==========================================
USO = {
    # Folder with the 'USO d-m-yyyy.xlsx' workbooks: the newest one that opens is read (locked ones too)
    "folder": r"C:\Users\LENOVO\OneDrive - NTRA-EG\USO Sheet",
    "name_regex": r"^USO\b",
    # Column headers (any sheet whose header row has the project + village columns is read)
    "project_headers": ["المشروع"],
    "village_headers": ["القرية"],
    "governorate_headers": ["المحافظة"],
    "code_headers": ["كود المحطة", "كود المحطة الموحد", "Vodafone Code"],
    # No header row found -> these columns (project = A, village = F)
    "fallback_columns": {"project": 1, "village": 6},
    # Sheets of sites already on air: preferred when the same name is in several sheets
    "live_sheet_words": ["تم التشغيل"],
    # Words that only describe the place (ignored when comparing names; written Arabic-normalized, without 'ال')
    "descriptor_words": ["طريق", "قريه", "ناحيه", "تجمع", "منطقه", "مدينه", "محطه", "عزبه"],
    # Report / file-name words that are not part of the area name (Arabic-normalized, without 'ال')
    "noise_words": ["تقرير", "عن", "مؤشرات", "جوده", "خاصه", "خاص", "نهائي", "انشاء", "سنه", "اولي", "اول",
                    "ثانيه", "ثاني", "ثالثه", "ثالث", "رابعه", "رابع", "خامسه", "خامس", "تشغيل", "في", "من"],
    # New job folders get the project added to their name ('' = don't rename). {name} = email subject
    "folder_format": "{name} [{project}]",
    "min_score": 0.75,      # name similarity needed to accept a match (0..1)
    "tie_margin": 0.05      # different projects scoring this close -> you are asked to choose
}

# Drive Test sheets / dates this many days apart or less (e.g. a drive spread over two days) are a yellow note,
# not a red warning
DT_MINOR_DATE_GAP_DAYS = 2
