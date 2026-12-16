import os
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter
from datetime import datetime
from collections import defaultdict

wb = Workbook()

FN = "Aptos Narrow"
title_font = Font(name=FN, size=24, bold=True)
section_font = Font(name=FN, size=11, bold=True)
body_font = Font(name=FN, size=11)
note_font = Font(name=FN, size=10, italic=True, color="666666")
hdr_fill = PatternFill("solid", fgColor="2F5496")
hdr_font_w = Font(name=FN, bold=True, color="FFFFFF", size=11)
thin_border = Border(left=Side(style="thin"), right=Side(style="thin"), top=Side(style="thin"), bottom=Side(style="thin"))
light_fill = PatternFill("solid", fgColor="D6E4F0")
green_font = Font(name=FN, size=11, bold=True, color="006100")

# ============================================================
# 2026 DATA (UPDATED: includes full Jan-Nov 2026; Dec 2026 partial through Dec 16)
# ============================================================
raw_2026 = [
    # Dec 2026 (partial through Dec 16, 2026) -- all GMT (Dec = winter, no BST conversion)
    ("2026-12-16 10:54","2026-12-16 10:56","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-15 17:49","2026-12-15 17:50","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-15 17:40","2026-12-15 17:41","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-15 17:35","2026-12-15 17:36","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-15 17:22","2026-12-15 17:24","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-15 17:05","2026-12-15 17:07","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-15 16:45","2026-12-15 16:48","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-15 16:36","2026-12-15 16:38","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-15 16:28","2026-12-15 16:30","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-14 20:38","2026-12-14 20:39","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-14 20:34","2026-12-14 20:36","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-14 20:29","2026-12-14 20:31","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-14 20:25","2026-12-14 20:26","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-14 20:00","2026-12-14 20:01","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-14 19:57","2026-12-14 19:59","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-14 19:53","2026-12-14 19:54","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-14 19:30","2026-12-14 19:33","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-14 19:27","2026-12-14 19:28","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-14 19:13","2026-12-14 19:25","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-14 19:08","2026-12-14 19:11","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-14 18:59","2026-12-14 19:03","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-14 18:50","2026-12-14 18:51","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-14 18:41","2026-12-14 18:44","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-14 18:25","2026-12-14 18:27","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-14 18:23","2026-12-14 18:24","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-14 18:19","2026-12-14 18:21","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-14 17:50","2026-12-14 17:53","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-14 14:22","2026-12-14 15:10","Outage","Fortify on Demand Tenant Portal - AMS"),
    ("2026-12-14 14:22","2026-12-14 15:10","Outage","Fortify on Demand API - AMS"),
    ("2026-12-13 20:10","2026-12-13 20:11","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-13 19:27","2026-12-13 19:35","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-13 18:46","2026-12-13 18:52","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-13 18:29","2026-12-13 18:34","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-13 18:22","2026-12-13 18:25","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-13 18:20","2026-12-13 18:21","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-13 18:12","2026-12-13 18:14","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-13 18:07","2026-12-13 18:08","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-13 17:45","2026-12-13 18:04","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-13 17:36","2026-12-13 17:41","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-13 17:31","2026-12-13 17:35","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-13 16:53","2026-12-13 16:54","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-12 07:27","2026-12-12 07:31","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-12 07:25","2026-12-12 07:26","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-12 07:20","2026-12-12 07:21","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-12 07:07","2026-12-12 07:19","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-12 07:00","2026-12-12 07:06","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-12 06:48","2026-12-12 06:52","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-12 06:44","2026-12-12 06:46","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-12 06:39","2026-12-12 06:41","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-12 06:35","2026-12-12 06:37","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-12 06:23","2026-12-12 06:25","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-11 11:06","2026-12-11 11:08","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-11 10:59","2026-12-11 11:00","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-11 10:57","2026-12-11 10:58","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-11 10:50","2026-12-11 10:51","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-11 10:45","2026-12-11 10:48","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-11 10:43","2026-12-11 10:44","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-11 10:39","2026-12-11 10:40","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-11 10:29","2026-12-11 10:30","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-11 10:23","2026-12-11 10:24","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-11 10:20","2026-12-11 10:21","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-11 10:07","2026-12-11 10:18","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-11 10:03","2026-12-11 10:05","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-11 09:58","2026-12-11 09:59","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-11 09:48","2026-12-11 09:51","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-11 09:13","2026-12-11 09:14","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-11 09:07","2026-12-11 09:09","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-11 05:48","2026-12-11 06:57","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-11 05:35","2026-12-11 05:44","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-11 05:32","2026-12-11 05:33","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-11 05:29","2026-12-11 05:30","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-11 05:25","2026-12-11 05:27","Outage","Fortify on Demand Tenant Portal - FedRAMP"),
    ("2026-12-11 02:43","2026-12-11 02:44","Outage","Fortify on Demand Tenant Portal - FedRAMP"),
    ("2026-12-10 22:25","2026-12-10 22:26","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-10 16:40","2026-12-10 16:41","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-10 16:37","2026-12-10 16:38","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-10 16:32","2026-12-10 16:35","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-10 16:23","2026-12-10 16:24","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-10 16:19","2026-12-10 16:20","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-10 16:15","2026-12-10 16:17","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-10 16:06","2026-12-10 16:07","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-10 15:53","2026-12-10 15:54","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-10 15:44","2026-12-10 15:45","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-10 15:34","2026-12-10 15:35","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-10 14:20","2026-12-10 16:55","Service Degradation","Fortify on Demand Tenant Portal - EMEA"),
    ("2026-12-10 14:20","2026-12-10 16:55","Service Degradation","Fortify on Demand API - EMEA"),
    ("2026-12-10 13:33","2026-12-10 13:34","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-10 11:35","2026-12-10 11:37","Outage","Fortify on Demand Tenant Portal - FedRAMP"),
    ("2026-12-10 11:30","2026-12-10 11:33","Outage","Fortify on Demand API - FedRAMP"),
    ("2026-12-10 11:29","2026-12-10 11:32","Outage","Fortify on Demand Tenant Portal - FedRAMP"),
    ("2026-12-10 11:28","2026-12-10 11:29","Outage","Fortify on Demand API - FedRAMP"),
    ("2026-12-09 00:18","2026-12-09 01:39","Maintenance","Fortify on Demand Tenant Portal - FedRAMP"),
    ("2026-12-09 00:18","2026-12-09 01:39","Maintenance","Fortify on Demand API - FedRAMP"),
    ("2026-12-07 14:02","2026-12-07 14:03","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-07 13:51","2026-12-07 13:52","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-07 13:33","2026-12-07 13:46","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-07 13:31","2026-12-07 13:32","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-07 11:47","2026-12-07 13:29","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-07 11:40","2026-12-07 11:46","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-07 11:35","2026-12-07 11:39","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-07 11:21","2026-12-07 11:26","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-07 11:06","2026-12-07 11:17","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-07 10:48","2026-12-07 11:05","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-07 10:40","2026-12-07 10:46","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-07 10:38","2026-12-07 10:39","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-07 10:35","2026-12-07 10:36","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-07 10:28","2026-12-07 10:29","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-07 10:13","2026-12-07 10:15","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-07 10:06","2026-12-07 10:12","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-07 10:02","2026-12-07 10:03","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-07 09:23","2026-12-07 09:57","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-07 09:21","2026-12-07 09:22","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-07 09:14","2026-12-07 09:15","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-07 09:10","2026-12-07 09:11","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-07 09:07","2026-12-07 09:08","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-07 09:03","2026-12-07 09:05","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-07 08:51","2026-12-07 08:55","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-07 08:45","2026-12-07 08:47","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-04 09:41","2026-12-04 09:48","Outage","Fortify on Demand API - AMS"),
    ("2026-12-04 06:26","2026-12-04 06:31","Outage","Fortify on Demand Tenant Portal - AMS"),
    ("2026-12-03 04:06","2026-12-03 09:47","Maintenance","Fortify on Demand Tenant Portal - AMS"),
    ("2026-12-03 04:06","2026-12-03 09:47","Maintenance","Fortify on Demand API - AMS"),
    ("2026-12-03 01:16","2026-12-03 04:07","Maintenance","Fortify on Demand Tenant Portal - EMEA"),
    ("2026-12-03 01:16","2026-12-03 04:07","Maintenance","Fortify on Demand API - EMEA"),
    ("2026-12-03 01:16","2026-12-03 04:07","Maintenance","Fortify on Demand Tenant Portal - EU"),
    ("2026-12-03 01:16","2026-12-03 04:07","Maintenance","Fortify on Demand API - EU"),
    ("2026-12-02 18:07","2026-12-02 21:07","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-02 16:07","2026-12-02 16:08","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-01 23:06","2026-12-01 23:08","Outage","Fortify on Demand - Vulncat"),
    ("2026-12-01 15:59","2026-12-01 16:58","Outage","Fortify on Demand Tenant Portal - EMEA"),
    ("2026-12-01 15:59","2026-12-01 16:58","Outage","Fortify on Demand API - EMEA"),
    ("2026-12-01 15:37","2026-12-01 15:58","Outage","Fortify on Demand Tenant Portal - EMEA"),
    # Nov 2026 (COMPLETE) -- all GMT (Nov-Mar, no BST conversion needed)
    ("2026-11-29 07:09","2026-11-29 07:10","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-28 23:32","2026-11-28 23:36","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-27 09:52","2026-11-27 09:54","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-26 00:48","2026-11-26 00:49","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-26 00:45","2026-11-26 00:46","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-26 00:40","2026-11-26 00:42","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-26 00:27","2026-11-26 00:28","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-26 00:10","2026-11-26 00:12","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-26 00:00","2026-11-26 00:01","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-25 23:57","2026-11-25 23:59","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-25 23:54","2026-11-25 23:55","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-25 23:50","2026-11-25 23:51","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-25 23:25","2026-11-25 23:26","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-25 23:23","2026-11-25 23:24","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-25 23:20","2026-11-25 23:21","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-25 23:12","2026-11-25 23:14","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-25 23:07","2026-11-25 23:10","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-25 23:04","2026-11-25 23:06","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-25 23:00","2026-11-25 23:01","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-25 22:55","2026-11-25 22:55","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-25 22:43","2026-11-25 22:44","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-25 22:36","2026-11-25 22:38","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-25 22:32","2026-11-25 22:34","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-25 22:27","2026-11-25 22:29","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-25 22:20","2026-11-25 22:21","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-25 22:12","2026-11-25 22:14","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-25 22:06","2026-11-25 22:08","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-25 09:14","2026-11-25 09:15","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-25 09:12","2026-11-25 09:13","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-25 09:00","2026-11-25 09:01","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-25 08:57","2026-11-25 08:59","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-25 08:51","2026-11-25 08:53","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-25 08:48","2026-11-25 08:49","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-25 08:24","2026-11-25 08:26","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-25 08:21","2026-11-25 08:23","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-25 08:17","2026-11-25 08:18","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-25 08:10","2026-11-25 08:11","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-25 07:57","2026-11-25 07:58","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-25 06:57","2026-11-25 07:27","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-24 18:27","2026-11-24 18:29","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-24 15:17","2026-11-24 15:18","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-24 14:56","2026-11-24 14:57","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-24 14:49","2026-11-24 14:50","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-24 14:47","2026-11-24 14:48","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-24 14:45","2026-11-24 14:46","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-24 14:37","2026-11-24 14:42","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-24 14:33","2026-11-24 14:36","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-24 14:25","2026-11-24 14:26","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-24 14:22","2026-11-24 14:23","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-24 14:20","2026-11-24 14:21","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-24 14:15","2026-11-24 14:16","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-24 14:11","2026-11-24 14:14","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-24 13:59","2026-11-24 14:00","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-24 13:57","2026-11-24 13:58","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-24 13:51","2026-11-24 13:53","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-24 13:43","2026-11-24 13:50","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-24 13:40","2026-11-24 13:41","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-24 13:35","2026-11-24 13:39","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-24 13:31","2026-11-24 13:34","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-24 13:29","2026-11-24 13:30","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-24 10:59","2026-11-24 11:01","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-24 09:50","2026-11-24 09:52","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 08:27","2026-11-23 08:28","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 03:16","2026-11-23 03:17","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 03:13","2026-11-23 03:15","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 03:10","2026-11-23 03:11","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 03:06","2026-11-23 03:07","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 03:03","2026-11-23 03:04","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 02:59","2026-11-23 03:00","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 02:55","2026-11-23 02:56","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 02:52","2026-11-23 02:53","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 02:49","2026-11-23 02:50","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 02:45","2026-11-23 02:46","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 02:41","2026-11-23 02:44","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 02:35","2026-11-23 02:36","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 02:32","2026-11-23 02:33","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 02:28","2026-11-23 02:29","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 02:25","2026-11-23 02:26","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 02:15","2026-11-23 02:18","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 02:07","2026-11-23 02:08","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 02:03","2026-11-23 02:06","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 02:01","2026-11-23 02:02","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 01:51","2026-11-23 01:53","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 01:48","2026-11-23 01:50","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 01:43","2026-11-23 01:45","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 01:36","2026-11-23 01:40","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 01:33","2026-11-23 01:35","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 01:27","2026-11-23 01:28","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 01:20","2026-11-23 01:23","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 01:17","2026-11-23 01:18","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 01:09","2026-11-23 01:12","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 01:05","2026-11-23 01:06","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 01:02","2026-11-23 01:03","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 00:55","2026-11-23 01:00","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 00:53","2026-11-23 00:54","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 00:51","2026-11-23 00:52","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 00:43","2026-11-23 00:48","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 00:40","2026-11-23 00:42","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 00:38","2026-11-23 00:39","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 00:30","2026-11-23 00:34","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 00:24","2026-11-23 00:25","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 00:18","2026-11-23 00:23","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 00:14","2026-11-23 00:15","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 00:12","2026-11-23 00:13","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 00:05","2026-11-23 00:07","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-23 00:00","2026-11-23 00:01","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-22 23:54","2026-11-22 23:59","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-22 23:52","2026-11-22 23:53","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-22 23:41","2026-11-22 23:51","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-22 23:34","2026-11-22 23:36","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-22 23:32","2026-11-22 23:33","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-22 23:29","2026-11-22 23:30","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-22 23:19","2026-11-22 23:20","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-22 23:10","2026-11-22 23:12","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-22 23:03","2026-11-22 23:04","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-22 23:00","2026-11-22 23:01","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-22 22:57","2026-11-22 22:58","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-22 22:55","2026-11-22 22:56","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-22 22:53","2026-11-22 22:54","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-22 22:43","2026-11-22 22:44","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-22 22:37","2026-11-22 22:38","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-22 22:32","2026-11-22 22:33","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-22 22:26","2026-11-22 22:27","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-22 22:09","2026-11-22 22:11","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-22 05:11","2026-11-22 05:13","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-22 05:06","2026-11-22 05:07","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-22 05:03","2026-11-22 05:04","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-22 04:26","2026-11-22 04:27","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-22 04:14","2026-11-22 04:16","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-22 04:04","2026-11-22 04:05","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-22 04:00","2026-11-22 04:01","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-22 03:54","2026-11-22 03:56","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-22 03:52","2026-11-22 03:53","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-22 03:44","2026-11-22 03:45","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-22 03:41","2026-11-22 03:43","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-22 03:34","2026-11-22 03:36","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-22 03:29","2026-11-22 03:31","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 18:57","2026-11-21 18:58","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 17:37","2026-11-21 17:50","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 05:57","2026-11-21 05:58","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 05:53","2026-11-21 05:55","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 05:51","2026-11-21 05:52","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 05:48","2026-11-21 05:49","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 05:46","2026-11-21 05:47","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 05:43","2026-11-21 05:44","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 05:36","2026-11-21 05:39","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 05:31","2026-11-21 05:32","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 05:28","2026-11-21 05:29","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 05:25","2026-11-21 05:27","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 05:23","2026-11-21 05:24","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 05:18","2026-11-21 05:22","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 05:13","2026-11-21 05:17","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 05:11","2026-11-21 05:12","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 05:08","2026-11-21 05:09","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 05:06","2026-11-21 05:07","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 05:03","2026-11-21 05:05","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 05:01","2026-11-21 05:02","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 04:57","2026-11-21 05:00","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 04:45","2026-11-21 04:55","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 04:40","2026-11-21 04:41","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 04:37","2026-11-21 04:38","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 04:25","2026-11-21 04:28","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 04:20","2026-11-21 04:24","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 04:14","2026-11-21 04:17","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 04:10","2026-11-21 04:12","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 03:30","2026-11-21 03:53","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 03:25","2026-11-21 03:27","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 03:22","2026-11-21 03:23","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 03:16","2026-11-21 03:20","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 03:13","2026-11-21 03:15","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 03:11","2026-11-21 03:12","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 03:05","2026-11-21 03:06","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 02:57","2026-11-21 02:58","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 02:51","2026-11-21 02:53","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 02:30","2026-11-21 02:33","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 02:24","2026-11-21 02:25","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 02:21","2026-11-21 02:23","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 02:16","2026-11-21 02:19","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 02:13","2026-11-21 02:14","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 02:07","2026-11-21 02:08","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 02:04","2026-11-21 02:05","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 02:00","2026-11-21 02:02","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 01:52","2026-11-21 01:57","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 01:47","2026-11-21 01:50","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 01:45","2026-11-21 01:46","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 01:42","2026-11-21 01:44","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 01:39","2026-11-21 01:40","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 01:35","2026-11-21 01:37","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 00:57","2026-11-21 00:58","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 00:07","2026-11-21 00:08","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-21 00:01","2026-11-21 00:03","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-20 23:59","2026-11-21 00:00","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-20 23:50","2026-11-20 23:54","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-20 23:48","2026-11-20 23:49","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-20 23:44","2026-11-20 23:46","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-20 23:39","2026-11-20 23:43","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-20 23:37","2026-11-20 23:38","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-20 23:32","2026-11-20 23:34","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-20 23:27","2026-11-20 23:30","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-20 23:09","2026-11-20 23:23","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-20 23:03","2026-11-20 23:07","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-20 22:57","2026-11-20 22:58","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-20 22:23","2026-11-20 22:25","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-20 22:20","2026-11-20 22:22","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-20 22:17","2026-11-20 22:19","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-20 21:26","2026-11-20 21:28","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-20 21:20","2026-11-20 21:24","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-20 21:14","2026-11-20 21:15","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-20 21:06","2026-11-20 21:07","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-20 20:27","2026-11-20 20:29","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-20 19:27","2026-11-20 19:28","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-20 18:27","2026-11-20 18:29","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-20 18:18","2026-11-23 14:23","Maintenance","Fortify on Demand Tenant Portal - EU"),
    ("2026-11-20 18:18","2026-11-23 14:23","Maintenance","Fortify on Demand API - EU"),
    ("2026-11-20 15:57","2026-11-20 15:58","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-20 00:09","2026-11-20 00:15","Outage","Fortify on Demand - Vulncat"),
    ("2026-11-17 14:22","2026-11-18 23:12","Service Degradation","Fortify on Demand Tenant Portal - EMEA"),
    ("2026-11-17 14:22","2026-11-18 23:12","Service Degradation","Fortify on Demand API - EMEA"),
    ("2026-11-17 14:21","2026-11-18 23:13","Service Degradation","Fortify on Demand Tenant Portal - AMS"),
    ("2026-11-17 14:21","2026-11-18 23:13","Service Degradation","Fortify on Demand API - AMS"),
    ("2026-11-16 20:54","2026-11-16 20:55","Outage","Fortify on Demand Tenant Portal - FedRAMP"),
    ("2026-11-13 15:17","2026-11-13 22:03","Maintenance","Fortify on Demand Tenant Portal - APAC"),
    ("2026-11-13 15:17","2026-11-13 22:03","Maintenance","Fortify on Demand API - APAC"),
    ("2026-11-12 16:08","2026-11-12 20:23","Maintenance","Fortify on Demand Tenant Portal - SGP"),
    ("2026-11-12 16:08","2026-11-12 20:23","Maintenance","Fortify on Demand API - SGP"),
    ("2026-11-09 11:28","2026-11-09 12:30","Outage","Fortify on Demand Tenant Portal - EMEA"),
    ("2026-11-09 11:28","2026-11-09 12:30","Outage","Fortify on Demand API - EMEA"),
    ("2026-11-06 19:18","2026-11-09 11:25","Maintenance","Fortify on Demand Tenant Portal - EMEA"),
    ("2026-11-06 19:18","2026-11-09 11:25","Maintenance","Fortify on Demand API - EMEA"),
    # Oct 2026 (COMPLETE) -- BST times for Oct 1-25 converted to GMT (-1h); Oct 26+ already GMT
    ("2026-10-31 02:28","2026-10-31 13:15","Maintenance","Fortify on Demand Tenant Portal - AMS"),
    ("2026-10-31 02:28","2026-10-31 13:15","Maintenance","Fortify on Demand API - AMS"),
    ("2026-10-30 22:38","2026-10-31 02:01","Maintenance","Fortify on Demand Tenant Portal - AMS"),
    ("2026-10-30 22:38","2026-10-31 02:01","Maintenance","Fortify on Demand API - AMS"),
    ("2026-10-29 04:10","2026-10-29 08:00","Maintenance","Fortify on Demand Tenant Portal - AMS"),
    ("2026-10-29 04:10","2026-10-29 08:00","Maintenance","Fortify on Demand API - AMS"),
    ("2026-10-29 00:04","2026-10-29 01:03","Maintenance","Fortify on Demand Tenant Portal - EMEA"),
    ("2026-10-29 00:04","2026-10-29 01:03","Maintenance","Fortify on Demand API - EMEA"),
    ("2026-10-27 20:48","2026-10-27 21:45","Maintenance","Fortify on Demand Tenant Portal - FedRAMP"),
    ("2026-10-27 20:48","2026-10-27 21:45","Maintenance","Fortify on Demand API - FedRAMP"),
    ("2026-10-12 06:16","2026-10-12 22:02","Service Degradation","Fortify on Demand Tenant Portal - SGP"),
    ("2026-10-12 06:16","2026-10-12 22:02","Service Degradation","Fortify on Demand API - SGP"),
    ("2026-10-05 02:36","2026-10-05 05:42","Service Degradation","Fortify on Demand Tenant Portal - AMS"),
    ("2026-10-05 02:36","2026-10-05 05:42","Service Degradation","Fortify on Demand API - AMS"),
    ("2026-10-03 05:54","2026-10-04 05:21","Service Degradation","Fortify on Demand Tenant Portal - SGP"),
    ("2026-10-03 05:54","2026-10-04 05:21","Service Degradation","Fortify on Demand API - SGP"),
    ("2026-10-01 04:26","2026-10-01 05:49","Maintenance","Fortify on Demand Tenant Portal - AMS"),
    ("2026-10-01 04:26","2026-10-01 05:49","Maintenance","Fortify on Demand API - AMS"),
    ("2026-10-01 02:13","2026-10-01 03:39","Maintenance","Fortify on Demand Tenant Portal - EU"),
    ("2026-10-01 02:13","2026-10-01 03:39","Maintenance","Fortify on Demand API - EU"),
    ("2026-10-01 00:02","2026-10-01 01:55","Maintenance","Fortify on Demand Tenant Portal - EMEA"),
    ("2026-10-01 00:02","2026-10-01 01:55","Maintenance","Fortify on Demand API - EMEA"),
    # Sep 2026 (COMPLETE) -- all BST times converted to GMT (-1h)
    ("2026-09-25 20:39","2026-09-25 22:19","Maintenance","Fortify on Demand Tenant Portal - FedRAMP"),
    ("2026-09-25 20:39","2026-09-25 22:19","Maintenance","Fortify on Demand API - FedRAMP"),
    ("2026-09-24 15:16","2026-09-24 17:45","Maintenance","Fortify on Demand Tenant Portal - SGP"),
    ("2026-09-24 15:16","2026-09-24 17:45","Maintenance","Fortify on Demand API - SGP"),
    ("2026-09-22 10:34","2026-09-22 13:31","Service Degradation","Fortify on Demand Tenant Portal - AMS"),
    ("2026-09-22 10:34","2026-09-22 13:31","Service Degradation","Fortify on Demand API - AMS"),
    ("2026-09-18 18:19","2026-09-18 20:04","Maintenance","Fortify on Demand Tenant Portal - EU"),
    ("2026-09-18 18:19","2026-09-18 20:04","Maintenance","Fortify on Demand API - EU"),
    ("2026-09-17 21:11","2026-09-17 22:04","Outage","SAST Aviator / ams-sast-aviator"),
    ("2026-09-14 15:45","2026-09-14 15:49","Outage","Fortify on Demand Tenant Portal - APAC"),
    ("2026-09-13 18:11","2026-09-13 18:13","Outage","Fortify on Demand - Vulncat"),
    ("2026-09-11 20:53","2026-09-11 23:14","Service Degradation","Fortify on Demand Tenant Portal - AMS"),
    ("2026-09-11 20:53","2026-09-11 23:14","Service Degradation","Fortify on Demand API - AMS"),
    ("2026-09-11 18:19","2026-09-14 17:35","Maintenance","Fortify on Demand Tenant Portal - EMEA"),
    ("2026-09-11 18:19","2026-09-14 17:35","Maintenance","Fortify on Demand API - EMEA"),
    ("2026-09-10 14:56","2026-09-10 17:22","Maintenance","Fortify on Demand Tenant Portal - APAC"),
    ("2026-09-10 14:56","2026-09-10 17:22","Maintenance","Fortify on Demand API - APAC"),
    ("2026-09-09 23:31","2026-09-10 03:24","Service Degradation","Fortify on Demand Tenant Portal - AMS"),
    ("2026-09-09 23:31","2026-09-10 03:24","Service Degradation","Fortify on Demand API - AMS"),
    ("2026-09-09 07:32","2026-09-09 07:34","Outage","Fortify on Demand - Vulncat"),
    ("2026-09-07 21:31","2026-09-07 21:33","Outage","SAST Aviator / ams-sast-aviator"),
    ("2026-09-07 02:29","2026-09-07 02:31","Outage","Fortify on Demand - Vulncat"),
    ("2026-09-07 02:16","2026-09-07 02:20","Outage","Fortify on Demand Tenant Portal - AMS"),
    ("2026-09-05 18:38","2026-09-05 18:39","Outage","Fortify on Demand - Vulncat"),
    ("2026-09-04 22:33","2026-09-05 16:41","Maintenance","Fortify on Demand Tenant Portal - AMS"),
    ("2026-09-04 22:33","2026-09-05 16:41","Maintenance","Fortify on Demand API - AMS"),
    ("2026-09-04 09:27","2026-09-04 09:28","Outage","Fortify on Demand - Vulncat"),
    ("2026-09-04 01:28","2026-09-04 01:54","Outage","Fortify on Demand - Vulncat"),
    ("2026-09-03 23:47","2026-09-04 01:26","Outage","Fortify on Demand - Vulncat"),
    ("2026-09-03 23:31","2026-09-03 23:45","Outage","Fortify on Demand - Vulncat"),
    ("2026-09-03 20:19","2026-09-03 20:27","Outage","Fortify on Demand - Vulncat"),
    ("2026-09-03 08:27","2026-09-03 08:57","Outage","Fortify on Demand - Vulncat"),
    ("2026-09-03 06:21","2026-09-03 08:26","Outage","Fortify on Demand - Vulncat"),
    ("2026-09-02 18:51","2026-09-02 18:57","Outage","Fortify on Demand - Vulncat"),
    ("2026-09-02 10:28","2026-09-02 10:34","Outage","Fortify on Demand - Vulncat"),
    ("2026-09-02 02:55","2026-09-02 03:03","Outage","Fortify on Demand - Vulncat"),
    ("2026-09-01 18:51","2026-09-01 18:53","Outage","Fortify on Demand - Vulncat"),
    ("2026-09-01 15:56","2026-09-01 16:11","Outage","Fortify on Demand - Vulncat"),
    ("2026-09-01 14:59","2026-09-01 15:51","Outage","Fortify on Demand - Vulncat"),
    ("2026-09-01 13:58","2026-09-01 14:57","Outage","Fortify on Demand - Vulncat"),
    ("2026-09-01 12:59","2026-09-01 13:57","Outage","Fortify on Demand - Vulncat"),
    ("2026-09-01 11:29","2026-09-01 12:57","Outage","Fortify on Demand - Vulncat"),
    ("2026-09-01 10:58","2026-09-01 11:27","Outage","Fortify on Demand - Vulncat"),
    ("2026-09-01 10:27","2026-09-01 10:57","Outage","Fortify on Demand - Vulncat"),
    ("2026-09-01 09:59","2026-09-01 10:26","Outage","Fortify on Demand - Vulncat"),
    ("2026-09-01 08:58","2026-09-01 09:57","Outage","Fortify on Demand - Vulncat"),
    ("2026-09-01 08:28","2026-09-01 08:57","Outage","Fortify on Demand - Vulncat"),
    # Aug 2026 (COMPLETE) -- all BST times converted to GMT (-1h)
    ("2026-08-31 19:58","2026-08-31 20:36","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-31 19:28","2026-08-31 19:56","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-31 18:56","2026-08-31 19:26","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-31 10:59","2026-08-31 11:06","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-31 09:59","2026-08-31 10:27","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-31 08:01","2026-08-31 09:57","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-30 21:29","2026-08-30 21:36","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-30 20:28","2026-08-30 21:26","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-30 19:28","2026-08-30 20:26","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-30 10:59","2026-08-30 11:26","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-30 10:35","2026-08-30 10:56","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-30 08:29","2026-08-30 09:26","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-29 19:28","2026-08-29 19:33","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-29 16:06","2026-08-29 19:26","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-29 12:29","2026-08-29 12:57","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-29 12:15","2026-08-29 12:27","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-29 11:59","2026-08-29 12:12","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-29 08:28","2026-08-29 08:56","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-29 00:09","2026-08-29 01:54","Outage","Fortify on Demand API - FedRAMP"),
    ("2026-08-29 00:09","2026-08-29 01:52","Outage","Fortify on Demand Tenant Portal - FedRAMP"),
    ("2026-08-28 17:54","2026-08-28 19:42","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-28 16:53","2026-08-28 17:52","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-28 12:31","2026-08-28 12:56","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-28 12:28","2026-08-28 12:29","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-28 11:58","2026-08-28 12:27","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-28 11:31","2026-08-28 11:56","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-28 11:15","2026-08-28 11:28","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-28 11:05","2026-08-28 11:11","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-28 10:12","2026-08-28 10:21","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-28 10:08","2026-08-28 10:10","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-28 10:02","2026-08-28 10:07","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-28 07:57","2026-08-28 09:58","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-27 16:53","2026-08-27 17:58","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-27 12:27","2026-08-27 13:56","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-27 11:58","2026-08-27 12:26","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-27 08:58","2026-08-27 11:56","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-27 07:58","2026-08-27 08:56","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-27 04:03","2026-08-27 06:07","Maintenance","Fortify on Demand Tenant Portal - AMS"),
    ("2026-08-27 04:03","2026-08-27 06:07","Maintenance","Fortify on Demand API - AMS"),
    ("2026-08-27 01:11","2026-08-27 01:38","Maintenance","Fortify on Demand Tenant Portal - EU"),
    ("2026-08-27 01:11","2026-08-27 01:38","Maintenance","Fortify on Demand API - EU"),
    ("2026-08-26 23:42","2026-08-27 01:10","Maintenance","Fortify on Demand Tenant Portal - EMEA"),
    ("2026-08-26 23:42","2026-08-27 01:10","Maintenance","Fortify on Demand API - EMEA"),
    ("2026-08-26 21:32","2026-08-26 21:34","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-26 21:28","2026-08-26 21:31","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-26 21:06","2026-08-26 22:38","Maintenance","Fortify on Demand Tenant Portal - FedRAMP"),
    ("2026-08-26 21:06","2026-08-26 22:38","Maintenance","Fortify on Demand API - FedRAMP"),
    ("2026-08-26 20:58","2026-08-26 21:26","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-26 20:55","2026-08-26 20:56","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-26 12:59","2026-08-26 13:00","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-26 12:41","2026-08-26 12:43","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-26 12:39","2026-08-26 12:40","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-26 12:28","2026-08-26 12:37","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-26 09:00","2026-08-26 12:26","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-26 07:36","2026-08-26 08:26","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-26 07:30","2026-08-26 07:33","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-25 23:32","2026-08-25 23:38","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-25 18:06","2026-08-25 18:11","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-24 06:25","2026-08-24 06:26","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-23 20:55","2026-08-23 20:56","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-23 10:59","2026-08-23 14:03","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-23 07:44","2026-08-23 08:26","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-23 07:34","2026-08-23 07:40","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-22 14:58","2026-08-22 15:55","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-22 12:28","2026-08-22 14:55","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-22 10:57","2026-08-22 12:26","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-22 10:35","2026-08-22 10:55","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-22 09:27","2026-08-22 09:56","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-22 07:51","2026-08-22 08:56","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-22 07:40","2026-08-22 07:47","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-22 07:37","2026-08-22 07:38","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-22 07:33","2026-08-22 07:34","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-21 17:52","2026-08-21 18:26","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-21 13:59","2026-08-21 14:12","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-21 13:27","2026-08-21 13:56","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-21 12:58","2026-08-21 13:25","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-21 09:58","2026-08-21 12:55","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-21 09:27","2026-08-21 09:56","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-21 08:58","2026-08-21 09:25","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-21 07:57","2026-08-21 08:55","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-21 07:31","2026-08-21 07:55","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-20 19:16","2026-08-20 19:21","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-20 06:58","2026-08-20 07:47","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-20 05:58","2026-08-20 06:55","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-20 04:27","2026-08-20 05:56","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-20 03:27","2026-08-20 04:25","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-20 02:58","2026-08-20 03:25","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-20 02:28","2026-08-20 02:56","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-20 02:12","2026-08-20 02:25","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-20 02:04","2026-08-20 02:07","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-20 02:01","2026-08-20 02:02","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-20 01:52","2026-08-20 01:56","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-20 01:48","2026-08-20 01:50","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-20 01:44","2026-08-20 01:46","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-20 01:39","2026-08-20 01:42","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-20 01:12","2026-08-20 01:36","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-20 00:43","2026-08-20 01:10","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-15 13:05","2026-08-15 13:07","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-15 06:35","2026-08-15 06:36","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-14 15:35","2026-08-14 15:36","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-14 13:05","2026-08-14 13:06","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-14 07:35","2026-08-14 07:36","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-14 05:35","2026-08-14 05:36","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-13 18:05","2026-08-13 18:06","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-13 14:05","2026-08-13 14:06","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-13 08:35","2026-08-13 08:36","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-12 16:09","2026-08-12 16:38","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-10 12:43","2026-08-10 12:44","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-10 10:42","2026-08-10 12:40","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-10 10:12","2026-08-10 10:40","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-10 07:41","2026-08-10 10:10","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-09 20:38","2026-08-09 22:06","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-09 20:08","2026-08-09 20:36","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-09 19:12","2026-08-09 20:06","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-09 16:12","2026-08-09 19:10","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-09 13:12","2026-08-09 16:10","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-09 11:32","2026-08-09 13:11","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-07 06:57","2026-08-07 07:31","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-07 03:38","2026-08-07 05:08","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-07 03:12","2026-08-07 03:36","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-07 02:38","2026-08-07 03:10","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-07 01:54","2026-08-07 02:36","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-07 01:13","2026-08-07 01:51","Outage","Fortify on Demand - Vulncat"),
    ("2026-08-01 12:15","2026-08-01 12:16","Outage","Fortify on Demand - Vulncat"),
    # Jul 2026 (COMPLETE)
    ("2026-07-30 04:56","2026-07-30 07:22","Maintenance","Fortify on Demand Tenant Portal - AMS"),
    ("2026-07-30 04:56","2026-07-30 07:22","Maintenance","Fortify on Demand API - AMS"),
    ("2026-07-30 02:27","2026-07-30 05:59","Maintenance","Fortify on Demand Tenant Portal - EU"),
    ("2026-07-30 02:27","2026-07-30 05:59","Maintenance","Fortify on Demand API - EU"),
    ("2026-07-30 01:35","2026-07-30 02:45","Maintenance","Fortify on Demand Tenant Portal - EMEA"),
    ("2026-07-30 01:35","2026-07-30 02:45","Maintenance","Fortify on Demand API - EMEA"),
    ("2026-07-29 21:45","2026-07-29 23:02","Maintenance","Fortify on Demand Tenant Portal - FedRAMP"),
    ("2026-07-29 21:45","2026-07-29 23:02","Maintenance","Fortify on Demand API - FedRAMP"),
    ("2026-07-29 14:55","2026-07-29 15:48","Maintenance","Fortify on Demand Tenant Portal - APAC"),
    ("2026-07-29 14:55","2026-07-29 15:48","Maintenance","Fortify on Demand API - APAC"),
    ("2026-07-29 14:55","2026-07-29 15:48","Maintenance","Fortify on Demand Tenant Portal - SGP"),
    ("2026-07-29 14:55","2026-07-29 15:48","Maintenance","Fortify on Demand API - SGP"),
    ("2026-07-24 11:09","2026-07-24 11:10","Outage","SAST Aviator / ams-sast-aviator"),
    ("2026-07-24 11:02","2026-07-24 11:09","Outage","Fortify on Demand - Vulncat"),
    ("2026-07-24 11:00","2026-07-24 11:10","Outage","Fortify on Demand API - FedRAMP"),
    ("2026-07-24 11:00","2026-07-24 11:10","Outage","Fortify on Demand Tenant Portal - FedRAMP"),
    ("2026-07-24 11:00","2026-07-24 11:06","Outage","SAST Aviator / ams-sast-aviator"),
    ("2026-07-24 02:45","2026-07-24 02:47","Outage","Fortify on Demand - Vulncat"),
    ("2026-07-20 08:26","2026-07-20 08:28","Outage","Fortify on Demand - Vulncat"),
    ("2026-07-08 16:34","2026-07-08 16:38","Outage","SAST Aviator / ams-sast-aviator"),
    ("2026-07-07 22:42","2026-07-07 22:49","Outage","Fortify on Demand API - APAC"),
    ("2026-07-06 16:05","2026-07-06 16:11","Outage","Fortify on Demand Tenant Portal - APAC"),
    # Jun 2026 (COMPLETE)
    ("2026-06-27 00:18","2026-06-27 00:40","Maintenance","Fortify on Demand Tenant Portal - FedRAMP"),
    ("2026-06-27 00:18","2026-06-27 00:40","Maintenance","Fortify on Demand API - FedRAMP"),
    ("2026-06-25 18:24","2026-06-25 21:36","Maintenance","Fortify on Demand Tenant Portal - EMEA"),
    ("2026-06-25 18:24","2026-06-25 21:36","Maintenance","Fortify on Demand API - EMEA"),
    ("2026-06-25 18:23","2026-06-25 21:07","Maintenance","Fortify on Demand Tenant Portal - EU"),
    ("2026-06-25 18:23","2026-06-25 21:07","Maintenance","Fortify on Demand API - EU"),
    ("2026-06-25 04:06","2026-06-25 08:18","Maintenance","Fortify on Demand Tenant Portal - AMS"),
    ("2026-06-25 04:06","2026-06-25 08:18","Maintenance","Fortify on Demand API - AMS"),
    ("2026-06-25 00:26","2026-06-25 01:08","Maintenance","Fortify on Demand Tenant Portal - EU"),
    ("2026-06-25 00:26","2026-06-25 01:08","Maintenance","Fortify on Demand API - EU"),
    ("2026-06-24 23:19","2026-06-25 00:57","Maintenance","Fortify on Demand Tenant Portal - EMEA"),
    ("2026-06-24 23:19","2026-06-25 00:57","Maintenance","Fortify on Demand API - EMEA"),
    ("2026-06-24 13:57","2026-06-24 15:20","Maintenance","Fortify on Demand Tenant Portal - SGP"),
    ("2026-06-24 13:57","2026-06-24 15:20","Maintenance","Fortify on Demand API - SGP"),
    ("2026-06-24 13:51","2026-06-24 15:47","Maintenance","Fortify on Demand Tenant Portal - APAC"),
    ("2026-06-24 13:51","2026-06-24 15:47","Maintenance","Fortify on Demand API - APAC"),
    ("2026-06-23 17:55","2026-06-23 18:45","Maintenance","SAST Aviator / eu-sast-aviator"),
    ("2026-06-22 21:08","2026-06-22 21:40","Maintenance","SAST Aviator / ams-sast-aviator"),
    ("2026-06-11 11:50","2026-06-25 13:23","Service Degradation","Fortify on Demand Tenant Portal - AMS"),
    ("2026-06-11 11:50","2026-06-25 13:23","Service Degradation","Fortify on Demand API - AMS"),
    ("2026-06-09 21:09","2026-06-09 21:11","Outage","SAST Aviator / ams-sast-aviator"),
    ("2026-06-09 16:55","2026-06-10 22:44","Service Degradation","Fortify on Demand Tenant Portal - AMS"),
    ("2026-06-09 16:55","2026-06-10 22:44","Service Degradation","Fortify on Demand API - AMS"),
    ("2026-06-08 19:11","2026-06-08 19:13","Outage","SAST Aviator / eu-sast-aviator"),
    ("2026-06-04 21:22","2026-06-05 12:25","Maintenance","Fortify on Demand Tenant Portal - AMS"),
    ("2026-06-04 21:22","2026-06-05 12:25","Maintenance","Fortify on Demand API - AMS"),
    # May 2026 (COMPLETE)
    ("2026-05-28 03:57","2026-05-28 05:43","Maintenance","Fortify on Demand Tenant Portal - AMS"),
    ("2026-05-28 03:57","2026-05-28 05:43","Maintenance","Fortify on Demand API - AMS"),
    ("2026-05-28 02:06","2026-05-28 03:03","Maintenance","Fortify on Demand Tenant Portal - FedRAMP"),
    ("2026-05-28 02:06","2026-05-28 03:03","Maintenance","Fortify on Demand API - FedRAMP"),
    ("2026-05-28 01:07","2026-05-28 01:40","Maintenance","Fortify on Demand Tenant Portal - EU"),
    ("2026-05-28 01:07","2026-05-28 01:40","Maintenance","Fortify on Demand API - EU"),
    ("2026-05-27 23:50","2026-05-28 01:06","Maintenance","Fortify on Demand Tenant Portal - EMEA"),
    ("2026-05-27 23:50","2026-05-28 01:06","Maintenance","Fortify on Demand API - EMEA"),
    ("2026-05-27 15:12","2026-05-27 17:14","Maintenance","Fortify on Demand Tenant Portal - APAC"),
    ("2026-05-27 15:12","2026-05-27 17:14","Maintenance","Fortify on Demand API - APAC"),
    ("2026-05-27 15:12","2026-05-27 17:14","Maintenance","Fortify on Demand Tenant Portal - SGP"),
    ("2026-05-27 15:12","2026-05-27 17:14","Maintenance","Fortify on Demand API - SGP"),
    ("2026-05-14 12:22","2026-05-26 13:56","Service Degradation","Fortify on Demand Tenant Portal - AMS"),
    ("2026-05-14 12:22","2026-05-26 13:56","Service Degradation","Fortify on Demand API - AMS"),
    ("2026-05-13 14:30","2026-05-13 14:35","Service Degradation","Fortify on Demand Tenant Portal - AMS"),
    ("2026-05-13 14:30","2026-05-13 14:35","Service Degradation","Fortify on Demand API - AMS"),
    ("2026-05-11 14:06","2026-05-12 01:19","Maintenance","Fortify on Demand Tenant Portal - SGP"),
    ("2026-05-11 14:06","2026-05-12 01:19","Maintenance","Fortify on Demand API - SGP"),
    ("2026-05-10 21:09","2026-05-10 21:11","Outage","SAST Aviator / ams-sast-aviator"),
    ("2026-05-09 19:11","2026-05-09 19:13","Outage","SAST Aviator / eu-sast-aviator"),
    ("2026-05-08 09:39","2026-05-08 11:51","Maintenance","Fortify on Demand Tenant Portal - AMS"),
    ("2026-05-08 09:39","2026-05-08 11:51","Maintenance","Fortify on Demand API - AMS"),
    ("2026-05-07 19:05","2026-05-08 18:20","Service Degradation","Fortify on Demand Tenant Portal - AMS"),
    ("2026-05-07 19:05","2026-05-08 18:20","Service Degradation","Fortify on Demand API - AMS"),
    ("2026-05-04 17:22","2026-05-04 18:34","Maintenance","Fortify on Demand Tenant Portal - APAC"),
    ("2026-05-04 17:22","2026-05-04 18:34","Maintenance","Fortify on Demand API - APAC"),
    # Apr 2026 (COMPLETE)
    ("2026-04-30 03:17","2026-04-30 05:59","Maintenance","Fortify on Demand Tenant Portal - AMS"),
    ("2026-04-30 03:17","2026-04-30 05:59","Maintenance","Fortify on Demand API - AMS"),
    ("2026-04-30 00:52","2026-04-30 02:10","Maintenance","Fortify on Demand Tenant Portal - FedRAMP"),
    ("2026-04-30 00:52","2026-04-30 02:10","Maintenance","Fortify on Demand API - FedRAMP"),
    ("2026-04-30 00:20","2026-04-30 01:48","Maintenance","Fortify on Demand Tenant Portal - EU"),
    ("2026-04-30 00:20","2026-04-30 01:48","Maintenance","Fortify on Demand API - EU"),
    ("2026-04-29 22:53","2026-04-30 00:06","Maintenance","Fortify on Demand Tenant Portal - EMEA"),
    ("2026-04-29 22:53","2026-04-30 00:06","Maintenance","Fortify on Demand API - EMEA"),
    ("2026-04-29 15:45","2026-04-29 20:18","Maintenance","Fortify on Demand Tenant Portal - APAC"),
    ("2026-04-29 15:45","2026-04-29 20:18","Maintenance","Fortify on Demand API - APAC"),
    ("2026-04-29 15:45","2026-04-29 20:18","Maintenance","Fortify on Demand Tenant Portal - SGP"),
    ("2026-04-29 15:45","2026-04-29 20:18","Maintenance","Fortify on Demand API - SGP"),
    ("2026-04-24 18:12","2026-04-24 22:14","Maintenance","Fortify on Demand Tenant Portal - EMEA"),
    ("2026-04-24 18:12","2026-04-24 22:14","Maintenance","Fortify on Demand API - EMEA"),
    ("2026-04-22 16:29","2026-05-04 16:21","Service Degradation","Fortify on Demand Tenant Portal - AMS"),
    ("2026-04-22 16:29","2026-05-04 16:21","Service Degradation","Fortify on Demand API - AMS"),
    ("2026-04-21 20:43","2026-04-22 16:30","Maintenance","Fortify on Demand Tenant Portal - EU"),
    ("2026-04-21 20:43","2026-04-22 16:30","Maintenance","Fortify on Demand API - EU"),
    ("2026-04-17 22:57","2026-04-20 22:21","Maintenance","Fortify on Demand Tenant Portal - AMS"),
    ("2026-04-17 22:57","2026-04-20 22:21","Maintenance","Fortify on Demand API - AMS"),
    ("2026-04-16 14:28","2026-04-16 14:38","Outage","Fortify on Demand Tenant Portal - EU"),
    ("2026-04-16 14:26","2026-04-16 14:36","Outage","Fortify on Demand API - EU"),
    ("2026-04-10 20:56","2026-04-10 22:32","Maintenance","SAST Aviator / ams-sast-aviator"),
    ("2026-04-09 21:04","2026-04-09 21:34","Maintenance","SAST Aviator / eu-sast-aviator"),
    ("2026-04-09 19:11","2026-04-09 19:13","Outage","SAST Aviator / eu-sast-aviator"),
    ("2026-04-09 18:04","2026-04-09 21:35","Maintenance","SAST Aviator / eu-sast-aviator"),
    ("2026-04-08 04:10","2026-04-08 04:12","Outage","Fortify on Demand API - FedRAMP"),
    ("2026-04-08 04:09","2026-04-08 04:12","Outage","Fortify on Demand Tenant Portal - FedRAMP"),
    ("2026-04-07 18:03","2026-04-07 19:21","Service Degradation","Fortify on Demand Tenant Portal - AMS"),
    ("2026-04-02 00:27","2026-04-02 01:17","Maintenance","Fortify on Demand Tenant Portal - FedRAMP"),
    ("2026-04-02 00:27","2026-04-02 01:17","Maintenance","Fortify on Demand API - FedRAMP"),
    # Mar 2026 (COMPLETE)
    ("2026-03-26 03:52","2026-03-26 07:15","Maintenance","Fortify on Demand Tenant Portal - AMS"),
    ("2026-03-26 03:52","2026-03-26 07:15","Maintenance","Fortify on Demand API - AMS"),
    ("2026-03-25 23:07","2026-03-26 01:37","Maintenance","Fortify on Demand Tenant Portal - EMEA"),
    ("2026-03-25 23:07","2026-03-26 01:37","Maintenance","Fortify on Demand API - EMEA"),
    ("2026-03-25 14:07","2026-03-25 16:10","Maintenance","Fortify on Demand Tenant Portal - APAC"),
    ("2026-03-25 14:07","2026-03-25 16:10","Maintenance","Fortify on Demand API - APAC"),
    ("2026-03-25 14:07","2026-03-25 16:10","Maintenance","Fortify on Demand Tenant Portal - SGP"),
    ("2026-03-25 14:07","2026-03-25 16:10","Maintenance","Fortify on Demand API - SGP"),
    ("2026-03-20 21:04","2026-03-20 22:34","Maintenance","SAST Aviator / ams-sast-aviator"),
    ("2026-03-20 17:44","2026-03-20 18:26","Maintenance","SAST Aviator / eu-sast-aviator"),
    ("2026-03-18 19:11","2026-03-18 20:50","Maintenance","Fortify on Demand Tenant Portal - EMEA"),
    ("2026-03-18 19:11","2026-03-18 20:50","Maintenance","Fortify on Demand API - EMEA"),
    ("2026-03-18 00:43","2026-03-18 00:46","Outage","SAST Aviator / ams-sast-aviator"),
    ("2026-03-17 22:16","2026-03-18 01:34","Maintenance","Fortify on Demand Tenant Portal - AMS"),
    ("2026-03-17 22:16","2026-03-18 01:34","Maintenance","Fortify on Demand API - AMS"),
    ("2026-03-17 19:46","2026-03-17 19:48","Outage","SAST Aviator / eu-sast-aviator"),
    ("2026-03-13 00:37","2026-03-13 00:41","Outage","SAST Aviator / ams-sast-aviator"),
    ("2026-03-11 23:50","2026-03-11 23:54","Outage","SAST Aviator / ams-sast-aviator"),
    ("2026-03-05 05:01","2026-03-05 07:45","Maintenance","Fortify on Demand Tenant Portal - AMS"),
    ("2026-03-05 05:01","2026-03-05 07:45","Maintenance","Fortify on Demand API - AMS"),
    ("2026-03-05 01:20","2026-03-05 02:45","Maintenance","Fortify on Demand Tenant Portal - FedRAMP"),
    ("2026-03-05 01:20","2026-03-05 02:45","Maintenance","Fortify on Demand API - FedRAMP"),
    ("2026-03-04 23:49","2026-03-05 01:16","Maintenance","Fortify on Demand Tenant Portal - EMEA"),
    ("2026-03-04 23:49","2026-03-05 01:16","Maintenance","Fortify on Demand API - EMEA"),
    ("2026-03-04 14:35","2026-03-04 16:10","Maintenance","Fortify on Demand Tenant Portal - APAC"),
    ("2026-03-04 14:35","2026-03-04 16:10","Maintenance","Fortify on Demand API - APAC"),
    ("2026-03-04 14:35","2026-03-04 16:10","Maintenance","Fortify on Demand Tenant Portal - SGP"),
    ("2026-03-04 14:35","2026-03-04 16:10","Maintenance","Fortify on Demand API - SGP"),
    ("2026-03-02 16:51","2026-03-02 17:02","Outage","Fortify on Demand Tenant Portal - FedRAMP"),
    ("2026-03-02 16:51","2026-03-02 16:56","Outage","Fortify on Demand API - FedRAMP"),
    ("2026-03-02 14:44","2026-03-02 15:15","Outage","Fortify on Demand Tenant Portal - FedRAMP"),
    ("2026-03-02 14:42","2026-03-02 14:44","Outage","Fortify on Demand API - FedRAMP"),
    ("2026-03-02 14:41","2026-03-02 14:42","Outage","Fortify on Demand Tenant Portal - FedRAMP"),
    # Feb 2026
    ("2026-02-26 16:39","2026-02-26 16:44","Outage","Fortify on Demand API - SGP"),
    ("2026-02-20 15:28","2026-02-20 18:55","Maintenance","Fortify on Demand Tenant Portal - APAC"),
    ("2026-02-20 15:28","2026-02-20 18:55","Maintenance","Fortify on Demand API - APAC"),
    ("2026-02-18 19:36","2026-02-18 22:15","Maintenance","Fortify on Demand Tenant Portal - AMS"),
    ("2026-02-18 19:36","2026-02-18 22:15","Maintenance","Fortify on Demand API - AMS"),
    ("2026-02-15 19:46","2026-02-15 19:48","Outage","SAST Aviator / eu-sast-aviator"),
    ("2026-02-14 22:07","2026-02-14 22:09","Outage","SAST Aviator / ams-sast-aviator"),
    ("2026-02-05 16:28","2026-02-05 21:10","Maintenance","Fortify on Demand Tenant Portal - SGP"),
    ("2026-02-05 16:28","2026-02-05 21:10","Maintenance","Fortify on Demand API - SGP"),
    ("2026-02-05 04:56","2026-02-05 07:03","Maintenance","Fortify on Demand Tenant Portal - AMS"),
    ("2026-02-05 04:56","2026-02-05 07:03","Maintenance","Fortify on Demand API - AMS"),
    ("2026-02-05 01:57","2026-02-05 03:35","Maintenance","Fortify on Demand Tenant Portal - FedRAMP"),
    ("2026-02-05 01:57","2026-02-05 03:35","Maintenance","Fortify on Demand API - FedRAMP"),
    ("2026-02-04 23:58","2026-02-05 01:26","Maintenance","Fortify on Demand Tenant Portal - EMEA"),
    ("2026-02-04 23:58","2026-02-05 01:26","Maintenance","Fortify on Demand API - EMEA"),
    # Jan-Feb bridge
    ("2026-01-30 19:08","2026-02-02 17:42","Maintenance","Fortify on Demand Tenant Portal - EMEA"),
    ("2026-01-30 19:08","2026-02-02 17:42","Maintenance","Fortify on Demand API - EMEA"),
    # Jan 2026
    ("2026-01-27 14:46","2026-01-27 14:47","Outage","Fortify on Demand API - FedRAMP"),
    ("2026-01-27 14:45","2026-01-27 14:46","Outage","Fortify on Demand Tenant Portal - FedRAMP"),
    ("2026-01-23 23:57","2026-01-25 02:32","Maintenance","Fortify on Demand Tenant Portal - AMS"),
    ("2026-01-23 23:57","2026-01-25 02:32","Maintenance","Fortify on Demand API - AMS"),
    ("2026-01-16 16:24","2026-01-20 03:26","Maintenance","SAST Aviator / eu-sast-aviator"),
    ("2026-01-16 15:14","2026-01-16 15:15","Outage","SAST Aviator / eu-sast-aviator"),
    ("2026-01-15 21:13","2026-01-16 15:03","Maintenance","SAST Aviator / ams-sast-aviator"),
    ("2026-01-15 04:24","2026-01-15 04:25","Outage","Fortify on Demand - Vulncat"),
    ("2026-01-10 15:08","2026-01-10 15:10","Outage","SAST Aviator / eu-sast-aviator"),
    ("2026-01-08 04:54","2026-01-08 07:14","Maintenance","Fortify on Demand Tenant Portal - AMS"),
    ("2026-01-08 04:54","2026-01-08 07:14","Maintenance","Fortify on Demand API - AMS"),
    ("2026-01-08 01:13","2026-01-08 03:30","Maintenance","Fortify on Demand Tenant Portal - FedRAMP"),
    ("2026-01-08 01:13","2026-01-08 03:30","Maintenance","Fortify on Demand API - FedRAMP"),
    ("2026-01-08 00:24","2026-01-08 01:02","Maintenance","Fortify on Demand Tenant Portal - EMEA"),
    ("2026-01-08 00:24","2026-01-08 01:02","Maintenance","Fortify on Demand API - EMEA"),
]

parsed = []
for s, e, typ, comp in raw_2026:
    sd = datetime.strptime(s, "%Y-%m-%d %H:%M")
    ed = datetime.strptime(e, "%Y-%m-%d %H:%M")
    dur = max((ed - sd).total_seconds() / 60, 0)
    parsed.append((sd, ed, dur, typ, comp))

# ------------------------------------------------------------------
# SCOPE OF THE OFFICIAL NUMBER (added 2026-09-16, work item 522)
# The calculation itself is unchanged. Only the set of components that
# feeds it is narrowed, and only from SCOPE_CUTOFF forward. Months before
# the cutoff are left exactly as previously published so that a report
# already in a client's hands still matches.
# ------------------------------------------------------------------
SCOPE_CUTOFF = "2026-08"
CORE_BUCKETS = {
    "FedRAMP Portal", "FedRAMP API",
    "AMS Portal", "AMS API",
    "EMEA Portal", "EMEA API",
    "APAC Portal", "APAC API",
    "SGP Portal", "SGP API",
    "EU Portal", "EU API",
}

def _early_bucket(component_name):
    # same mapping as resolve_bucket below, needed here before it is defined
    for key, bucket in {
        "Tenant Portal - FedRAMP": "FedRAMP Portal", "API - FedRAMP": "FedRAMP API",
        "Tenant Portal - AMS": "AMS Portal", "API - AMS": "AMS API",
        "Tenant Portal - EMEA": "EMEA Portal", "API - EMEA": "EMEA API",
        "Tenant Portal - APAC": "APAC Portal", "API - APAC": "APAC API",
        "Tenant Portal - SGP": "SGP Portal", "API - SGP": "SGP API",
        "Tenant Portal - EU": "EU Portal", "API - EU": "EU API",
        "eu-sast-aviator": "EU SAST Aviator", "ams-sast-aviator": "AMS SAST Aviator",
        "Debricked Fortify Integration": "Debricked Fortify Integration",
        "Vulncat": "Vulncat",
    }.items():
        if key in component_name:
            return bucket
    return component_name

def in_official_scope(sd, comp):
    if sd.strftime("%Y-%m") < SCOPE_CUTOFF:
        return True
    return _early_bucket(comp) in CORE_BUCKETS

# every outage, used by the Regional Breakout tab and the tracked-not-counted sections
outages_all = [(sd,ed,dur,typ,comp) for sd,ed,dur,typ,comp in parsed if typ == "Outage"]
# the subset that drives the official uptime number
outages_only = [t for t in outages_all if in_official_scope(t[0], t[4])]

# De-dup: group simultaneous outages (start +/- 1 min)
outages_sorted = sorted(outages_only, key=lambda x: x[0])
grouped = []
i = 0
while i < len(outages_sorted):
    sd, ed, dur, typ, comp = outages_sorted[i]
    g_comps = [comp]; g_dur = dur; g_ed = ed
    j = i + 1
    while j < len(outages_sorted):
        sd2, ed2, dur2, typ2, comp2 = outages_sorted[j]
        if abs((sd2 - sd).total_seconds()) <= 60:
            g_comps.append(comp2); g_dur = max(g_dur, dur2); g_ed = max(g_ed, ed2); j += 1
        else:
            break
    grouped.append({'start': sd, 'end': g_ed, 'duration': g_dur, 'components': g_comps})
    i = j

# Monthly/daily stats
daily = defaultdict(lambda: {'count': 0, 'minutes': 0})
monthly = defaultdict(lambda: {'count': 0, 'minutes': 0})
for inc in grouped:
    d = inc['start'].date()
    m = inc['start'].strftime("%Y-%m")
    daily[d]['count'] += 1
    daily[d]['minutes'] += inc['duration']
    monthly[m]['count'] += 1
    monthly[m]['minutes'] += inc['duration']

# Per-component outage minutes (no cross-component de-dup, for Regional Breakout tab)
# Bucket mapping: "contains" string -> bucket name
bucket_map = {
    "Tenant Portal - FedRAMP": "FedRAMP Portal",
    "API - FedRAMP": "FedRAMP API",
    "Tenant Portal - AMS": "AMS Portal",
    "API - AMS": "AMS API",
    "Tenant Portal - EMEA": "EMEA Portal",
    "API - EMEA": "EMEA API",
    "Tenant Portal - APAC": "APAC Portal",
    "API - APAC": "APAC API",
    "Tenant Portal - SGP": "SGP Portal",
    "API - SGP": "SGP API",
    "Tenant Portal - EU": "EU Portal",
    "API - EU": "EU API",
    "eu-sast-aviator": "EU SAST Aviator",
    "ams-sast-aviator": "AMS SAST Aviator",
    "Debricked Fortify Integration": "Debricked Fortify Integration",
    "Vulncat": "Vulncat",
}

def resolve_bucket(component_name):
    for key, bucket in bucket_map.items():
        if key in component_name:
            return bucket
    return component_name

comp_monthly_outage = defaultdict(lambda: defaultdict(float))
for sd, ed, dur, typ, comp in outages_all:
    m = sd.strftime("%Y-%m")
    bkt = resolve_bucket(comp)
    comp_monthly_outage[bkt][m] += dur

days_map = {1:31, 2:28, 3:31, 4:30, 5:31, 6:30, 7:31, 8:31, 9:30, 10:31, 11:30, 12:31}

def month_minutes(m_str):
    mo = int(m_str[5:])
    return days_map[mo] * 1440

# AMS leads as the anchor platform. FedRAMP sits last, it is the smallest tenant
# base and the one most likely to skew a quick scan down the column.
REGION_ORDER = [
    ("AMS",     "AMS Portal",     "AMS API"),
    ("EMEA",    "EMEA Portal",    "EMEA API"),
    ("APAC",    "APAC Portal",    "APAC API"),
    ("SGP",     "SGP Portal",     "SGP API"),
    ("EU",      "EU Portal",      "EU API"),
    ("FedRAMP", "FedRAMP Portal", "FedRAMP API"),
]

def region_outage_minutes(m_str, portal, api):
    """Outage minutes for one region in one month, de-duplicated the SAME way
    the Monthly Summary is. A Portal + API incident counts once, at the longer
    of the two durations. This is why this column ties to the summary above."""
    ev = []
    for sd, ed, dur, typ, comp in outages_all:
        if sd.strftime("%Y-%m") != m_str: continue
        if resolve_bucket(comp) not in (portal, api): continue
        ev.append((sd, dur))
    ev.sort()
    total, i = 0.0, 0
    while i < len(ev):
        sd, d = ev[i]; g = d; j = i + 1
        while j < len(ev) and abs((ev[j][0] - sd).total_seconds()) <= 60:
            g = max(g, ev[j][1]); j += 1
        total += g; i = j
    return total

def write_month_regional(ws, r, m_str):
    """Per-region uptime for one month, core services only.
    Ties directly to the Regional Breakout tab (same per-component method,
    no de-duplication), so a client who lands here sees his own region."""
    r += 1  # breathing room under the Monthly Summary
    tm = month_minutes(m_str)
    ws.cell(row=r, column=1, value="Regional Breakout for This Month (Core Services)").font = section_font
    r += 1
    for col, h in enumerate(["Region", "Portal Uptime", "API Uptime", "Outage Minutes"], 1):
        c = ws.cell(row=r, column=col, value=h)
        c.font = hdr_font_w; c.fill = hdr_fill; c.border = thin_border
        c.alignment = Alignment(horizontal="center")
    r += 1
    for region, portal, api in REGION_ORDER:
        pm = comp_monthly_outage.get(portal, {}).get(m_str, 0.0)
        am = comp_monthly_outage.get(api, {}).get(m_str, 0.0)
        ws.cell(row=r, column=1, value=region).font = body_font
        ws.cell(row=r, column=1).border = thin_border
        for col, mins in ((2, pm), (3, am)):
            up = 1 - (mins / tm)
            c = ws.cell(row=r, column=col, value=up)
            c.number_format = "0.0000%"; c.border = thin_border
            c.alignment = Alignment(horizontal="center")
            c.font = green_font if up >= 0.999 else body_font
        c = ws.cell(row=r, column=4, value=int(region_outage_minutes(m_str, portal, api)))
        c.font = body_font; c.border = thin_border
        c.alignment = Alignment(horizontal="center")
        r += 1
    ws.cell(row=r, column=1, value="Uptime percentages are per component and match the Regional Breakout tab. Outage Minutes is de-duplicated and adds up to the Monthly Summary above.").font = note_font
    return r + 2

def write_month_tracked(ws, r, m_str):
    """Add-on services: still reported, deliberately not in the official number."""
    tm = month_minutes(m_str)
    rows = []
    for bkt, months in comp_monthly_outage.items():
        if bkt in CORE_BUCKETS: continue
        mins = months.get(m_str, 0.0)
        if mins > 0: rows.append((bkt, mins))
    if not rows: return r
    rows.sort(key=lambda x: -x[1])
    ws.cell(row=r, column=1, value="Tracked, Not Counted Toward the Official Number").font = section_font
    r += 1
    ws.cell(row=r, column=1, value="Add-on and informational services. Reported in full here and on the Regional Breakout tab, excluded from the uptime figure above.").font = note_font
    r += 1
    for col, h in enumerate(["Service", "Outage Minutes", "Component Uptime"], 1):
        c = ws.cell(row=r, column=col, value=h)
        c.font = hdr_font_w; c.fill = hdr_fill; c.border = thin_border
        c.alignment = Alignment(horizontal="center")
    r += 1
    for bkt, mins in rows:
        ws.cell(row=r, column=1, value=bkt).font = body_font
        ws.cell(row=r, column=1).border = thin_border
        c = ws.cell(row=r, column=2, value=int(mins)); c.font = body_font
        c.border = thin_border; c.alignment = Alignment(horizontal="center")
        c = ws.cell(row=r, column=3, value=1 - (mins / tm)); c.font = body_font
        c.number_format = "0.0000%"; c.border = thin_border
        c.alignment = Alignment(horizontal="center")
        r += 1
    return r + 2

# ============================================================
# TAB 1: 2026 Executive Summary
# ============================================================
ws = wb.active
ws.title = "2026 Executive Summary"
ws.column_dimensions['A'].width = 42
ws.column_dimensions['B'].width = 16
ws.column_dimensions['C'].width = 18
ws.column_dimensions['D'].width = 18
ws.column_dimensions['E'].width = 20
ws.column_dimensions['F'].width = 10
ws.column_dimensions['G'].width = 85

row = 1
ws.cell(row=row, column=1, value="Fortify Service Uptime Report").font = title_font
row += 2
ws.cell(row=row, column=1, value="2026 Year-to-Date").font = section_font
row += 2

# Exec summary
ws.cell(row=row, column=1, value="Executive Summary").font = section_font
ws.cell(row=row, column=7, value="Key Observations").font = section_font
row += 2

# YTD stats (Jan + Feb + Mar + Apr all complete)
months_complete = ["2026-01", "2026-02", "2026-03", "2026-04", "2026-05", "2026-06", "2026-07", "2026-08", "2026-09", "2026-10", "2026-11"]
ytd_minutes = sum(month_minutes(m) for m in months_complete)
ytd_outage_min = sum(monthly.get(m, {'minutes':0})['minutes'] for m in months_complete)
ytd_outage_count = sum(monthly.get(m, {'count':0})['count'] for m in months_complete)
ytd_uptime = 1 - (ytd_outage_min / ytd_minutes)

ws.cell(row=row, column=1, value="Report Period: Calendar Year 2026").font = body_font
ws.cell(row=row, column=7, value=f"1. Jan: {monthly['2026-01']['count']} outages ({monthly['2026-01']['minutes']:.0f} min); Feb: {monthly['2026-02']['count']} ({monthly['2026-02']['minutes']:.0f} min); Mar: {monthly.get('2026-03',{'count':0})['count']} ({monthly.get('2026-03',{'minutes':0})['minutes']:.0f} min); Apr: {monthly.get('2026-04',{'count':0})['count']} ({monthly.get('2026-04',{'minutes':0})['minutes']:.0f} min); May: {monthly.get('2026-05',{'count':0})['count']} ({monthly.get('2026-05',{'minutes':0})['minutes']:.0f} min); Jun: {monthly.get('2026-06',{'count':0})['count']} ({monthly.get('2026-06',{'minutes':0})['minutes']:.0f} min); Jul: {monthly.get('2026-07',{'count':0})['count']} ({monthly.get('2026-07',{'minutes':0})['minutes']:.0f} min); Aug: {monthly.get('2026-08',{'count':0})['count']} ({monthly.get('2026-08',{'minutes':0})['minutes']:.0f} min); Sep: {monthly.get('2026-09',{'count':0})['count']} ({monthly.get('2026-09',{'minutes':0})['minutes']:.0f} min); Oct: {monthly.get('2026-10',{'count':0})['count']} ({monthly.get('2026-10',{'minutes':0})['minutes']:.0f} min); Nov: {monthly.get('2026-11',{'count':0})['count']} ({monthly.get('2026-11',{'minutes':0})['minutes']:.0f} min)").font = body_font
row += 1
ws.cell(row=row, column=1, value=f"Completed Months: January - November 2026").font = body_font
ws.cell(row=row, column=7, value=f"2. From August 2026 the official number covers core services only (Portal and API across FedRAMP, AMS, EMEA, APAC, SGP, EU). November closed with 2 core incidents (63 min, 99.8542% uptime): EMEA Portal/API Nov 9 (62 min) and FedRAMP Portal Nov 16 (1 min). EU maintenance Nov 20-23 and EMEA/AMS service degradation Nov 17-18 tracked but excluded. October closed with 0 core incidents, 100.0000% uptime.").font = body_font
row += 1
ws.cell(row=row, column=1, value=f"YTD Outages: {ytd_outage_count} incidents (completed months)").font = body_font
ws.cell(row=row, column=7, value="3. Add-on services (Vulncat, SAST Aviator, Debricked) are reported in full on the Regional Breakout tab and excluded from the official figure from August 2026 forward. Vulncat had extensive outage volume Nov 20-26 (hundreds of brief outages tracked but not counted). August and September also had significant Vulncat activity. No Vulncat outages recorded in October.").font = body_font
row += 1
ws.cell(row=row, column=1, value=f"YTD Outage Time: {ytd_outage_min:.0f} minutes ({ytd_outage_min/60:.2f} hours) (completed months)").font = body_font
ws.cell(row=row, column=7, value=f"4. YTD uptime of {ytd_uptime*100:.4f}% (Jan-Nov). November added 63 outage minutes, lowering the YTD figure slightly. August core downtime was driven by the Aug 29 FedRAMP Portal and API outage (105 min). Months before August 2026 are unchanged from versions previously issued.").font = body_font
row += 1
ws.cell(row=row, column=1, value=f"YTD Uptime: {ytd_uptime*100:.4f}% (completed months only)").font = body_font
ws.cell(row=row, column=7, value="5. Nov 2026 closed with 2 core outages: EMEA Portal and API Nov 9 (62 min) and FedRAMP Portal Nov 16 (1 min). EU maintenance Nov 20-23 and EMEA/AMS service degradation Nov 17-18 tracked but not counted. Oct 2026 had 0 core outages (100.0000%). Dec 2026 partial through Dec 16: core outages to date include EMEA Portal/API Dec 1, AMS Portal/API Dec 4 and Dec 14, and FedRAMP Portal/API Dec 10-11. EMEA service degradation Dec 10 tracked but not counted.").font = body_font
row += 2

# Monthly Summary Table
ws.cell(row=row, column=1, value="Monthly Uptime Summary").font = section_font
row += 1
for col, h in enumerate(["Month", "Outage Count", "Outage Minutes", "Outage Hours", "Uptime Percentage"], 1):
    c = ws.cell(row=row, column=col, value=h)
    c.font = hdr_font_w; c.fill = hdr_fill; c.border = thin_border; c.alignment = Alignment(horizontal="center")
row += 1

for m in ["2026-01","2026-02","2026-03","2026-04","2026-05","2026-06","2026-07","2026-08","2026-09","2026-10","2026-11","2026-12"]:
    stats = monthly.get(m, {'count':0, 'minutes':0})
    tm = month_minutes(m)
    is_future = m > "2026-12"
    is_partial = m == "2026-12"

    ws.cell(row=row, column=1, value=m).font = body_font
    ws.cell(row=row, column=1).border = thin_border

    if is_future:
        for col in range(2,6):
            ws.cell(row=row, column=col).font = note_font
            ws.cell(row=row, column=col).border = thin_border
        ws.cell(row=row, column=2, value="-").font = note_font
        ws.cell(row=row, column=3, value="-").font = note_font
        ws.cell(row=row, column=4, value="-").font = note_font
        ws.cell(row=row, column=5, value="-").font = note_font
    elif is_partial:
        partial_count = stats['count'] if stats['count'] > 0 else 0
        partial_min = int(stats['minutes'])
        partial_up = 1 - (stats['minutes']/tm) if stats['minutes'] > 0 else 1
        ws.cell(row=row, column=2, value=f"{partial_count}*").font = note_font
        ws.cell(row=row, column=2).border = thin_border
        ws.cell(row=row, column=3, value=f"{partial_min}*").font = note_font
        ws.cell(row=row, column=3).border = thin_border
        ws.cell(row=row, column=4, value=f"{round(stats['minutes']/60,2)}*").font = note_font
        ws.cell(row=row, column=4).border = thin_border
        ws.cell(row=row, column=5, value=partial_up).font = note_font
        ws.cell(row=row, column=5).number_format = "0.0000%"
        ws.cell(row=row, column=5).border = thin_border
    else:
        ws.cell(row=row, column=2, value=stats['count']).font = body_font
        ws.cell(row=row, column=2).border = thin_border
        ws.cell(row=row, column=3, value=int(stats['minutes'])).font = body_font
        ws.cell(row=row, column=3).border = thin_border
        ws.cell(row=row, column=4, value=round(stats['minutes']/60, 2)).font = body_font
        ws.cell(row=row, column=4).border = thin_border
        up = 1 - (stats['minutes']/tm) if stats['minutes'] > 0 else 1
        ws.cell(row=row, column=5, value=up).font = body_font
        ws.cell(row=row, column=5).number_format = "0.0000%"
        ws.cell(row=row, column=5).border = thin_border
    row += 1

# YTD Totals
ws.cell(row=row, column=1, value="YTD TOTAL").font = Font(name=FN, bold=True, size=11)
ws.cell(row=row, column=1).fill = light_fill; ws.cell(row=row, column=1).border = thin_border
ws.cell(row=row, column=2, value=ytd_outage_count).font = Font(name=FN, bold=True, size=11)
ws.cell(row=row, column=2).fill = light_fill; ws.cell(row=row, column=2).border = thin_border
ws.cell(row=row, column=3, value=int(ytd_outage_min)).font = Font(name=FN, bold=True, size=11)
ws.cell(row=row, column=3).fill = light_fill; ws.cell(row=row, column=3).border = thin_border
ws.cell(row=row, column=4, value=round(ytd_outage_min/60, 2)).font = Font(name=FN, bold=True, size=11)
ws.cell(row=row, column=4).fill = light_fill; ws.cell(row=row, column=4).border = thin_border
ws.cell(row=row, column=5, value=ytd_uptime).font = Font(name=FN, bold=True, size=11, color="006100")
ws.cell(row=row, column=5).number_format = "0.0000%"
ws.cell(row=row, column=5).fill = light_fill; ws.cell(row=row, column=5).border = thin_border
row += 1
ws.cell(row=row, column=1, value="* December 2026 is in progress. Will be finalized after December 31, 2026.").font = note_font
row += 2

# SLA block
ws.cell(row=row, column=1, value="2026 Availability Summary (Completed Months: Jan - Nov)").font = section_font
row += 2
avg_dur = ytd_outage_min / max(ytd_outage_count, 1)
sla = [
    f"Total Period Minutes (completed): {ytd_minutes:,}",
    f"Total Outage Minutes: {ytd_outage_min:.0f}",
    f"Uptime Minutes: {ytd_minutes - ytd_outage_min:,.0f}",
    f"Uptime Percentage: {ytd_uptime*100:.4f}%",
    f"Outage Count: {ytd_outage_count} incidents",
    f"Average Outage Duration: {avg_dur:.2f} minutes",
]
for line in sla:
    ws.cell(row=row, column=1, value=line).font = body_font
    row += 1
row += 1
ws.cell(row=row, column=1, value="Scope: from August 2026 forward this figure covers core services only, the Tenant Portal and API across all regions.").font = note_font
row += 1
ws.cell(row=row, column=1, value="Add-on services (Vulncat, Debricked, SAST Aviator) remain reported on the Regional Breakout tab and do not roll into this figure. Months before August 2026 are unchanged from the versions previously issued.").font = note_font
row += 1


# ============================================================
# TAB 2: Regional Breakout (per-component uptime)
# ============================================================
ws_rb = wb.create_sheet("Regional Breakout")
ws_rb.column_dimensions['A'].width = 30

all_months = ["2026-01","2026-02","2026-03","2026-04","2026-05","2026-06",
              "2026-07","2026-08","2026-09","2026-10","2026-11","2026-12"]
month_labels = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"]
# Completed months for YTD (same as exec summary)
ytd_months = months_complete

rb_row = 1
ws_rb.cell(row=rb_row, column=1, value="Regional Breakout: Per-Component Uptime").font = title_font
rb_row += 2

def write_rb_section(start_row, section_title, components):
    """Write a section of the Regional Breakout tab. Returns next available row."""
    r = start_row
    ws_rb.cell(row=r, column=1, value=section_title).font = section_font
    r += 1

    # Header row: Component | Jan | Feb | ... | Dec | YTD
    headers = ["Component"] + month_labels + ["YTD"]
    for ci, h in enumerate(headers):
        c = ws_rb.cell(row=r, column=ci + 1, value=h)
        c.font = hdr_font_w
        c.fill = hdr_fill
        c.border = thin_border
        c.alignment = Alignment(horizontal="center")
    # Set month column widths
    for ci in range(2, 15):
        ws_rb.column_dimensions[get_column_letter(ci)].width = 10
    r += 1

    for comp_name in components:
        ws_rb.cell(row=r, column=1, value=comp_name).font = body_font
        ws_rb.cell(row=r, column=1).border = thin_border

        ytd_outage = 0.0
        ytd_total = 0.0

        for mi, m_str in enumerate(all_months):
            col = mi + 2
            is_future = m_str > "2026-12"
            is_partial = m_str == "2026-12"
            tm = month_minutes(m_str)
            outage_min = comp_monthly_outage[comp_name].get(m_str, 0.0)

            if is_future:
                ws_rb.cell(row=r, column=col, value="-").font = note_font
                ws_rb.cell(row=r, column=col).border = thin_border
                ws_rb.cell(row=r, column=col).alignment = Alignment(horizontal="center")
            else:
                up = 1 - (outage_min / tm) if tm > 0 else 1
                cell = ws_rb.cell(row=r, column=col, value=up)
                cell.number_format = "0.0000%"
                cell.border = thin_border
                cell.alignment = Alignment(horizontal="center")
                if is_partial:
                    cell.font = note_font
                elif up >= 0.999:
                    cell.font = green_font
                else:
                    cell.font = body_font

            # Accumulate YTD from completed months only
            if m_str in ytd_months:
                ytd_outage += outage_min
                ytd_total += tm

        # YTD column (col 14)
        if ytd_total > 0:
            ytd_up = 1 - (ytd_outage / ytd_total)
            ytd_cell = ws_rb.cell(row=r, column=14, value=ytd_up)
            ytd_cell.number_format = "0.0000%"
            ytd_cell.border = thin_border
            ytd_cell.alignment = Alignment(horizontal="center")
            if ytd_up >= 0.999:
                ytd_cell.font = green_font
            else:
                ytd_cell.font = body_font
        else:
            ws_rb.cell(row=r, column=14, value="-").font = note_font
            ws_rb.cell(row=r, column=14).border = thin_border

        r += 1
    return r + 1  # blank row after section

core_services = [
    "AMS Portal", "AMS API",
    "EMEA Portal", "EMEA API",
    "APAC Portal", "APAC API",
    "SGP Portal", "SGP API",
    "EU Portal", "EU API",
    "FedRAMP Portal", "FedRAMP API",
]
sast_aviator = ["AMS SAST Aviator", "EU SAST Aviator"]
other_services = ["Debricked Fortify Integration", "Vulncat"]

def write_rb_divider(r, text):
    """Full-width banner separating the official number from tracked-only services."""
    c = ws_rb.cell(row=r, column=1, value=text)
    c.font = Font(name=FN, size=11, bold=True)
    c.alignment = Alignment(horizontal="center")
    for ci in range(1, 15):
        ws_rb.cell(row=r, column=ci).border = thin_border
    ws_rb.merge_cells(start_row=r, start_column=1, end_row=r, end_column=14)
    return r + 2

rb_row = write_rb_section(rb_row, "Core Services", core_services)
rb_row = write_rb_divider(rb_row, "Tracked for visibility. Everything below this line is reported but is NOT included in the official uptime figure, from August 2026 forward.")
rb_row = write_rb_section(rb_row, "SAST Aviator", sast_aviator)
rb_row = write_rb_section(rb_row, "Other Services", other_services)

# Footer note
ws_rb.cell(row=rb_row, column=1, value="* December 2026 is in progress. Partial data shown in italics.").font = note_font
rb_row += 1
ws_rb.cell(row=rb_row, column=1, value="Uptime = (total_month_minutes - outage_minutes) / total_month_minutes. Only Outage events counted. No cross-component de-duplication.").font = note_font
rb_row += 1
ws_rb.cell(row=rb_row, column=1, value="Core Services are the customer-facing Tenant Portal and API in each region. They are the only components in the official uptime figure from August 2026 forward.").font = note_font
rb_row += 1
ws_rb.cell(row=rb_row, column=1, value="SAST Aviator, Debricked and Vulncat are add-on services. They are tracked here in full for visibility and trending, and an outage in one of them does not move the official number.").font = note_font

# ============================================================
# TAB 3: Jan 2026 (detail tab - unchanged)
# ============================================================
ws_jan = wb.create_sheet("Jan 2026")
ws_jan.column_dimensions['A'].width = 42
ws_jan.column_dimensions['B'].width = 16
ws_jan.column_dimensions['C'].width = 18
ws_jan.column_dimensions['D'].width = 18
ws_jan.column_dimensions['E'].width = 18
ws_jan.column_dimensions['G'].width = 85

r = 1
ws_jan.cell(row=r, column=1, value="January 2026 - Monthly Detail").font = title_font
r += 2

jan_min = 44640
jan_stats = monthly.get("2026-01", {'count':0,'minutes':0})
jan_up = 1 - (jan_stats['minutes'] / jan_min)

ws_jan.cell(row=r, column=1, value="Monthly Summary").font = section_font
r += 2
for label, val in [("Period:", "January 1 - 31, 2026"), ("Total Minutes:", f"{jan_min:,}"), ("Outage Count:", str(jan_stats['count'])), ("Outage Minutes:", str(int(jan_stats['minutes']))), ("Uptime %:", f"{jan_up*100:.4f}%")]:
    ws_jan.cell(row=r, column=1, value=label).font = section_font
    ws_jan.cell(row=r, column=2, value=val).font = body_font
    r += 1
r += 1

ws_jan.cell(row=r, column=1, value="Daily Outage Report").font = section_font
r += 1
for col, h in enumerate(["Date", "Outage Count", "Outage Minutes", "Uptime Percentage"], 1):
    c = ws_jan.cell(row=r, column=col, value=h)
    c.font = hdr_font_w; c.fill = hdr_fill; c.border = thin_border; c.alignment = Alignment(horizontal="center")
r += 1

jan_daily = {d: s for d, s in daily.items() if d.month == 1 and d.year == 2026}
for d, stats in sorted(jan_daily.items(), key=lambda x: -x[1]['minutes']):
    ws_jan.cell(row=r, column=1, value=datetime(d.year, d.month, d.day)).font = body_font
    ws_jan.cell(row=r, column=1).number_format = "mm-dd-yy"
    ws_jan.cell(row=r, column=1).border = thin_border
    ws_jan.cell(row=r, column=2, value=stats['count']).font = body_font
    ws_jan.cell(row=r, column=2).border = thin_border
    ws_jan.cell(row=r, column=3, value=int(stats['minutes'])).font = body_font
    ws_jan.cell(row=r, column=3).border = thin_border
    ws_jan.cell(row=r, column=4, value=1 - (stats['minutes']/1440)).font = body_font
    ws_jan.cell(row=r, column=4).number_format = "0.00%"
    ws_jan.cell(row=r, column=4).border = thin_border
    r += 1
r += 1
ws_jan.cell(row=r, column=1, value="Daily uptime is measured against that day alone (1,440 minutes), not the full month, which is why it reads lower than the Uptime % above.").font = note_font
r += 1
ws_jan.cell(row=r, column=1, value="It is a combined figure across every service included in that month's figure. The Monthly Summary at the top of this tab is the official number.").font = note_font
r += 2

ws_jan.cell(row=r, column=1, value="Services Affected").font = section_font
r += 2
jan_svcs = set()
for inc in grouped:
    if inc['start'].month == 1 and inc['start'].year == 2026:
        for c in inc['components']: jan_svcs.add(c)
for svc in sorted(jan_svcs):
    ws_jan.cell(row=r, column=1, value=svc).font = body_font
    r += 1
r += 2

ws_jan.cell(row=r, column=1, value="Detailed Incidents").font = section_font
r += 2
jan_incs = sorted([inc for inc in grouped if inc['start'].month == 1 and inc['start'].year == 2026], key=lambda x: -x['duration'])
for idx, inc in enumerate(jan_incs, 1):
    comps = inc['components']
    dur = inc['duration']
    date_fmt = inc['start'].strftime("%B %d, %Y")
    start_fmt = inc['start'].strftime("%-I:%M %p GMT")
    end_fmt = inc['end'].strftime("%-I:%M %p GMT")
    if len(comps) > 1:
        title = f"{idx}. {date_fmt} - Multiple Outages ({dur:.0f} minutes total)"
    else:
        title = f"{idx}. {date_fmt} - Outage ({dur:.0f} minute{'s' if dur != 1 else ''})"
    ws_jan.cell(row=r, column=1, value=title).font = section_font
    r += 2
    if len(comps) > 1:
        for ci, c in enumerate(comps, 1):
            ws_jan.cell(row=r, column=1, value=f"Service {ci}: {c}").font = body_font
            r += 1
    else:
        ws_jan.cell(row=r, column=1, value=f"Service: {comps[0]}").font = body_font
        r += 1
    ws_jan.cell(row=r, column=1, value=f"Time: {start_fmt}-{end_fmt}").font = body_font
    r += 1
    ws_jan.cell(row=r, column=1, value="Impact: Brief service disruption").font = body_font
    r += 2

# ============================================================
# TAB 4: Feb 2026 (FINALIZED - complete month)
# ============================================================
ws_feb = wb.create_sheet("Feb 2026")
ws_feb.column_dimensions['A'].width = 42
ws_feb.column_dimensions['B'].width = 16
ws_feb.column_dimensions['C'].width = 18
ws_feb.column_dimensions['D'].width = 18
ws_feb.column_dimensions['E'].width = 18
ws_feb.column_dimensions['G'].width = 85

r = 1
ws_feb.cell(row=r, column=1, value="February 2026 - Monthly Detail").font = title_font
r += 2

feb_min = 40320
feb_stats = monthly.get("2026-02", {'count':0,'minutes':0})
feb_up = 1 - (feb_stats['minutes'] / feb_min)

ws_feb.cell(row=r, column=1, value="Monthly Summary").font = section_font
r += 2
for label, val in [("Period:", "February 1 - 28, 2026"), ("Total Minutes:", f"{feb_min:,}"), ("Outage Count:", str(feb_stats['count'])), ("Outage Minutes:", str(int(feb_stats['minutes']))), ("Uptime %:", f"{feb_up*100:.4f}%")]:
    ws_feb.cell(row=r, column=1, value=label).font = section_font
    ws_feb.cell(row=r, column=2, value=val).font = body_font
    r += 1
r += 1

# Daily table
ws_feb.cell(row=r, column=1, value="Daily Outage Report").font = section_font
r += 1
for col, h in enumerate(["Date", "Outage Count", "Outage Minutes", "Uptime Percentage"], 1):
    c = ws_feb.cell(row=r, column=col, value=h)
    c.font = hdr_font_w; c.fill = hdr_fill; c.border = thin_border; c.alignment = Alignment(horizontal="center")
r += 1

feb_daily = {d: s for d, s in daily.items() if d.month == 2 and d.year == 2026}
for d, stats in sorted(feb_daily.items(), key=lambda x: -x[1]['minutes']):
    ws_feb.cell(row=r, column=1, value=datetime(d.year, d.month, d.day)).font = body_font
    ws_feb.cell(row=r, column=1).number_format = "mm-dd-yy"
    ws_feb.cell(row=r, column=1).border = thin_border
    ws_feb.cell(row=r, column=2, value=stats['count']).font = body_font
    ws_feb.cell(row=r, column=2).border = thin_border
    ws_feb.cell(row=r, column=3, value=int(stats['minutes'])).font = body_font
    ws_feb.cell(row=r, column=3).border = thin_border
    ws_feb.cell(row=r, column=4, value=1 - (stats['minutes']/1440)).font = body_font
    ws_feb.cell(row=r, column=4).number_format = "0.00%"
    ws_feb.cell(row=r, column=4).border = thin_border
    r += 1
r += 1
ws_feb.cell(row=r, column=1, value="Daily uptime is measured against that day alone (1,440 minutes), not the full month, which is why it reads lower than the Uptime % above.").font = note_font
r += 1
ws_feb.cell(row=r, column=1, value="It is a combined figure across every service included in that month's figure. The Monthly Summary at the top of this tab is the official number.").font = note_font
r += 2

# Service distribution
ws_feb.cell(row=r, column=1, value="Services Affected").font = section_font
r += 2
feb_svcs = set()
for inc in grouped:
    if inc['start'].month == 2 and inc['start'].year == 2026:
        for c in inc['components']: feb_svcs.add(c)
for svc in sorted(feb_svcs):
    ws_feb.cell(row=r, column=1, value=svc).font = body_font
    r += 1
r += 2

# Detailed incidents
ws_feb.cell(row=r, column=1, value="Detailed Incidents").font = section_font
r += 2
feb_incs = sorted([inc for inc in grouped if inc['start'].month == 2 and inc['start'].year == 2026], key=lambda x: -x['duration'])
for idx, inc in enumerate(feb_incs, 1):
    comps = inc['components']
    dur = inc['duration']
    date_fmt = inc['start'].strftime("%B %d, %Y")
    start_fmt = inc['start'].strftime("%-I:%M %p GMT")
    end_fmt = inc['end'].strftime("%-I:%M %p GMT")
    if len(comps) > 1:
        title = f"{idx}. {date_fmt} - Multiple Outages ({dur:.0f} minutes total)"
    else:
        title = f"{idx}. {date_fmt} - Outage ({dur:.0f} minute{'s' if dur != 1 else ''})"
    ws_feb.cell(row=r, column=1, value=title).font = section_font
    r += 2
    if len(comps) > 1:
        for ci, c in enumerate(comps, 1):
            ws_feb.cell(row=r, column=1, value=f"Service {ci}: {c}").font = body_font
            r += 1
    else:
        ws_feb.cell(row=r, column=1, value=f"Service: {comps[0]}").font = body_font
        r += 1
    ws_feb.cell(row=r, column=1, value=f"Time: {start_fmt}-{end_fmt}").font = body_font
    r += 1
    ws_feb.cell(row=r, column=1, value="Impact: Brief service disruption").font = body_font
    r += 2

# ============================================================
# TAB 5: Mar 2026 (FINALIZED - complete month)
# ============================================================
ws_mar = wb.create_sheet("Mar 2026")
ws_mar.column_dimensions['A'].width = 42
ws_mar.column_dimensions['B'].width = 16
ws_mar.column_dimensions['C'].width = 18
ws_mar.column_dimensions['D'].width = 18
ws_mar.column_dimensions['E'].width = 18
ws_mar.column_dimensions['G'].width = 85

r = 1
ws_mar.cell(row=r, column=1, value="March 2026 - Monthly Detail").font = title_font
r += 2

mar_min = 44640
mar_stats = monthly.get("2026-03", {'count':0,'minutes':0})
mar_up = 1 - (mar_stats['minutes'] / mar_min) if mar_stats['minutes'] > 0 else 1

ws_mar.cell(row=r, column=1, value="Monthly Summary").font = section_font
r += 2
for label, val in [
    ("Period:", "March 1 - 31, 2026"),
    ("Total Minutes:", f"{mar_min:,}"),
    ("Outage Count:", str(mar_stats['count'])),
    ("Outage Minutes:", str(int(mar_stats['minutes']))),
    ("Uptime %:", f"{mar_up*100:.4f}%"),
]:
    ws_mar.cell(row=r, column=1, value=label).font = section_font
    ws_mar.cell(row=r, column=2, value=val).font = body_font
    r += 1
r += 1

ws_mar.cell(row=r, column=1, value="Daily Outage Report").font = section_font
r += 1
for col, h in enumerate(["Date", "Outage Count", "Outage Minutes", "Uptime Percentage"], 1):
    c = ws_mar.cell(row=r, column=col, value=h)
    c.font = hdr_font_w; c.fill = hdr_fill; c.border = thin_border; c.alignment = Alignment(horizontal="center")
r += 1

mar_daily = {d: s for d, s in daily.items() if d.month == 3 and d.year == 2026}
for d, stats in sorted(mar_daily.items(), key=lambda x: -x[1]['minutes']):
    ws_mar.cell(row=r, column=1, value=datetime(d.year, d.month, d.day)).font = body_font
    ws_mar.cell(row=r, column=1).number_format = "mm-dd-yy"
    ws_mar.cell(row=r, column=1).border = thin_border
    ws_mar.cell(row=r, column=2, value=stats['count']).font = body_font
    ws_mar.cell(row=r, column=2).border = thin_border
    ws_mar.cell(row=r, column=3, value=int(stats['minutes'])).font = body_font
    ws_mar.cell(row=r, column=3).border = thin_border
    ws_mar.cell(row=r, column=4, value=1 - (stats['minutes']/1440)).font = body_font
    ws_mar.cell(row=r, column=4).number_format = "0.00%"
    ws_mar.cell(row=r, column=4).border = thin_border
    r += 1
r += 1
ws_mar.cell(row=r, column=1, value="Daily uptime is measured against that day alone (1,440 minutes), not the full month, which is why it reads lower than the Uptime % above.").font = note_font
r += 1
ws_mar.cell(row=r, column=1, value="It is a combined figure across every service included in that month's figure. The Monthly Summary at the top of this tab is the official number.").font = note_font
r += 2

ws_mar.cell(row=r, column=1, value="Services Affected").font = section_font
r += 2
mar_svcs = set()
for inc in grouped:
    if inc['start'].month == 3 and inc['start'].year == 2026:
        for c in inc['components']: mar_svcs.add(c)
for svc in sorted(mar_svcs):
    ws_mar.cell(row=r, column=1, value=svc).font = body_font
    r += 1
r += 2

ws_mar.cell(row=r, column=1, value="Detailed Incidents").font = section_font
r += 2
mar_incs = sorted([inc for inc in grouped if inc['start'].month == 3 and inc['start'].year == 2026], key=lambda x: -x['duration'])
for idx, inc in enumerate(mar_incs, 1):
    comps = inc['components']
    dur = inc['duration']
    date_fmt = inc['start'].strftime("%B %d, %Y")
    start_fmt = inc['start'].strftime("%-I:%M %p GMT")
    end_fmt = inc['end'].strftime("%-I:%M %p GMT")
    if len(comps) > 1:
        title = f"{idx}. {date_fmt} - Multiple Outages ({dur:.0f} minutes total)"
    else:
        title = f"{idx}. {date_fmt} - Outage ({dur:.0f} minute{'s' if dur != 1 else ''})"
    ws_mar.cell(row=r, column=1, value=title).font = section_font
    r += 2
    if len(comps) > 1:
        for ci, c in enumerate(comps, 1):
            ws_mar.cell(row=r, column=1, value=f"Service {ci}: {c}").font = body_font
            r += 1
    else:
        ws_mar.cell(row=r, column=1, value=f"Service: {comps[0]}").font = body_font
        r += 1
    ws_mar.cell(row=r, column=1, value=f"Time: {start_fmt}-{end_fmt}").font = body_font
    r += 1
    ws_mar.cell(row=r, column=1, value="Impact: Brief service disruption").font = body_font
    r += 2

# ============================================================
# TAB 6: Apr 2026 (FINALIZED - complete month)
# ============================================================
ws_apr = wb.create_sheet("Apr 2026")
ws_apr.column_dimensions['A'].width = 42
ws_apr.column_dimensions['B'].width = 16
ws_apr.column_dimensions['C'].width = 18
ws_apr.column_dimensions['D'].width = 18
ws_apr.column_dimensions['E'].width = 18
ws_apr.column_dimensions['G'].width = 85

r = 1
ws_apr.cell(row=r, column=1, value="April 2026 - Monthly Detail").font = title_font
r += 2

apr_min = 43200
apr_stats = monthly.get("2026-04", {'count':0,'minutes':0})
apr_up = 1 - (apr_stats['minutes'] / apr_min) if apr_stats['minutes'] > 0 else 1

ws_apr.cell(row=r, column=1, value="Monthly Summary").font = section_font
r += 2
for label, val in [
    ("Period:", "April 1 - 30, 2026"),
    ("Total Minutes:", f"{apr_min:,}"),
    ("Outage Count:", str(apr_stats['count'])),
    ("Outage Minutes:", str(int(apr_stats['minutes']))),
    ("Uptime %:", f"{apr_up*100:.4f}%"),
]:
    ws_apr.cell(row=r, column=1, value=label).font = section_font
    ws_apr.cell(row=r, column=2, value=val).font = body_font
    r += 1
r += 1

ws_apr.cell(row=r, column=1, value="Daily Outage Report").font = section_font
r += 1
for col, h in enumerate(["Date", "Outage Count", "Outage Minutes", "Uptime Percentage"], 1):
    c = ws_apr.cell(row=r, column=col, value=h)
    c.font = hdr_font_w; c.fill = hdr_fill; c.border = thin_border; c.alignment = Alignment(horizontal="center")
r += 1

apr_daily = {d: s for d, s in daily.items() if d.month == 4 and d.year == 2026}
for d, stats in sorted(apr_daily.items(), key=lambda x: -x[1]['minutes']):
    ws_apr.cell(row=r, column=1, value=datetime(d.year, d.month, d.day)).font = body_font
    ws_apr.cell(row=r, column=1).number_format = "mm-dd-yy"
    ws_apr.cell(row=r, column=1).border = thin_border
    ws_apr.cell(row=r, column=2, value=stats['count']).font = body_font
    ws_apr.cell(row=r, column=2).border = thin_border
    ws_apr.cell(row=r, column=3, value=int(stats['minutes'])).font = body_font
    ws_apr.cell(row=r, column=3).border = thin_border
    ws_apr.cell(row=r, column=4, value=1 - (stats['minutes']/1440)).font = body_font
    ws_apr.cell(row=r, column=4).number_format = "0.00%"
    ws_apr.cell(row=r, column=4).border = thin_border
    r += 1
r += 1
ws_apr.cell(row=r, column=1, value="Daily uptime is measured against that day alone (1,440 minutes), not the full month, which is why it reads lower than the Uptime % above.").font = note_font
r += 1
ws_apr.cell(row=r, column=1, value="It is a combined figure across every service included in that month's figure. The Monthly Summary at the top of this tab is the official number.").font = note_font
r += 2

ws_apr.cell(row=r, column=1, value="Services Affected").font = section_font
r += 2
apr_svcs = set()
for inc in grouped:
    if inc['start'].month == 4 and inc['start'].year == 2026:
        for c in inc['components']: apr_svcs.add(c)
for svc in sorted(apr_svcs):
    ws_apr.cell(row=r, column=1, value=svc).font = body_font
    r += 1
r += 2

ws_apr.cell(row=r, column=1, value="Detailed Incidents").font = section_font
r += 2
apr_incs = sorted([inc for inc in grouped if inc['start'].month == 4 and inc['start'].year == 2026], key=lambda x: -x['duration'])
for idx, inc in enumerate(apr_incs, 1):
    comps = inc['components']
    dur = inc['duration']
    date_fmt = inc['start'].strftime("%B %d, %Y")
    start_fmt = inc['start'].strftime("%-I:%M %p GMT")
    end_fmt = inc['end'].strftime("%-I:%M %p GMT")
    if len(comps) > 1:
        title = f"{idx}. {date_fmt} - Multiple Outages ({dur:.0f} minutes total)"
    else:
        title = f"{idx}. {date_fmt} - Outage ({dur:.0f} minute{'s' if dur != 1 else ''})"
    ws_apr.cell(row=r, column=1, value=title).font = section_font
    r += 2
    if len(comps) > 1:
        for ci, c in enumerate(comps, 1):
            ws_apr.cell(row=r, column=1, value=f"Service {ci}: {c}").font = body_font
            r += 1
    else:
        ws_apr.cell(row=r, column=1, value=f"Service: {comps[0]}").font = body_font
        r += 1
    ws_apr.cell(row=r, column=1, value=f"Time: {start_fmt}-{end_fmt}").font = body_font
    r += 1
    ws_apr.cell(row=r, column=1, value="Impact: Brief service disruption").font = body_font
    r += 2

# ============================================================
# TAB 7: May 2026 (stub - in progress)
# ============================================================
ws_may = wb.create_sheet("May 2026")
ws_may.column_dimensions['A'].width = 42
ws_may.column_dimensions['B'].width = 16
ws_may.column_dimensions['C'].width = 18
ws_may.column_dimensions['D'].width = 18
ws_may.column_dimensions['E'].width = 18
ws_may.column_dimensions['G'].width = 85

r = 1
ws_may.cell(row=r, column=1, value="May 2026 - Monthly Detail").font = title_font
r += 2

may_min = 44640
may_stats = monthly.get("2026-05", {'count':0,'minutes':0})
may_up = 1 - (may_stats['minutes'] / may_min) if may_stats['minutes'] > 0 else 1

ws_may.cell(row=r, column=1, value="Monthly Summary").font = section_font
r += 2
for label, val in [
    ("Period:", "May 1 - 31, 2026"),
    ("Total Minutes:", f"{may_min:,}"),
    ("Outage Count:", str(may_stats['count'])),
    ("Outage Minutes:", str(int(may_stats['minutes']))),
    ("Uptime %:", f"{may_up*100:.4f}%"),
]:
    ws_may.cell(row=r, column=1, value=label).font = section_font
    ws_may.cell(row=r, column=2, value=val).font = body_font
    r += 1
r += 1

ws_may.cell(row=r, column=1, value="Daily Outage Report").font = section_font
r += 1
for col, h in enumerate(["Date", "Outage Count", "Outage Minutes", "Uptime Percentage"], 1):
    c = ws_may.cell(row=r, column=col, value=h)
    c.font = hdr_font_w; c.fill = hdr_fill; c.border = thin_border; c.alignment = Alignment(horizontal="center")
r += 1

may_daily = {d: s for d, s in daily.items() if d.month == 5 and d.year == 2026}
for d, stats in sorted(may_daily.items(), key=lambda x: -x[1]['minutes']):
    ws_may.cell(row=r, column=1, value=datetime(d.year, d.month, d.day)).font = body_font
    ws_may.cell(row=r, column=1).number_format = "mm-dd-yy"
    ws_may.cell(row=r, column=1).border = thin_border
    ws_may.cell(row=r, column=2, value=stats['count']).font = body_font
    ws_may.cell(row=r, column=2).border = thin_border
    ws_may.cell(row=r, column=3, value=int(stats['minutes'])).font = body_font
    ws_may.cell(row=r, column=3).border = thin_border
    ws_may.cell(row=r, column=4, value=1 - (stats['minutes']/1440)).font = body_font
    ws_may.cell(row=r, column=4).number_format = "0.00%"
    ws_may.cell(row=r, column=4).border = thin_border
    r += 1
r += 1
ws_may.cell(row=r, column=1, value="Daily uptime is measured against that day alone (1,440 minutes), not the full month, which is why it reads lower than the Uptime % above.").font = note_font
r += 1
ws_may.cell(row=r, column=1, value="It is a combined figure across every service included in that month's figure. The Monthly Summary at the top of this tab is the official number.").font = note_font
r += 2

ws_may.cell(row=r, column=1, value="Services Affected").font = section_font
r += 2
may_svcs = set()
for inc in grouped:
    if inc['start'].month == 5 and inc['start'].year == 2026:
        for c in inc['components']: may_svcs.add(c)
for svc in sorted(may_svcs):
    ws_may.cell(row=r, column=1, value=svc).font = body_font
    r += 1
r += 2

ws_may.cell(row=r, column=1, value="Detailed Incidents").font = section_font
r += 2
may_incs = sorted([inc for inc in grouped if inc['start'].month == 5 and inc['start'].year == 2026], key=lambda x: -x['duration'])
for idx, inc in enumerate(may_incs, 1):
    comps = inc['components']
    dur = inc['duration']
    date_fmt = inc['start'].strftime("%B %d, %Y")
    start_fmt = inc['start'].strftime("%-I:%M %p GMT")
    end_fmt = inc['end'].strftime("%-I:%M %p GMT")
    if len(comps) > 1:
        title = f"{idx}. {date_fmt} - Multiple Outages ({dur:.0f} minutes total)"
    else:
        title = f"{idx}. {date_fmt} - Outage ({dur:.0f} minute{'s' if dur != 1 else ''})"
    ws_may.cell(row=r, column=1, value=title).font = section_font
    r += 2
    if len(comps) > 1:
        for ci, c in enumerate(comps, 1):
            ws_may.cell(row=r, column=1, value=f"Service {ci}: {c}").font = body_font
            r += 1
    else:
        ws_may.cell(row=r, column=1, value=f"Service: {comps[0]}").font = body_font
        r += 1
    ws_may.cell(row=r, column=1, value=f"Time: {start_fmt}-{end_fmt}").font = body_font
    r += 1
    ws_may.cell(row=r, column=1, value="Impact: Brief service disruption").font = body_font
    r += 2

# ============================================================
# TAB 8: Jun 2026 (FINALIZED - complete month)
# ============================================================
ws_jun = wb.create_sheet("Jun 2026")
ws_jun.column_dimensions['A'].width = 42
ws_jun.column_dimensions['B'].width = 16
ws_jun.column_dimensions['C'].width = 18
ws_jun.column_dimensions['D'].width = 18
ws_jun.column_dimensions['E'].width = 18
ws_jun.column_dimensions['G'].width = 85

r = 1
ws_jun.cell(row=r, column=1, value="June 2026 - Monthly Detail").font = title_font
r += 2

jun_min = 43200
jun_stats = monthly.get("2026-06", {'count':0,'minutes':0})
jun_up = 1 - (jun_stats['minutes'] / jun_min) if jun_stats['minutes'] > 0 else 1

ws_jun.cell(row=r, column=1, value="Monthly Summary").font = section_font
r += 2
for label, val in [
    ("Period:", "June 1 - 30, 2026"),
    ("Total Minutes:", f"{jun_min:,}"),
    ("Outage Count:", str(jun_stats['count'])),
    ("Outage Minutes:", str(int(jun_stats['minutes']))),
    ("Uptime %:", f"{jun_up*100:.4f}%"),
]:
    ws_jun.cell(row=r, column=1, value=label).font = section_font
    ws_jun.cell(row=r, column=2, value=val).font = body_font
    r += 1
r += 1

ws_jun.cell(row=r, column=1, value="Daily Outage Report").font = section_font
r += 1
for col, h in enumerate(["Date", "Outage Count", "Outage Minutes", "Uptime Percentage"], 1):
    c = ws_jun.cell(row=r, column=col, value=h)
    c.font = hdr_font_w; c.fill = hdr_fill; c.border = thin_border; c.alignment = Alignment(horizontal="center")
r += 1

jun_daily = {d: s for d, s in daily.items() if d.month == 6 and d.year == 2026}
for d, stats in sorted(jun_daily.items(), key=lambda x: -x[1]['minutes']):
    ws_jun.cell(row=r, column=1, value=datetime(d.year, d.month, d.day)).font = body_font
    ws_jun.cell(row=r, column=1).number_format = "mm-dd-yy"
    ws_jun.cell(row=r, column=1).border = thin_border
    ws_jun.cell(row=r, column=2, value=stats['count']).font = body_font
    ws_jun.cell(row=r, column=2).border = thin_border
    ws_jun.cell(row=r, column=3, value=int(stats['minutes'])).font = body_font
    ws_jun.cell(row=r, column=3).border = thin_border
    ws_jun.cell(row=r, column=4, value=1 - (stats['minutes']/1440)).font = body_font
    ws_jun.cell(row=r, column=4).number_format = "0.00%"
    ws_jun.cell(row=r, column=4).border = thin_border
    r += 1
r += 1
ws_jun.cell(row=r, column=1, value="Daily uptime is measured against that day alone (1,440 minutes), not the full month, which is why it reads lower than the Uptime % above.").font = note_font
r += 1
ws_jun.cell(row=r, column=1, value="It is a combined figure across every service included in that month's figure. The Monthly Summary at the top of this tab is the official number.").font = note_font
r += 2

ws_jun.cell(row=r, column=1, value="Services Affected").font = section_font
r += 2
jun_svcs = set()
for inc in grouped:
    if inc['start'].month == 6 and inc['start'].year == 2026:
        for c in inc['components']: jun_svcs.add(c)
for svc in sorted(jun_svcs):
    ws_jun.cell(row=r, column=1, value=svc).font = body_font
    r += 1
r += 2

ws_jun.cell(row=r, column=1, value="Detailed Incidents").font = section_font
r += 2
jun_incs = sorted([inc for inc in grouped if inc['start'].month == 6 and inc['start'].year == 2026], key=lambda x: -x['duration'])
for idx, inc in enumerate(jun_incs, 1):
    comps = inc['components']
    dur = inc['duration']
    date_fmt = inc['start'].strftime("%B %d, %Y")
    start_fmt = inc['start'].strftime("%-I:%M %p GMT")
    end_fmt = inc['end'].strftime("%-I:%M %p GMT")
    if len(comps) > 1:
        title = f"{idx}. {date_fmt} - Multiple Outages ({dur:.0f} minutes total)"
    else:
        title = f"{idx}. {date_fmt} - Outage ({dur:.0f} minute{'s' if dur != 1 else ''})"
    ws_jun.cell(row=r, column=1, value=title).font = section_font
    r += 2
    if len(comps) > 1:
        for ci, c in enumerate(comps, 1):
            ws_jun.cell(row=r, column=1, value=f"Service {ci}: {c}").font = body_font
            r += 1
    else:
        ws_jun.cell(row=r, column=1, value=f"Service: {comps[0]}").font = body_font
        r += 1
    ws_jun.cell(row=r, column=1, value=f"Time: {start_fmt}-{end_fmt}").font = body_font
    r += 1
    ws_jun.cell(row=r, column=1, value="Impact: Brief service disruption").font = body_font
    r += 2

# ============================================================
# TAB 9: Jul 2026 (FINALIZED - complete month)
# ============================================================
ws_jul = wb.create_sheet("Jul 2026")
ws_jul.column_dimensions['A'].width = 42
ws_jul.column_dimensions['B'].width = 16
ws_jul.column_dimensions['C'].width = 18
ws_jul.column_dimensions['D'].width = 18
ws_jul.column_dimensions['E'].width = 18
ws_jul.column_dimensions['G'].width = 85

r = 1
ws_jul.cell(row=r, column=1, value="July 2026 - Monthly Detail").font = title_font
r += 2

jul_min = 44640
jul_stats = monthly.get("2026-07", {'count':0,'minutes':0})
jul_up = 1 - (jul_stats['minutes'] / jul_min) if jul_stats['minutes'] > 0 else 1

ws_jul.cell(row=r, column=1, value="Monthly Summary").font = section_font
r += 2
for label, val in [
    ("Period:", "July 1 - 31, 2026"),
    ("Total Minutes:", f"{jul_min:,}"),
    ("Outage Count:", str(jul_stats['count'])),
    ("Outage Minutes:", str(int(jul_stats['minutes']))),
    ("Uptime %:", f"{jul_up*100:.4f}%"),
]:
    ws_jul.cell(row=r, column=1, value=label).font = section_font
    ws_jul.cell(row=r, column=2, value=val).font = body_font
    r += 1
r += 1

ws_jul.cell(row=r, column=1, value="Daily Outage Report").font = section_font
r += 1
for col, h in enumerate(["Date", "Outage Count", "Outage Minutes", "Uptime Percentage"], 1):
    c = ws_jul.cell(row=r, column=col, value=h)
    c.font = hdr_font_w; c.fill = hdr_fill; c.border = thin_border; c.alignment = Alignment(horizontal="center")
r += 1

jul_daily = {d: s for d, s in daily.items() if d.month == 7 and d.year == 2026}
for d, stats in sorted(jul_daily.items(), key=lambda x: -x[1]['minutes']):
    ws_jul.cell(row=r, column=1, value=datetime(d.year, d.month, d.day)).font = body_font
    ws_jul.cell(row=r, column=1).number_format = "mm-dd-yy"
    ws_jul.cell(row=r, column=1).border = thin_border
    ws_jul.cell(row=r, column=2, value=stats['count']).font = body_font
    ws_jul.cell(row=r, column=2).border = thin_border
    ws_jul.cell(row=r, column=3, value=int(stats['minutes'])).font = body_font
    ws_jul.cell(row=r, column=3).border = thin_border
    ws_jul.cell(row=r, column=4, value=1 - (stats['minutes']/1440)).font = body_font
    ws_jul.cell(row=r, column=4).number_format = "0.00%"
    ws_jul.cell(row=r, column=4).border = thin_border
    r += 1
r += 1
ws_jul.cell(row=r, column=1, value="Daily uptime is measured against that day alone (1,440 minutes), not the full month, which is why it reads lower than the Uptime % above.").font = note_font
r += 1
ws_jul.cell(row=r, column=1, value="It is a combined figure across every service included in that month's figure. The Monthly Summary at the top of this tab is the official number.").font = note_font
r += 2

ws_jul.cell(row=r, column=1, value="Services Affected").font = section_font
r += 2
jul_svcs = set()
for inc in grouped:
    if inc['start'].month == 7 and inc['start'].year == 2026:
        for c in inc['components']: jul_svcs.add(c)
for svc in sorted(jul_svcs):
    ws_jul.cell(row=r, column=1, value=svc).font = body_font
    r += 1
r += 2

ws_jul.cell(row=r, column=1, value="Detailed Incidents").font = section_font
r += 2
jul_incs = sorted([inc for inc in grouped if inc['start'].month == 7 and inc['start'].year == 2026], key=lambda x: -x['duration'])
for idx, inc in enumerate(jul_incs, 1):
    comps = inc['components']
    dur = inc['duration']
    date_fmt = inc['start'].strftime("%B %d, %Y")
    start_fmt = inc['start'].strftime("%-I:%M %p GMT")
    end_fmt = inc['end'].strftime("%-I:%M %p GMT")
    if len(comps) > 1:
        title = f"{idx}. {date_fmt} - Multiple Outages ({dur:.0f} minutes total)"
    else:
        title = f"{idx}. {date_fmt} - Outage ({dur:.0f} minute{'s' if dur != 1 else ''})"
    ws_jul.cell(row=r, column=1, value=title).font = section_font
    r += 2
    if len(comps) > 1:
        for ci, c in enumerate(comps, 1):
            ws_jul.cell(row=r, column=1, value=f"Service {ci}: {c}").font = body_font
            r += 1
    else:
        ws_jul.cell(row=r, column=1, value=f"Service: {comps[0]}").font = body_font
        r += 1
    ws_jul.cell(row=r, column=1, value=f"Time: {start_fmt}-{end_fmt}").font = body_font
    r += 1
    ws_jul.cell(row=r, column=1, value="Impact: Brief service disruption").font = body_font
    r += 2

# ============================================================
# TAB 10: Aug 2026 (FINALIZED - complete month)
# ============================================================
ws_aug = wb.create_sheet("Aug 2026")
ws_aug.column_dimensions['A'].width = 42
ws_aug.column_dimensions['B'].width = 16
ws_aug.column_dimensions['C'].width = 18
ws_aug.column_dimensions['D'].width = 18
ws_aug.column_dimensions['E'].width = 18
ws_aug.column_dimensions['G'].width = 85

r = 1
ws_aug.cell(row=r, column=1, value="August 2026 - Monthly Detail").font = title_font
r += 2

aug_min = 44640
aug_stats = monthly.get("2026-08", {'count':0,'minutes':0})
aug_up = 1 - (aug_stats['minutes'] / aug_min) if aug_stats['minutes'] > 0 else 1

ws_aug.cell(row=r, column=1, value="Monthly Summary").font = section_font
r += 2
for label, val in [
    ("Period:", "August 1 - 31, 2026"),
    ("Total Minutes:", f"{aug_min:,}"),
    ("Outage Count:", str(aug_stats['count'])),
    ("Outage Minutes:", str(int(aug_stats['minutes']))),
    ("Uptime %:", f"{aug_up*100:.4f}%"),
]:
    ws_aug.cell(row=r, column=1, value=label).font = section_font
    ws_aug.cell(row=r, column=2, value=val).font = body_font
    r += 1
r = write_month_regional(ws_aug, r, "2026-08")

ws_aug.cell(row=r, column=1, value="Daily Outage Report").font = section_font
r += 1
for col, h in enumerate(["Date", "Outage Count", "Outage Minutes", "Uptime Percentage"], 1):
    c = ws_aug.cell(row=r, column=col, value=h)
    c.font = hdr_font_w; c.fill = hdr_fill; c.border = thin_border; c.alignment = Alignment(horizontal="center")
r += 1

aug_daily = {d: s for d, s in daily.items() if d.month == 8 and d.year == 2026}
for d, stats in sorted(aug_daily.items(), key=lambda x: -x[1]['minutes']):
    ws_aug.cell(row=r, column=1, value=datetime(d.year, d.month, d.day)).font = body_font
    ws_aug.cell(row=r, column=1).number_format = "mm-dd-yy"
    ws_aug.cell(row=r, column=1).border = thin_border
    ws_aug.cell(row=r, column=2, value=stats['count']).font = body_font
    ws_aug.cell(row=r, column=2).border = thin_border
    ws_aug.cell(row=r, column=3, value=int(stats['minutes'])).font = body_font
    ws_aug.cell(row=r, column=3).border = thin_border
    ws_aug.cell(row=r, column=4, value=1 - (stats['minutes']/1440)).font = body_font
    ws_aug.cell(row=r, column=4).number_format = "0.00%"
    ws_aug.cell(row=r, column=4).border = thin_border
    r += 1
r += 1
ws_aug.cell(row=r, column=1, value="Daily uptime is measured against that day alone (1,440 minutes), not the full month, which is why it reads lower than the Uptime % above.").font = note_font
r += 1
ws_aug.cell(row=r, column=1, value="It is a combined figure across all core services for that date. The Monthly Summary at the top of this tab is the official number.").font = note_font
r += 2

ws_aug.cell(row=r, column=1, value="Services Affected").font = section_font
r += 2
aug_svcs = set()
for inc in grouped:
    if inc['start'].month == 8 and inc['start'].year == 2026:
        for c in inc['components']: aug_svcs.add(c)
for svc in sorted(aug_svcs):
    ws_aug.cell(row=r, column=1, value=svc).font = body_font
    r += 1
r += 2

ws_aug.cell(row=r, column=1, value="Detailed Incidents").font = section_font
r += 2
aug_incs = sorted([inc for inc in grouped if inc['start'].month == 8 and inc['start'].year == 2026], key=lambda x: -x['duration'])
for idx, inc in enumerate(aug_incs, 1):
    comps = inc['components']
    dur = inc['duration']
    date_fmt = inc['start'].strftime("%B %d, %Y")
    start_fmt = inc['start'].strftime("%-I:%M %p GMT")
    end_fmt = inc['end'].strftime("%-I:%M %p GMT")
    if len(comps) > 1:
        title = f"{idx}. {date_fmt} - Multiple Outages ({dur:.0f} minutes total)"
    else:
        title = f"{idx}. {date_fmt} - Outage ({dur:.0f} minute{'s' if dur != 1 else ''})"
    ws_aug.cell(row=r, column=1, value=title).font = section_font
    r += 2
    if len(comps) > 1:
        for ci, c in enumerate(comps, 1):
            ws_aug.cell(row=r, column=1, value=f"Service {ci}: {c}").font = body_font
            r += 1
    else:
        ws_aug.cell(row=r, column=1, value=f"Service: {comps[0]}").font = body_font
        r += 1
    ws_aug.cell(row=r, column=1, value=f"Time: {start_fmt}-{end_fmt}").font = body_font
    r += 1
    ws_aug.cell(row=r, column=1, value="Impact: Brief service disruption").font = body_font
    r += 2

# ============================================================
# TAB 11: Sep 2026 (FINALIZED - complete month)
# ============================================================
ws_sep = wb.create_sheet("Sep 2026")
ws_sep.column_dimensions['A'].width = 42
ws_sep.column_dimensions['B'].width = 16
ws_sep.column_dimensions['C'].width = 18
ws_sep.column_dimensions['D'].width = 18
ws_sep.column_dimensions['E'].width = 18
ws_sep.column_dimensions['G'].width = 85

r = 1
ws_sep.cell(row=r, column=1, value="September 2026 - Monthly Detail").font = title_font
r += 2

sep_min = 43200
sep_stats = monthly.get("2026-09", {'count':0,'minutes':0})
sep_up = 1 - (sep_stats['minutes'] / sep_min) if sep_stats['minutes'] > 0 else 1

ws_sep.cell(row=r, column=1, value="Monthly Summary").font = section_font
r += 2
for label, val in [
    ("Period:", "September 1 - 30, 2026"),
    ("Total Minutes:", f"{sep_min:,}"),
    ("Outage Count:", str(sep_stats['count'])),
    ("Outage Minutes:", str(int(sep_stats['minutes']))),
    ("Uptime %:", f"{sep_up*100:.4f}%"),
]:
    ws_sep.cell(row=r, column=1, value=label).font = section_font
    ws_sep.cell(row=r, column=2, value=val).font = body_font
    r += 1
r = write_month_regional(ws_sep, r, "2026-09")
r = write_month_tracked(ws_sep, r, "2026-09")

ws_sep.cell(row=r, column=1, value="Daily Outage Report").font = section_font
r += 1
for col, h in enumerate(["Date", "Outage Count", "Outage Minutes", "Uptime Percentage"], 1):
    c = ws_sep.cell(row=r, column=col, value=h)
    c.font = hdr_font_w; c.fill = hdr_fill; c.border = thin_border; c.alignment = Alignment(horizontal="center")
r += 1

sep_daily = {d: s for d, s in daily.items() if d.month == 9 and d.year == 2026}
for d, stats in sorted(sep_daily.items(), key=lambda x: -x[1]['minutes']):
    ws_sep.cell(row=r, column=1, value=datetime(d.year, d.month, d.day)).font = body_font
    ws_sep.cell(row=r, column=1).number_format = "mm-dd-yy"
    ws_sep.cell(row=r, column=1).border = thin_border
    ws_sep.cell(row=r, column=2, value=stats['count']).font = body_font
    ws_sep.cell(row=r, column=2).border = thin_border
    ws_sep.cell(row=r, column=3, value=int(stats['minutes'])).font = body_font
    ws_sep.cell(row=r, column=3).border = thin_border
    ws_sep.cell(row=r, column=4, value=1 - (stats['minutes']/1440)).font = body_font
    ws_sep.cell(row=r, column=4).number_format = "0.00%"
    ws_sep.cell(row=r, column=4).border = thin_border
    r += 1
r += 1
ws_sep.cell(row=r, column=1, value="Daily uptime is measured against that day alone (1,440 minutes), not the full month, which is why it reads lower than the Uptime % above.").font = note_font
r += 1
ws_sep.cell(row=r, column=1, value="It is a combined figure across all core services for that date. The Monthly Summary at the top of this tab is the official number.").font = note_font
r += 2

ws_sep.cell(row=r, column=1, value="Services Affected").font = section_font
r += 2
sep_svcs = set()
for inc in grouped:
    if inc['start'].month == 9 and inc['start'].year == 2026:
        for c in inc['components']: sep_svcs.add(c)
for svc in sorted(sep_svcs):
    ws_sep.cell(row=r, column=1, value=svc).font = body_font
    r += 1
r += 2

ws_sep.cell(row=r, column=1, value="Detailed Incidents").font = section_font
r += 2
sep_incs = sorted([inc for inc in grouped if inc['start'].month == 9 and inc['start'].year == 2026], key=lambda x: -x['duration'])
for idx, inc in enumerate(sep_incs, 1):
    comps = inc['components']
    dur = inc['duration']
    date_fmt = inc['start'].strftime("%B %d, %Y")
    start_fmt = inc['start'].strftime("%-I:%M %p GMT")
    end_fmt = inc['end'].strftime("%-I:%M %p GMT")
    if len(comps) > 1:
        title = f"{idx}. {date_fmt} - Multiple Outages ({dur:.0f} minutes total)"
    else:
        title = f"{idx}. {date_fmt} - Outage ({dur:.0f} minute{'s' if dur != 1 else ''})"
    ws_sep.cell(row=r, column=1, value=title).font = section_font
    r += 2
    if len(comps) > 1:
        for ci, c in enumerate(comps, 1):
            ws_sep.cell(row=r, column=1, value=f"Service {ci}: {c}").font = body_font
            r += 1
    else:
        ws_sep.cell(row=r, column=1, value=f"Service: {comps[0]}").font = body_font
        r += 1
    ws_sep.cell(row=r, column=1, value=f"Time: {start_fmt}-{end_fmt}").font = body_font
    r += 1
    ws_sep.cell(row=r, column=1, value="Impact: Brief service disruption").font = body_font
    r += 2

# ============================================================
# TAB 12: Oct 2026 (FINALIZED - complete month)
# ============================================================
ws_oct = wb.create_sheet("Oct 2026")
ws_oct.column_dimensions['A'].width = 42
ws_oct.column_dimensions['B'].width = 16
ws_oct.column_dimensions['C'].width = 18
ws_oct.column_dimensions['D'].width = 18
ws_oct.column_dimensions['E'].width = 18
ws_oct.column_dimensions['G'].width = 85

r = 1
ws_oct.cell(row=r, column=1, value="October 2026 - Monthly Detail").font = title_font
r += 2

oct_min = 44640
oct_stats = monthly.get("2026-10", {'count':0,'minutes':0})
oct_up = 1 - (oct_stats['minutes'] / oct_min) if oct_stats['minutes'] > 0 else 1

ws_oct.cell(row=r, column=1, value="Monthly Summary").font = section_font
r += 2
for label, val in [
    ("Period:", "October 1 - 31, 2026"),
    ("Total Minutes:", f"{oct_min:,}"),
    ("Outage Count:", str(oct_stats['count'])),
    ("Outage Minutes:", str(int(oct_stats['minutes']))),
    ("Uptime %:", f"{oct_up*100:.4f}%"),
]:
    ws_oct.cell(row=r, column=1, value=label).font = section_font
    ws_oct.cell(row=r, column=2, value=val).font = body_font
    r += 1
r = write_month_regional(ws_oct, r, "2026-10")
r = write_month_tracked(ws_oct, r, "2026-10")

ws_oct.cell(row=r, column=1, value="Daily Outage Report").font = section_font
r += 1
for col, h in enumerate(["Date", "Outage Count", "Outage Minutes", "Uptime Percentage"], 1):
    c = ws_oct.cell(row=r, column=col, value=h)
    c.font = hdr_font_w; c.fill = hdr_fill; c.border = thin_border; c.alignment = Alignment(horizontal="center")
r += 1

oct_daily = {d: s for d, s in daily.items() if d.month == 10 and d.year == 2026}
for d, stats in sorted(oct_daily.items(), key=lambda x: -x[1]['minutes']):
    ws_oct.cell(row=r, column=1, value=datetime(d.year, d.month, d.day)).font = body_font
    ws_oct.cell(row=r, column=1).number_format = "mm-dd-yy"
    ws_oct.cell(row=r, column=1).border = thin_border
    ws_oct.cell(row=r, column=2, value=stats['count']).font = body_font
    ws_oct.cell(row=r, column=2).border = thin_border
    ws_oct.cell(row=r, column=3, value=int(stats['minutes'])).font = body_font
    ws_oct.cell(row=r, column=3).border = thin_border
    ws_oct.cell(row=r, column=4, value=1 - (stats['minutes']/1440)).font = body_font
    ws_oct.cell(row=r, column=4).number_format = "0.00%"
    ws_oct.cell(row=r, column=4).border = thin_border
    r += 1
r += 1
ws_oct.cell(row=r, column=1, value="Daily uptime is measured against that day alone (1,440 minutes), not the full month, which is why it reads lower than the Uptime % above.").font = note_font
r += 1
ws_oct.cell(row=r, column=1, value="It is a combined figure across all core services for that date. The Monthly Summary at the top of this tab is the official number.").font = note_font
r += 2

ws_oct.cell(row=r, column=1, value="Services Affected").font = section_font
r += 2
oct_svcs = set()
for inc in grouped:
    if inc['start'].month == 10 and inc['start'].year == 2026:
        for c in inc['components']: oct_svcs.add(c)
for svc in sorted(oct_svcs):
    ws_oct.cell(row=r, column=1, value=svc).font = body_font
    r += 1
r += 2

ws_oct.cell(row=r, column=1, value="Detailed Incidents").font = section_font
r += 2
oct_incs = sorted([inc for inc in grouped if inc['start'].month == 10 and inc['start'].year == 2026], key=lambda x: -x['duration'])
for idx, inc in enumerate(oct_incs, 1):
    comps = inc['components']
    dur = inc['duration']
    date_fmt = inc['start'].strftime("%B %d, %Y")
    start_fmt = inc['start'].strftime("%-I:%M %p GMT")
    end_fmt = inc['end'].strftime("%-I:%M %p GMT")
    if len(comps) > 1:
        title = f"{idx}. {date_fmt} - Multiple Outages ({dur:.0f} minutes total)"
    else:
        title = f"{idx}. {date_fmt} - Outage ({dur:.0f} minute{'s' if dur != 1 else ''})"
    ws_oct.cell(row=r, column=1, value=title).font = section_font
    r += 2
    if len(comps) > 1:
        for ci, c in enumerate(comps, 1):
            ws_oct.cell(row=r, column=1, value=f"Service {ci}: {c}").font = body_font
            r += 1
    else:
        ws_oct.cell(row=r, column=1, value=f"Service: {comps[0]}").font = body_font
        r += 1
    ws_oct.cell(row=r, column=1, value=f"Time: {start_fmt}-{end_fmt}").font = body_font
    r += 1
    ws_oct.cell(row=r, column=1, value="Impact: Brief service disruption").font = body_font
    r += 2

# ============================================================
# TAB 13: Nov 2026 (FINALIZED)
# ============================================================
ws_nov = wb.create_sheet("Nov 2026")
ws_nov.column_dimensions['A'].width = 42
ws_nov.column_dimensions['B'].width = 16
ws_nov.column_dimensions['C'].width = 18
ws_nov.column_dimensions['D'].width = 18
ws_nov.column_dimensions['E'].width = 18
ws_nov.column_dimensions['G'].width = 85

r = 1
ws_nov.cell(row=r, column=1, value="November 2026 - Monthly Detail").font = title_font
r += 2

nov_min = 43200
nov_stats = monthly.get("2026-11", {'count':0,'minutes':0})
nov_up = 1 - (nov_stats['minutes'] / nov_min) if nov_stats['minutes'] > 0 else 1

ws_nov.cell(row=r, column=1, value="Monthly Summary").font = section_font
r += 2
for label, val in [
    ("Period:", "November 1 - 30, 2026"),
    ("Total Minutes:", f"{nov_min:,}"),
    ("Outage Count:", str(nov_stats['count'])),
    ("Outage Minutes:", str(int(nov_stats['minutes']))),
    ("Uptime %:", f"{nov_up*100:.4f}%"),
]:
    ws_nov.cell(row=r, column=1, value=label).font = section_font
    ws_nov.cell(row=r, column=2, value=val).font = body_font
    r += 1
r = write_month_regional(ws_nov, r, "2026-11")
r = write_month_tracked(ws_nov, r, "2026-11")

ws_nov.cell(row=r, column=1, value="Daily Outage Report").font = section_font
r += 1
for col, h in enumerate(["Date", "Outage Count", "Outage Minutes", "Uptime Percentage"], 1):
    c = ws_nov.cell(row=r, column=col, value=h)
    c.font = hdr_font_w; c.fill = hdr_fill; c.border = thin_border; c.alignment = Alignment(horizontal="center")
r += 1

nov_daily = {d: s for d, s in daily.items() if d.month == 11 and d.year == 2026}
for d, stats in sorted(nov_daily.items(), key=lambda x: -x[1]['minutes']):
    ws_nov.cell(row=r, column=1, value=datetime(d.year, d.month, d.day)).font = body_font
    ws_nov.cell(row=r, column=1).number_format = "mm-dd-yy"
    ws_nov.cell(row=r, column=1).border = thin_border
    ws_nov.cell(row=r, column=2, value=stats['count']).font = body_font
    ws_nov.cell(row=r, column=2).border = thin_border
    ws_nov.cell(row=r, column=3, value=int(stats['minutes'])).font = body_font
    ws_nov.cell(row=r, column=3).border = thin_border
    ws_nov.cell(row=r, column=4, value=1 - (stats['minutes']/1440)).font = body_font
    ws_nov.cell(row=r, column=4).number_format = "0.00%"
    ws_nov.cell(row=r, column=4).border = thin_border
    r += 1
r += 1
ws_nov.cell(row=r, column=1, value="Daily uptime is measured against that day alone (1,440 minutes), not the full month, which is why it reads lower than the Uptime % above.").font = note_font
r += 1
ws_nov.cell(row=r, column=1, value="It is a combined figure across all core services for that date. The Monthly Summary at the top of this tab is the official number.").font = note_font
r += 2

ws_nov.cell(row=r, column=1, value="Services Affected").font = section_font
r += 2
nov_svcs = set()
for inc in grouped:
    if inc['start'].month == 11 and inc['start'].year == 2026:
        for c in inc['components']: nov_svcs.add(c)
for svc in sorted(nov_svcs):
    ws_nov.cell(row=r, column=1, value=svc).font = body_font
    r += 1
r += 2

ws_nov.cell(row=r, column=1, value="Detailed Incidents").font = section_font
r += 2
nov_incs = sorted([inc for inc in grouped if inc['start'].month == 11 and inc['start'].year == 2026], key=lambda x: -x['duration'])
for idx, inc in enumerate(nov_incs, 1):
    comps = inc['components']
    dur = inc['duration']
    date_fmt = inc['start'].strftime("%B %d, %Y")
    start_fmt = inc['start'].strftime("%-I:%M %p GMT")
    end_fmt = inc['end'].strftime("%-I:%M %p GMT")
    if len(comps) > 1:
        title = f"{idx}. {date_fmt} - Multiple Outages ({dur:.0f} minutes total)"
    else:
        title = f"{idx}. {date_fmt} - Outage ({dur:.0f} minute{'s' if dur != 1 else ''})"
    ws_nov.cell(row=r, column=1, value=title).font = section_font
    r += 2
    if len(comps) > 1:
        for ci, c in enumerate(comps, 1):
            ws_nov.cell(row=r, column=1, value=f"Service {ci}: {c}").font = body_font
            r += 1
    else:
        ws_nov.cell(row=r, column=1, value=f"Service: {comps[0]}").font = body_font
        r += 1
    ws_nov.cell(row=r, column=1, value=f"Time: {start_fmt}-{end_fmt}").font = body_font
    r += 1
    ws_nov.cell(row=r, column=1, value="Impact: Brief service disruption").font = body_font
    r += 2

# ============================================================
# TAB 14: Dec 2026 (stub - in progress)
# ============================================================
ws_dec = wb.create_sheet("Dec 2026")
ws_dec.column_dimensions['A'].width = 42
ws_dec.column_dimensions['B'].width = 16
ws_dec.column_dimensions['C'].width = 18
ws_dec.column_dimensions['D'].width = 18
ws_dec.column_dimensions['E'].width = 18

r = 1
ws_dec.cell(row=r, column=1, value="December 2026 - Monthly Detail (In Progress)").font = title_font
r += 2
ws_dec.cell(row=r, column=1, value="Partial data through December 16, 2026. Will be finalized after December 31, 2026.").font = note_font
r += 2

dec_min = 44640
dec_stats = monthly.get("2026-12", {'count':0,'minutes':0})

ws_dec.cell(row=r, column=1, value="Monthly Summary (In Progress)").font = section_font
r += 2
for label, val in [
    ("Period:", "December 1 - 31, 2026"),
    ("Total Minutes:", f"{dec_min:,}"),
    ("Outage Count (to date):", str(dec_stats['count'])),
    ("Outage Minutes (to date):", str(int(dec_stats['minutes']))),
    ("Status:", "IN PROGRESS"),
]:
    ws_dec.cell(row=r, column=1, value=label).font = section_font
    ws_dec.cell(row=r, column=2, value=val).font = body_font
    r += 1
r = write_month_regional(ws_dec, r, "2026-12")

# ============================================================
# TAB 9: 2026 Incident Data (raw)
# ============================================================
ws_raw = wb.create_sheet("2026 Incident Data")
headers_raw = ["Event Type", "Start Date Time", "End Date Time", "Service", "Duration Minutes", "Month"]
for col, h in enumerate(headers_raw, 1):
    c = ws_raw.cell(row=1, column=col, value=h)
    c.font = hdr_font_w; c.fill = hdr_fill; c.border = thin_border
all_sorted = sorted(parsed, key=lambda x: x[0], reverse=True)
for i, (sd, ed, dur, typ, comp) in enumerate(all_sorted, 2):
    ws_raw.cell(row=i, column=1, value=typ).font = body_font; ws_raw.cell(row=i,column=1).border = thin_border
    ws_raw.cell(row=i, column=2, value=sd.strftime("%Y-%m-%dT%H:%M:%SZ")).font = body_font; ws_raw.cell(row=i,column=2).border = thin_border
    ws_raw.cell(row=i, column=3, value=ed.strftime("%b %d, %Y %-I:%M %p GMT")).font = body_font; ws_raw.cell(row=i,column=3).border = thin_border
    ws_raw.cell(row=i, column=4, value=comp).font = body_font; ws_raw.cell(row=i,column=4).border = thin_border
    ws_raw.cell(row=i, column=5, value=round(dur, 1)).font = body_font; ws_raw.cell(row=i,column=5).border = thin_border
    ws_raw.cell(row=i, column=6, value=sd.strftime("%Y-%m")).font = body_font; ws_raw.cell(row=i,column=6).border = thin_border
ws_raw.column_dimensions['A'].width = 22
ws_raw.column_dimensions['B'].width = 28
ws_raw.column_dimensions['C'].width = 28
ws_raw.column_dimensions['D'].width = 55
ws_raw.column_dimensions['E'].width = 18
ws_raw.column_dimensions['F'].width = 12

# ============================================================
# TAB 9: Bucket Mapping
# ============================================================
ws_bkt = wb.create_sheet("Bucket Mapping")
map_headers = ["Component Contains", "Bucket", "Region", "Type"]
map_data = [
    ("Tenant Portal - FedRAMP", "FedRAMP Portal", "FedRAMP", "Portal"),
    ("API - FedRAMP", "FedRAMP API", "FedRAMP", "API"),
    ("Tenant Portal - AMS", "AMS Portal", "AMS", "Portal"),
    ("API - AMS", "AMS API", "AMS", "API"),
    ("Tenant Portal - EMEA", "EMEA Portal", "EMEA", "Portal"),
    ("API - EMEA", "EMEA API", "EMEA", "API"),
    ("Tenant Portal - APAC", "APAC Portal", "APAC", "Portal"),
    ("API - APAC", "APAC API", "APAC", "API"),
    ("Tenant Portal - SGP", "SGP Portal", "SGP", "Portal"),
    ("API - SGP", "SGP API", "SGP", "API"),
    ("Vulncat", "Vulncat", "Global", "Service"),
    ("eu-sast-aviator", "EU SAST Aviator", "EU", "SAST Aviator"),
    ("ams-sast-aviator", "AMS SAST Aviator", "AMS", "SAST Aviator"),
    ("Tenant Portal - EU", "EU Portal", "EU", "Portal"),
    ("API - EU", "EU API", "EU", "API"),
    ("Debricked Fortify Integration", "Debricked Fortify Integration", "Global", "Service"),
]
for col, h in enumerate(map_headers, 1):
    c = ws_bkt.cell(row=1, column=col, value=h)
    c.font = hdr_font_w; c.fill = hdr_fill; c.border = thin_border
for ri, rd in enumerate(map_data, 2):
    for ci, val in enumerate(rd, 1):
        c = ws_bkt.cell(row=ri, column=ci, value=val)
        c.font = body_font; c.border = thin_border
for i, w in enumerate([32, 22, 14, 14], 1):
    ws_bkt.column_dimensions[get_column_letter(i)].width = w

# ============================================================
# TAB 10: Notes & Methodology
# ============================================================
ws_notes = wb.create_sheet("Notes & Methodology")
ws_notes.column_dimensions['A'].width = 120

r = 1
def write_note(row, text, bold=False):
    f = section_font if bold else body_font
    ws_notes.cell(row=row, column=1, value=text).font = f
    return row + 1

r = write_note(r, "Fortify on Demand - Uptime Report: Notes & Methodology", True)
r += 1
r = write_note(r, "ABOUT THIS FILE", True)
r = write_note(r, "This workbook is the 2026 Fortify on Demand uptime report. It is structured for monthly updates and yearly rollup.")
r = write_note(r, "It was first created in February 2026 using data scraped from https://status.fortify.com/history.")
r = write_note(r, "A prior report covering September 2024 - September 2025 was produced separately. This file starts fresh at 2026 to avoid overlap.")
r = write_note(r, "Last updated: December 16, 2026 (Dec 2026 mid-month snapshot; partial through Dec 16; 124 events scraped from status.fortify.com).")
r += 1

r = write_note(r, "DATA SOURCE", True)
r = write_note(r, "All incident data is sourced from: https://status.fortify.com/history")
r = write_note(r, "The history page lists events in reverse chronological order with: event type, date/time range (GMT), and affected service(s).")
r = write_note(r, "Each event row on the page shows one component. When a single incident affects multiple components (e.g., Portal + API),")
r = write_note(r, "both appear as separate lines with the same or near-same start time.")
r += 1

r = write_note(r, "WHAT COUNTS TOWARD UPTIME", True)
r = write_note(r, "Only 'Outage' type events are included in the uptime calculation.")
r = write_note(r, "'Maintenance' events are tracked in the raw data tab but excluded from uptime math.")
r = write_note(r, "'Service Degradation' events are excluded from uptime. The portal and services are still available during degradation,")
r = write_note(r, "so these do not represent true downtime. If a degradation event needs to be counted in the future, add it as a separate metric.")
r = write_note(r, "'Disaster Recovery Exercise' events are informational only and excluded.")
r += 1

r = write_note(r, "SCOPE OF THE OFFICIAL NUMBER", True)
r = write_note(r, "From August 2026 forward, the headline uptime figure on the Executive Summary and the monthly tabs covers CORE SERVICES only:")
r = write_note(r, "  Tenant Portal and API for FedRAMP, AMS, EMEA, APAC, SGP and EU. Twelve components in total.")
r = write_note(r, "The calculation itself did not change. Same formula, same Outage-only rule, same de-duplication. Only the set of components feeding it is narrower.")
r = write_note(r, "Add-on and informational services (Vulncat, SAST Aviator, Debricked Fortify Integration) continue to be tracked and reported in full")
r = write_note(r, "on the Regional Breakout tab and in the Tracked, Not Counted section of each monthly tab. They no longer roll into the official figure.")
r = write_note(r, "Reason: these are not services a client depends on to run and retrieve scans. Vulncat in particular is a public reference catalog.")
r = write_note(r, "Months BEFORE August 2026 are deliberately left exactly as previously published, so a report already filed by a client still matches.")
r = write_note(r, "The YTD figure therefore spans two scopes: January through July as originally issued, August forward core services only.")
r += 1

r = write_note(r, "DE-DUPLICATION LOGIC", True)
r = write_note(r, "When the same incident hits multiple components simultaneously (e.g., FedRAMP Portal and FedRAMP API both go down at 2:45 PM),")
r = write_note(r, "these are grouped into a single incident for counting purposes. The rule:")
r = write_note(r, "  - If two or more outage events have start times within 60 seconds of each other, they are treated as one incident.")
r = write_note(r, "  - The duration used is the MAX duration across the grouped components (not the sum).")
r = write_note(r, "  - All affected component names are preserved in the detail write-up.")
r = write_note(r, "This prevents double-counting when Portal + API go down together.")
r += 1

r = write_note(r, "UPTIME FORMULA", True)
r = write_note(r, "  Monthly Uptime % = 1 - (Total Outage Minutes in Month / Total Minutes in Month)")
r = write_note(r, "  Daily Uptime %   = 1 - (Outage Minutes on Day / 1440)")
r = write_note(r, "  YTD Uptime %     = 1 - (Sum of Outage Minutes for Completed Months / Sum of Total Minutes for Completed Months)")
r = write_note(r, "")
r = write_note(r, "  Minutes per month: Jan=44640, Feb=40320, Mar=44640, Apr=43200, May=44640, Jun=43200,")
r = write_note(r, "                     Jul=44640, Aug=44640, Sep=43200, Oct=44640, Nov=43200, Dec=44640")
r = write_note(r, "  Minutes per day:   1440")
r = write_note(r, "")
r = write_note(r, "This report states measured availability only. It does not assert a service level target,")
r = write_note(r, "and no pass or fail judgement is made against one. Any applicable target comes from the customer agreement.")
r += 1

r = write_note(r, "REGIONAL BREAKOUT TAB", True)
r = write_note(r, "The 'Regional Breakout' tab provides per-component uptime percentages for every component tracked on status.fortify.com.")
r = write_note(r, "This tab does NOT use de-duplication. Each component's outage minutes are calculated independently.")
r = write_note(r, "This matches how status.fortify.com calculates and displays uptime per component.")
r = write_note(r, "Only 'Outage' events count against uptime (consistent with the executive summary methodology).")
r = write_note(r, "The tab has three sections: Core Services (Portal and API per region), SAST Aviator, and Other Services.")
r = write_note(r, "Monthly columns show Jan through Dec. The YTD column covers completed months only (same as the executive summary).")
r = write_note(r, "Added: April 2026.")
r += 1

r = write_note(r, "BUCKET MAPPING", True)
r = write_note(r, "The 'Bucket Mapping' tab defines how raw component strings from the status page map to reporting buckets.")
r = write_note(r, "Buckets group by region (FedRAMP, AMS, EMEA, APAC, SGP, EU) and type (Portal, API, SAST Aviator, Vulncat, Debricked Fortify Integration).")
r = write_note(r, "This mapping is used for per-bucket breakdowns if needed. The executive summary reports overall uptime.")
r += 1

r = write_note(r, "FILE STRUCTURE", True)
r = write_note(r, "Tab layout and what each tab contains:")
r = write_note(r, "")
r = write_note(r, "  [2026 Executive Summary]  -  The yearly roll-up. One table with all 12 months. YTD totals.")
r = write_note(r, "                               Updated monthly. Future months show '-' until data is available.")
r = write_note(r, "                               Key observations in column G. This is the tab leadership reads.")
r = write_note(r, "")
r = write_note(r, "  [Regional Breakout]        -  Per-component uptime percentages for every status page component.")
r = write_note(r, "                               Three sections: Core Services (Portal/API by region), SAST Aviator, Other Services.")
r = write_note(r, "                               Monthly columns plus YTD. No cross-component de-duplication.")
r = write_note(r, "                               Numbers match status.fortify.com exactly.")

r = write_note(r, "  [Mon YYYY] (e.g. Jan 2026) - One tab per completed month. Contains: monthly summary block, daily outage table")
r = write_note(r, "                               (sorted worst-day-first), affected services list, and detailed incident write-ups.")
r = write_note(r, "                               Each incident includes: date, services, time range, and impact assessment.")
r = write_note(r, "                               The current (in-progress) month tab shows partial data until month-end.")
r = write_note(r, "")
r = write_note(r, "  [2026 Incident Data]       -  Raw event log. Every event (outage + maintenance) in reverse chronological order.")
r = write_note(r, "                               Columns: Event Type, Start Date Time (ISO), End Date Time, Service, Duration Minutes, Month.")
r = write_note(r, "                               This is the fact table. New rows are appended here each month.")
r = write_note(r, "")
r = write_note(r, "  [Bucket Mapping]           -  Reference table mapping component strings to region/service buckets.")
r = write_note(r, "                               Used for per-bucket breakdowns. Rarely changes unless new services are added.")
r = write_note(r, "")
r = write_note(r, "  [Notes & Methodology]      -  This tab. Calculation references, process documentation, and update instructions.")
r += 1

r = write_note(r, "HOW TO UPDATE THIS FILE EACH MONTH", True)
r = write_note(r, "Repeat these steps on or after the 1st of each new month. The goal is to finalize the prior month and set up the next.")
r = write_note(r, "")
r = write_note(r, "  1. Go to https://status.fortify.com/history and scroll to the month being finalized.")
r = write_note(r, "     Capture every Outage and Maintenance event for that month. For each event, record:")
r = write_note(r, "     start time (GMT), end time (GMT), event type, and affected component string exactly as shown on the page.")
r = write_note(r, "")
r = write_note(r, "  2. Append the new events as rows in the '2026 Incident Data' tab.")
r = write_note(r, "     Use ISO format for start time (YYYY-MM-DDTHH:MM:SSZ). Match the existing column layout.")
r = write_note(r, "")
r = write_note(r, "  3. For the month's detail tab (e.g., 'Mar 2026'):")
r = write_note(r, "     - Finalize the Monthly Summary block (update outage count, minutes, uptime %).")
r = write_note(r, "     - Build the Daily Outage Report table: aggregate outage incidents by date, sort by minutes descending.")
r = write_note(r, "     - List affected services.")
r = write_note(r, "     - Write up each incident: group simultaneous outages (start times within 60 seconds), note all affected services,")
r = write_note(r, "       time range, and a brief impact assessment.")
r = write_note(r, "     - Remember: only 'Outage' events count. Maintenance is tracked but excluded from uptime.")
r = write_note(r, "")
r = write_note(r, "  4. Create a new tab for the upcoming month (e.g., 'Apr 2026') with a placeholder/stub.")
r = write_note(r, "     It will be populated when that month closes.")
r = write_note(r, "")
r = write_note(r, "  5. Update the '2026 Executive Summary' tab:")
r = write_note(r, "     - Fill in the newly completed month's row in the Monthly Uptime Summary table (count, minutes, hours, uptime %).")
r = write_note(r, "     - Update the YTD TOTAL row to include the new month.")
r = write_note(r, "     - Refresh Key Observations in column G if anything noteworthy happened.")
r = write_note(r, "     - Update the Availability Summary block at the bottom.")
r = write_note(r, "")
r = write_note(r, "  6. The de-duplication rule (grouping events within 60 seconds) and the uptime formulas above")
r = write_note(r, "     should be applied consistently. If you are using a tool or script to generate this, point it at the")
r = write_note(r, "     status page URL, apply the same parsing logic, and follow this tab structure. The raw data tab")
r = write_note(r, "     is the single source of truth; everything else derives from it.")
r += 1

r = write_note(r, "FORMATTING CONVENTIONS", True)
r = write_note(r, "  Font: Aptos Narrow, 11pt body, 24pt title, 11pt bold for section headers")
r = write_note(r, "  Table headers: white text on dark blue (#2F5496)")
r = write_note(r, "  Uptime % format: 0.0000% (four decimals)")
r = write_note(r, "  Dates in daily tables: mm-dd-yy")
r = write_note(r, "  Month strings: YYYY-MM (e.g. 2026-01)")
r = write_note(r, "  Daily table sort: outage minutes descending (worst day first)")
r = write_note(r, "  Incident write-ups: grouped by month, sorted by duration descending within each month")
r += 1

r = write_note(r, "CONTACT / HISTORY", True)
r = write_note(r, "First created: February 19, 2026")
r = write_note(r, "Last updated: December 16, 2026")
r = write_note(r, "Created by: Chance Bonner (cbonner@opentext.com)")
r = write_note(r, "Source reference: Previous 2025 report was a separate deliverable; this file does not overlap with it.")
r = write_note(r, "Automation potential: The monthly update process follows a repeatable pattern and could be scripted.")
r = write_note(r, "The status page (status.fortify.com/history) is the canonical data source for all incident records.")

# Revised date note on 2026 Incident Data sheet
revised_date = datetime.now().strftime("%B %d, %Y")
last_data_row = len(all_sorted) + 2  # header row + data rows + 1
ws_raw.cell(row=last_data_row, column=1, value=f"Report revised: {revised_date}").font = note_font

# Save
output = os.path.join(os.path.dirname(os.path.abspath(__file__)), "FoD_Uptime_Report_2026.xlsx")
wb.save(output)
print(f"Saved: {output}")
print(f"Sheets: {wb.sheetnames}")
print(f"Jan: {jan_stats['count']} outages, {jan_stats['minutes']:.0f} min, {jan_up*100:.4f}%")
print(f"Feb: {feb_stats['count']} outages, {feb_stats['minutes']:.0f} min, {feb_up*100:.4f}%")
print(f"Mar: {mar_stats['count']} outages, {mar_stats['minutes']:.0f} min, {mar_up*100:.4f}%")
print(f"Apr: {apr_stats['count']} outages, {apr_stats['minutes']:.0f} min, {apr_up*100:.4f}%")
print(f"May: {may_stats['count']} outages, {may_stats['minutes']:.0f} min, {may_up*100:.4f}%")
print(f"Jun: {jun_stats['count']} outages, {jun_stats['minutes']:.0f} min, {jun_up*100:.4f}%")
print(f"Jul: {jul_stats['count']} outages, {jul_stats['minutes']:.0f} min, {jul_up*100:.4f}%")
print(f"Aug: {aug_stats['count']} outages, {aug_stats['minutes']:.0f} min, {aug_up*100:.4f}%")
print(f"Sep: {sep_stats['count']} outages, {sep_stats['minutes']:.0f} min, {sep_up*100:.4f}%")
print(f"Oct: {oct_stats['count']} outages, {oct_stats['minutes']:.0f} min, {oct_up*100:.4f}%")
print(f"Nov: {nov_stats['count']} outages, {nov_stats['minutes']:.0f} min, {nov_up*100:.4f}%")
print(f"Dec (partial): {monthly.get('2026-12',{'count':0,'minutes':0})['count']} outages, {monthly.get('2026-12',{'count':0,'minutes':0})['minutes']:.0f} min")
print(f"YTD: {ytd_outage_count} outages, {ytd_outage_min:.0f} min, {ytd_uptime*100:.4f}%")
print(f"Raw rows: {len(parsed)}")
print(f"De-duped outage incidents: {len(grouped)}")
