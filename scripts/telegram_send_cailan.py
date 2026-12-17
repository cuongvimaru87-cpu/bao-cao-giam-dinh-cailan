#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Deliver Cảng Cái Lân report (Text + DOCX + PDF) to Telegram -5521925422,
fetch Step 2 APEX INSPECT (-5293806245) field photos/videos, and save threaded
Outlook Draft (survey@apexinspect.com.vn).
"""

import os
import sys

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)

APEX_SHARED_SCRIPTS = "/Users/macbook/Antigravity/APEX/scripts"
if APEX_SHARED_SCRIPTS not in sys.path:
    sys.path.insert(0, APEX_SHARED_SCRIPTS)

from apex_telegram_delivery import run_delivery_cli
from cailan_state import get_vessel_record, load_processed_batches, save_processed_batches


def main():
    run_delivery_cli(
        description="Deliver Cảng Cái Lân report (Text + DOCX + PDF), Step 2 field media, and Outlook Draft",
        source_chat_id="-5287219430",
        target_chat_id="-5521925422",
        tmp_dir="/tmp/apex_survey_cailan",
        default_recipient_org="Công ty Cổ phần Cảng Quảng Ninh",
        default_port="Cảng Cái Lân",
        is_cailan=True,
        load_batches_fn=load_processed_batches,
        save_batches_fn=save_processed_batches,
        get_vessel_record_fn=get_vessel_record,
    )


if __name__ == "__main__":
    main()
