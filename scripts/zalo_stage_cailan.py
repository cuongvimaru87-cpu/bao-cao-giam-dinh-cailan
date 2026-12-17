#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Cảng Cái Lân Zalo Web CDP Draft + Finder Folder Opener + Step 5 Notice entrypoint."""

import sys

APEX_SHARED_SCRIPTS = "/Users/macbook/Antigravity/APEX/scripts"
if APEX_SHARED_SCRIPTS not in sys.path:
    sys.path.insert(0, APEX_SHARED_SCRIPTS)

import apex_zalo_core as _core
from apex_zalo_core import (
    DEFAULT_CDP_PORT,
    REQUIRED_OWNER_NAME,
    ZALO_PROFILE_DIR,
    copy_pdf_to_clipboard,
    open_finder_folder,
)

TMP_REPORT_DIR = "/tmp/apex_survey_cailan"
DEFAULT_GROUP_NAME = "Báo cáo CẢNG CÁI LÂN - APEX"
TELEGRAM_TARGET_CHAT_ID = "-5521925422"


def stage_to_tmp(pdf_path=None, text_content="", docx_path=None, tmp_dir=TMP_REPORT_DIR, clean=True, preserve_prefixes=()):
    return _core.stage_to_tmp(
        pdf_path=pdf_path,
        text_content=text_content,
        docx_path=docx_path,
        tmp_dir=tmp_dir,
        clean=clean,
        preserve_prefixes=preserve_prefixes,
    )


def stage_zalo_web_draft(
    text_content,
    group_name=DEFAULT_GROUP_NAME,
    owner_name=REQUIRED_OWNER_NAME,
    profile_dir=ZALO_PROFILE_DIR,
    cdp_port=DEFAULT_CDP_PORT,
):
    return _core.stage_zalo_web_draft(
        text_content=text_content,
        group_name=group_name,
        owner_name=owner_name,
        profile_dir=profile_dir,
        cdp_port=cdp_port,
    )


def approve_and_send_zalo(
    pdf_path=None,
    group_name=DEFAULT_GROUP_NAME,
    owner_name=REQUIRED_OWNER_NAME,
    profile_dir=ZALO_PROFILE_DIR,
    cdp_port=DEFAULT_CDP_PORT,
):
    return _core.approve_and_send_zalo(
        group_name=group_name,
        pdf_path=pdf_path,
        owner_name=owner_name,
        profile_dir=profile_dir,
        cdp_port=cdp_port,
    )


def main():
    _core.run_cli(
        description="Stage Cảng Cái Lân report + field media to /tmp/apex_survey_cailan, open Finder & Zalo Web Draft",
        default_tmp_dir=TMP_REPORT_DIR,
        default_group_name=DEFAULT_GROUP_NAME,
        default_target_chat_id=TELEGRAM_TARGET_CHAT_ID,
    )


if __name__ == "__main__":
    main()
