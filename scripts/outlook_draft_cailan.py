#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Cảng Cái Lân Outlook Draft & Threaded Reply-All entrypoint (delegates to apex_outlook_core)."""

import os
import sys

APEX_SHARED_SCRIPTS = "/Users/macbook/Antigravity/APEX/scripts"
if APEX_SHARED_SCRIPTS not in sys.path:
    sys.path.insert(0, APEX_SHARED_SCRIPTS)

import apex_outlook_core as _core
from apex_outlook_core import (
    DEFAULT_FROM_ADDR,
    DEFAULT_SIGNATURE_NAME,
    FALLBACK_APEX_SIGNATURE_HTML,
    GRAPH_BASE,
    TOKEN_PATH,
    _http_json,
    check_connection,
    get_outlook_signature_html,
    get_valid_access_token,
    poll_device_auth,
    start_device_auth,
)

DEFAULT_PORT_NAME = "Cảng Cái Lân"
DEFAULT_RECIPIENT_ORG = "Công ty Cổ phần Cảng Quảng Ninh"


def build_draft_content(
    vessel_name,
    seq,
    stage,
    date_str="",
    port_name="",
    recipient_org=DEFAULT_RECIPIENT_ORG,
    summary_text="",
    include_signature=True,
    sig_name=DEFAULT_SIGNATURE_NAME,
    allow_launch=False,
    video_drive_url="",
    video_count=0,
):
    return _core.build_draft_content(
        vessel_name=vessel_name,
        seq=seq,
        stage=stage,
        date_str=date_str,
        port_name=port_name,
        recipient_org=recipient_org,
        default_port=DEFAULT_PORT_NAME,
        is_cailan=True,
        summary_text=summary_text,
        include_signature=include_signature,
        sig_name=sig_name,
        allow_launch=allow_launch,
        video_drive_url=video_drive_url,
        video_count=video_count,
    )


def create_outlook_draft(
    pdf_path,
    vessel_name,
    seq,
    stage,
    date_str="",
    port_name="",
    from_addr=DEFAULT_FROM_ADDR,
    to_addrs=None,
    cc_addrs=None,
    recipient_org=DEFAULT_RECIPIENT_ORG,
    summary_text="",
    include_signature=True,
    sig_name=DEFAULT_SIGNATURE_NAME,
    reply_all=True,
    activate_outlook=False,
    open_web=False,
    extra_pdf_paths=None,
    video_drive_url="",
    video_count=0,
    **_extra,
):
    return _core.create_outlook_draft(
        pdf_path=pdf_path,
        vessel_name=vessel_name,
        seq=seq,
        stage=stage,
        date_str=date_str,
        port_name=port_name,
        from_addr=from_addr,
        to_addrs=to_addrs,
        cc_addrs=cc_addrs,
        recipient_org=recipient_org,
        default_port=DEFAULT_PORT_NAME,
        is_cailan=True,
        summary_text=summary_text,
        include_signature=include_signature,
        sig_name=sig_name,
        reply_all=reply_all,
        activate_outlook=activate_outlook,
        open_web=open_web,
        extra_pdf_paths=extra_pdf_paths,
        video_drive_url=video_drive_url,
        video_count=video_count,
    )


def main():
    _core.run_cli(
        description="Manage APEX Outlook connection & Cảng Cái Lân Draft / Reply-All creation (Draft-only)",
        default_recipient_org=DEFAULT_RECIPIENT_ORG,
        default_port=DEFAULT_PORT_NAME,
        is_cailan=True,
        stage_choices=("INITIAL", "INTERMEDIATE", "FINAL"),
    )


if __name__ == "__main__":
    main()
