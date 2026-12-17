#!/bin/zsh
# Launch Google Chrome on ZaloApexProfile with CDP remote debugging enabled for Bước 5 automation.
open -na "Google Chrome" --args \
  --user-data-dir="/Users/macbook/Library/Application Support/ZaloApexProfile" \
  --remote-debugging-port=9222 \
  "https://chat.zalo.me"
