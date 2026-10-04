#!/usr/bin/env bash
# 일정 알림을 mh_bot 의 systemd --user 타이머로 배포한다 (멱등). 발송은 하지 않는다.
set -euo pipefail
HOST="${MHBOT_HOST:-mh_bot@100.103.20.9}"
SRC="$(cd "$(dirname "$0")/.." && pwd)"
DST='$HOME/projects/Project_HighSchool_apply_Dashboard'

ssh -o BatchMode=yes "$HOST" "mkdir -p $DST/generators $DST/logs ~/.config/systemd/user"
# schedule_alert.py 가 import 하는 것은 schedule_schema.py 뿐 (auto_sync 는 이 PC 전용)
rsync -a -e "ssh -o BatchMode=yes" "$SRC/generators/schedule_alert.py" "$SRC/generators/schedule_schema.py" \
    "$HOST:projects/Project_HighSchool_apply_Dashboard/generators/"
rsync -a -e "ssh -o BatchMode=yes" "$SRC/deploy/mhbot/schedule-alert.service" "$SRC/deploy/mhbot/schedule-alert.timer" \
    "$HOST:.config/systemd/user/"
ssh -o BatchMode=yes "$HOST" 'systemctl --user daemon-reload && systemctl --user enable --now schedule-alert.timer && systemctl --user list-timers | grep schedule-alert'
