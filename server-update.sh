#!/usr/bin/env bash
set -euo pipefail

cd "$(dirname "$0")"

if ! command -v git >/dev/null 2>&1; then
  echo "未检测到 Git，请先执行：sudo apt update && sudo apt install -y git"
  exit 1
fi

if [ ! -d .git ]; then
  echo "当前目录不是 Git 仓库，请先从 GitHub clone 项目。"
  exit 1
fi

BRANCH="${DEPLOY_BRANCH:-main}"
BACKUP_NAME="asset-recovery-$(date +%Y%m%d-%H%M%S).db"

if docker ps --format '{{.Names}}' | grep -qx 'zichanbaoquan-web'; then
  echo "正在备份服务器数据库：$BACKUP_NAME"
  docker exec -e BACKUP_NAME="$BACKUP_NAME" zichanbaoquan-web python -c \
    "import os,sqlite3,pathlib; p=pathlib.Path('/data/backups'); p.mkdir(exist_ok=True); s=sqlite3.connect('/data/asset_recovery.db'); d=sqlite3.connect(str(p/os.environ['BACKUP_NAME'])); s.backup(d); d.close(); s.close()"
fi

echo "正在从 GitHub 拉取 $BRANCH 分支..."
git fetch origin "$BRANCH"
git pull --ff-only origin "$BRANCH"

chmod +x deploy.sh server-update.sh
./deploy.sh

echo "数据库备份保存在 Docker 数据卷的 /data/backups 目录。"
