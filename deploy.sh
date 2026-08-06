#!/usr/bin/env bash
set -euo pipefail

cd "$(dirname "$0")"

if ! command -v docker >/dev/null 2>&1; then
  echo "未检测到 Docker，请先安装并启动 Docker。"
  exit 1
fi

if docker compose version >/dev/null 2>&1; then
  COMPOSE=(docker compose)
elif command -v docker-compose >/dev/null 2>&1; then
  COMPOSE=(docker-compose)
else
  echo "未检测到 docker compose。"
  exit 1
fi

if [ ! -f .env ]; then
  if command -v openssl >/dev/null 2>&1; then
    SECRET_VALUE="$(openssl rand -hex 32)"
  else
    SECRET_VALUE="$(od -An -N32 -tx1 /dev/urandom | tr -d ' \n')"
  fi
  umask 077
  printf 'SECRET_KEY=%s\n' "$SECRET_VALUE" > .env
  echo "已生成 .env 会话密钥。"
fi

echo "正在构建新镜像..."
"${COMPOSE[@]}" build

echo "正在替换旧容器..."
docker rm -f zichanbaoquan-web >/dev/null 2>&1 || true
"${COMPOSE[@]}" up -d --force-recreate

echo "等待服务健康检查..."
for attempt in $(seq 1 40); do
  if curl -fsS http://127.0.0.1:8001/api/auth/me >/dev/null 2>&1; then
    echo "部署完成：http://服务器公网IP:8001"
    "${COMPOSE[@]}" ps
    exit 0
  fi
  sleep 2
done

echo "服务未在预期时间内就绪，最近日志如下："
docker logs --tail 120 zichanbaoquan-web || true
exit 1
