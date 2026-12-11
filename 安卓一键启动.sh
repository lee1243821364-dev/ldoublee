#!/usr/bin/env bash
# =====================================================================
# 安卓 Termux 一键托管脚本（同时运行 8088 与 8090，带崩溃自动重启）
# 用法：
#   bash 安卓一键启动.sh          # 启动（默认）
#   bash 安卓一键启动.sh status   # 查看运行状态与访问地址
#   bash 安卓一键启动.sh stop     # 停止全部服务
# =====================================================================

set -u
BASE_DIR="$(cd "$(dirname "$0")" && pwd)"
PID_DIR="$BASE_DIR/.pids"
LOG_DIR="$BASE_DIR/logs"
mkdir -p "$PID_DIR" "$LOG_DIR"

SCRIPT_A="$BASE_DIR/启动开封空气统计.command"
SCRIPT_B="$BASE_DIR/全市周月排名统计.command"

print_urls() {
  echo "----------------------------------------------------"
  echo "本机访问："
  echo "  24小时统计 : http://127.0.0.1:8088"
  echo "  全市周月排名: http://127.0.0.1:8090"

  LAN_IP=""
  TS_IP=""
  if command -v ip >/dev/null 2>&1; then
    LAN_IP="$(ip -4 addr show 2>/dev/null | awk '/inet / && $2 !~ /^127\./ && $2 !~ /^100\./ {sub(/\/.*/, "", $2); print $2; exit}')"
    TS_IP="$(ip -4 addr show 2>/dev/null | awk '/inet 100\./ {sub(/\/.*/, "", $2); print $2; exit}')"
  elif command -v ifconfig >/dev/null 2>&1; then
    LAN_IP="$(ifconfig 2>/dev/null | awk '/inet / && $2 !~ /^127\./ && $2 !~ /^100\./ {print $2; exit}')"
    TS_IP="$(ifconfig 2>/dev/null | awk '/inet 100\./ {print $2; exit}')"
  fi

  if [ -n "$LAN_IP" ]; then
    echo "同 WiFi 手机访问："
    echo "  24小时统计 : http://${LAN_IP}:8088"
    echo "  全市周月排名: http://${LAN_IP}:8090"
  fi
  if [ -n "$TS_IP" ]; then
    echo "Tailscale 异地访问："
    echo "  24小时统计 : http://${TS_IP}:8088"
    echo "  全市周月排名: http://${TS_IP}:8090"
  fi
  echo "----------------------------------------------------"
}

stop_services() {
  for f in "$PID_DIR"/*.pid; do
    [ -f "$f" ] || continue
    pid="$(cat "$f" 2>/dev/null || true)"
    if [ -n "$pid" ] && kill -0 "$pid" 2>/dev/null; then
      kill "$pid" 2>/dev/null || true
    fi
    rm -f "$f"
  done
  for f in "$PID_DIR"/*.py.pid; do
    [ -f "$f" ] || continue
    pid="$(cat "$f" 2>/dev/null || true)"
    if [ -n "$pid" ] && kill -0 "$pid" 2>/dev/null; then
      kill "$pid" 2>/dev/null || true
    fi
    rm -f "$f"
  done
  echo "已停止全部空气质量统计服务。"
}

start_watchdog() {
  local name="$1"
  local script="$2"
  local logfile="$3"
  nohup bash -c '
    while true; do
      echo "[$(date "+%Y-%m-%d %H:%M:%S")] 启动 '"$name"' ..." >> "'"$logfile"'"
      NO_BROWSER=1 python3 "'"$script"'" >> "'"$logfile"'" 2>&1 &
      PY_PID=$!
      echo "$PY_PID" > "'"$PID_DIR/${name}.py.pid"'"
      wait "$PY_PID"
      echo "[$(date "+%Y-%m-%d %H:%M:%S")] '"$name"' 已退出，5秒后自动重启..." >> "'"$logfile"'"
      sleep 5
    done
  ' >/dev/null 2>&1 &
  echo $! > "$PID_DIR/${name}.pid"
}

start_git_autosync() {
  local logfile="$LOG_DIR/sync.log"
  nohup bash -c '
    cd "'"$BASE_DIR"'" || exit 1
    while true; do
      sleep 60
      if git fetch origin main >/dev/null 2>&1; then
        LOCAL="$(git rev-parse HEAD 2>/dev/null || true)"
        REMOTE="$(git rev-parse origin/main 2>/dev/null || true)"
        if [ -n "$LOCAL" ] && [ -n "$REMOTE" ] && [ "$LOCAL" != "$REMOTE" ]; then
          echo "[$(date "+%Y-%m-%d %H:%M:%S")] 检测到远程更新 ($LOCAL -> $REMOTE)，正在拉取..." >> "'"$logfile"'"
          if git pull --ff-only origin main >> "'"$logfile"'" 2>&1; then
            echo "[$(date "+%Y-%m-%d %H:%M:%S")] 更新成功，正在重启 8088/8090 服务..." >> "'"$logfile"'"
            for pf in "'"$PID_DIR"'"/*.py.pid; do
              [ -f "$pf" ] || continue
              pid="$(cat "$pf" 2>/dev/null || true)"
              if [ -n "$pid" ] && kill -0 "$pid" 2>/dev/null; then
                kill "$pid" 2>/dev/null || true
              fi
            done
          else
            echo "[$(date "+%Y-%m-%d %H:%M:%S")] git pull 失败，请检查同步日志。" >> "'"$logfile"'"
          fi
        fi
      fi
    done
  ' >/dev/null 2>&1 &
  echo $! > "$PID_DIR/git_sync.pid"
}

check_status() {
  local a_ok="未运行"
  local b_ok="未运行"
  local s_ok="未运行"
  pgrep -f "启动开封空气统计.command" >/dev/null 2>&1 && a_ok="运行中 (端口 8088)"
  pgrep -f "全市周月排名统计.command" >/dev/null 2>&1 && b_ok="运行中 (端口 8090)"
  if [ -f "$PID_DIR/git_sync.pid" ] && kill -0 "$(cat "$PID_DIR/git_sync.pid" 2>/dev/null || echo 0)" 2>/dev/null; then
    s_ok="运行中 (每60秒检测更新)"
  fi
  echo "24小时统计服务  : $a_ok"
  echo "全市周月排名服务: $b_ok"
  echo "Git 自动同步    : $s_ok"
  print_urls
}

start_services() {
  if ! command -v python3 >/dev/null 2>&1; then
    echo "错误：未检测到 python3，请先执行：pkg install python -y"
    exit 1
  fi
  if ! python3 -c "import openpyxl" >/dev/null 2>&1; then
    echo "提示：未检测到 openpyxl，正在自动安装..."
    pip install openpyxl || { echo "安装失败，请手动执行：pip install openpyxl"; exit 1; }
  fi
  if [ ! -f "$SCRIPT_A" ] || [ ! -f "$SCRIPT_B" ]; then
    echo "错误：当前目录缺少 .command 文件，请确认已完整复制目录。"
    exit 1
  fi

  if command -v termux-wake-lock >/dev/null 2>&1; then
    termux-wake-lock
  fi

  stop_services >/dev/null 2>&1
  start_watchdog "daily_8088" "$SCRIPT_A" "$LOG_DIR/daily.log"
  start_watchdog "city_8090" "$SCRIPT_B" "$LOG_DIR/city.log"
  if command -v git >/dev/null 2>&1 && [ -d "$BASE_DIR/.git" ]; then
    start_git_autosync
  fi
  sleep 1.5
  echo "两个服务已全部在后台启动（带防崩溃自动重启）！"
  echo "日志文件：$LOG_DIR/daily.log 与 $LOG_DIR/city.log"
  check_status
}

case "${1:-start}" in
  start)  start_services ;;
  stop)   stop_services ;;
  status) check_status ;;
  *)
    echo "用法：bash $0 [start|status|stop]"
    exit 1
    ;;
esac
