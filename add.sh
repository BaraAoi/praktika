#!/usr/bin/env bash
# Быстро добавить файлы в репозиторий и запушить.
# Использование:
#   ./add.sh                  — добавить всё + коммит + пуш
#   ./add.sh путь1 путь2      — добавить только указанные файлы/папки
#   ./add.sh -m "текст" ...   — свой текст коммита
set -euo pipefail

cd "$(dirname "$0")"

MSG="add files: $(date '+%Y-%m-%d %H:%M')"
PATHS=()
while [ $# -gt 0 ]; do
  case "$1" in
    -m) MSG="$2"; shift 2 ;;
    *)  PATHS+=("$1"); shift ;;
  esac
done

if [ ${#PATHS[@]} -eq 0 ]; then
  git add -A
else
  git add -- "${PATHS[@]}"
fi

if git diff --cached --quiet; then
  echo "Нечего коммитить — изменений нет."
  exit 0
fi

git commit -m "$MSG"
BRANCH="$(git rev-parse --abbrev-ref HEAD)"
git push origin "$BRANCH"
echo "Готово: $(git rev-parse --short HEAD) на ветке $BRANCH"
