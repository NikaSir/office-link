#!/bin/bash
set -eu
support="$(cd "$(/usr/bin/dirname "$0")" && pwd -P)"
name=NikaS_1C_Word.dotm
src="$support/OfficeLink_Word.dotm"
# The source checkout retains the original template; installed template name stays compatible.
[ -f "$src" ] || src="$support/$name"
release_hash='98de3c9ed0f0039f584b8bb8dc30c487c97c85573a6237668e09f24bbaf8493b'
mode="${1:-}"
fail(){ echo "$*" >&2; exit 1; }
cancel(){ echo "Операция отменена."; exit 0; }
file_hash(){
  [ -f "$1" ] && [ ! -L "$1" ] || return 1
  local digest
  digest="$(/usr/bin/shasum -a 256 < "$1")" || return 1
  printf '%s\n' "${digest%% *}"
}
known_hash(){
  case "$1" in
    "$release_hash"|\
    222e1237163bb8a822fac6b45e146d0d6bb8694ea75fbe8ac9159cc8b8970db4|\
    005920f274434de69357b94f70dcb24ad0711302dcb1e3dfe9d33e4aeb0f006e|\
    e346935826d685f4ddeed99913ca9455b2eb0564ea4a624b99f904b687a9f083) return 0 ;;
    *) return 1 ;;
  esac
}

case "$mode" in install|remove) ;; *) fail "Открой файл установки или удаления шаблона Word." ;; esac
[ "$(/usr/bin/uname -s)" = Darwin ] || fail "Этот установщик предназначен для macOS."
if /usr/bin/pgrep -x 'Microsoft Word' >/dev/null; then
  fail "Сохрани документы, закрой Word через ⌘Q и запусти установщик снова."
fi
group="$HOME/Library/Group Containers/UBF8T346G9.Office"
if [ "$mode" = install ]; then
  [ -r "$src" ] || fail "Распакуй архив целиком."
  [ "$(file_hash "$src")" = "$release_hash" ] || fail "Контрольная сумма шаблона не соответствует этому выпуску."
  [ -d "$group" ] || fail "Запусти установленный Word хотя бы один раз, затем закрой его и повтори установку."
fi

# Finder can show localized labels for the real directories.
candidate_count=0
detected=""
default_startup=""
for content in "$group/User Content.localized" "$group/User Content"; do
  [ -d "$content" ] || continue
  for startup in "$content/Startup.localized" "$content/Startup" "$content/Start-up"; do
    [ -d "$startup" ] || continue
    if [ -z "$default_startup" ]; then default_startup="$startup/Word"; fi
    for site in "$startup/Word" "$startup/Word.localized"; do
      [ -d "$site" ] || continue
      detected="$site"
      candidate_count=$((candidate_count + 1))
    done
  done
done
dest=""
if [ "$candidate_count" -eq 1 ]; then
  dest="$detected"
elif [ "$candidate_count" -eq 0 ]; then
  dest="$default_startup"
fi

choose_folder(){
  /usr/bin/osascript - <<'APPLESCRIPT'
try
  return POSIX path of (choose folder with prompt "Выбери папку автозагрузки Word (Word → Настройки → Расположение файлов)")
on error errorMessage number errorNumber
  if errorNumber is -128 then return "cancelled"
  error errorMessage number errorNumber
end try
APPLESCRIPT
}
if [ -n "$dest" ]; then
  response="$(/usr/bin/osascript - "$dest" "$mode" <<'APPLESCRIPT'
on run argv
  set actionLabel to "Установить"
  if item 2 of argv is "remove" then set actionLabel to "Удалить"
  try
    set d to display dialog ("Папка автозагрузки Word:" & return & (item 1 of argv)) buttons {"Отмена", "Другая папка", actionLabel} default button actionLabel cancel button "Отмена" with title "Ссылки 1С"
    return button returned of d
  on error errorMessage number errorNumber
    if errorNumber is -128 then return "cancelled"
    error errorMessage number errorNumber
  end try
end run
APPLESCRIPT
)" || fail "Не удалось показать диалог выбора папки Word."
  case "$response" in
    cancelled) cancel ;;
    "Другая папка") dest="$(choose_folder)" || fail "Не удалось выбрать папку Word." ;;
    "Установить"|"Удалить") ;;
    *) fail "Не удалось получить выбор папки Word." ;;
  esac
else
  echo "Выбери папку автозагрузки. Её путь указан в Word → Настройки → Расположение файлов."
  dest="$(choose_folder)" || fail "Не удалось выбрать папку Word."
fi
[ "$dest" != cancelled ] || cancel
[ -n "$dest" ] || fail "Папка не выбрана."
if [ ! -d "$dest" ]; then
  if [ "$mode" = remove ]; then echo "В выбранной папке этот шаблон отсутствует."; exit 0; fi
  /bin/mkdir "$dest" || fail "Не удалось создать папку Word: $dest"
fi
dest="$(cd "$dest" && pwd -P)" || fail "Не удалось открыть выбранную папку Word."
dst="${dest%/}/$name"
[ ! -L "$dst" ] || fail "Путь занят символической ссылкой: $dst"
installed_hash=""
if [ -e "$dst" ]; then
  installed_hash="$(file_hash "$dst")" || fail "Не удалось проверить файл: $dst"
  known_hash "$installed_hash" || fail "В папке есть неопознанный файл $name. Проверь его отдельно."
fi
if [ "$mode" = remove ]; then
  if [ -n "$installed_hash" ]; then
    [ "$(file_hash "$dst")" = "$installed_hash" ] || fail "Перед удалением файл шаблона изменился: $dst"
    /bin/rm "$dst" || fail "Не удалось удалить шаблон: $dst"
    echo "Шаблон удалён из Word."
  else
    echo "В выбранной папке этот шаблон отсутствует."
  fi
  exit 0
fi
if [ "$installed_hash" = "$release_hash" ]; then
  echo "Эта версия уже установлена."
  exit 0
fi

tempdir="$(/usr/bin/mktemp -d "${dest%/}/.nikas-1c.XXXXXXXX")" || fail "Не удалось подготовить копию шаблона."
pending_backup=""
cleanup(){
  /bin/rm -f "$tempdir/$name" || true
  /bin/rmdir "$tempdir" 2>/dev/null || true
  if [ -n "$pending_backup" ]; then
    /bin/rm -f "$pending_backup/$name" || true
    /bin/rmdir "$pending_backup" 2>/dev/null || true
  fi
}
trap cleanup EXIT
/usr/bin/ditto --rsrc --extattr --qtn "$src" "$tempdir/$name" || fail "Не удалось подготовить копию шаблона."
[ "$(file_hash "$tempdir/$name")" = "$release_hash" ] || fail "Контрольная сумма копии шаблона не совпала."

if [ -n "$installed_hash" ]; then
  backup_root="$HOME/Library/Application Support/NikaS 1C Office Backups"
  case "$backup_root/" in "${dest%/}/"*) fail "Для резервной копии нужна папка вне автозагрузки Word." ;; esac
  /bin/mkdir -p "$backup_root" || fail "Не удалось создать папку резервных копий."
  backup_root="$(cd "$backup_root" && pwd -P)" || fail "Не удалось открыть папку резервных копий."
  case "$backup_root/" in "${dest%/}/"*) fail "Для резервной копии нужна папка вне автозагрузки Word." ;; esac
  pending_backup="$(/usr/bin/mktemp -d "$backup_root/Word-template.XXXXXXXX")" || fail "Не удалось подготовить резервную копию."
  /usr/bin/ditto --rsrc --extattr --qtn "$dst" "$pending_backup/$name" || fail "Не удалось сохранить резервную копию."
  [ "$(file_hash "$pending_backup/$name")" = "$installed_hash" ] || fail "Контрольная сумма резервной копии не совпала."
  echo "Резервная копия сохранена в $pending_backup/$name"
  pending_backup=""
  [ "$(file_hash "$dst")" = "$installed_hash" ] || fail "За время установки файл шаблона изменился: $dst"
  /bin/mv -f "$tempdir/$name" "$dest" || fail "Не удалось обновить шаблон в выбранной папке."
  echo "Шаблон обновлён. Открой Word → Главная → 1С → Вставить ссылку 1С."
else
  /bin/ln "$tempdir/$name" "$dest" || fail "Не удалось поместить шаблон в выбранную папку."
  echo "Шаблон установлен. Открой Word → Главная → 1С → Вставить ссылку 1С."
fi
