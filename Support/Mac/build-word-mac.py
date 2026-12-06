#!/usr/bin/env python3
"""Update the packaged Word for Mac template after editing VBA or messages.

Run `python3 build-word-mac.py` next to the .bas and .dotm files. Use
`--check` to verify that both files already contain the generated output.
The script uses the project's existing template as a carrier and preserves
all parts other than the regenerated VBA source stream. It does not open Word.
"""

import argparse
from collections import defaultdict
from io import BytesIO
from pathlib import Path
import re
import struct
from zipfile import ZipFile


MESSAGES = {
    "ntCaption": "Вставить ссылку 1С · 1.1.4",
    "ntStage": "Этап: ",
    "ntErrorCode": "Код ошибки Office: ",
    "ntOfficeApp": "Определение приложения Office",
    "ntInsertionRange": "Определение места вставки",
    "ntCursorMoved": "Курсор переместился. Щёлкните в нужном месте текста и снова нажмите кнопку.",
    "ntClipboardStage": "Чтение буфера обмена",
    "ntParseStage": "Проверка ссылки 1С",
    "ntInsertStage": "Вставка гиперссылки",
    "ntMoveStage": "Перемещение курсора за ссылку",
    "ntInsertedCursorFailed": "Ссылка вставлена. Щёлкните после неё, чтобы продолжить ввод. Если хотите убрать ссылку, нажмите «Отменить».",
    "ntInsertFailed": "Office не удалось завершить вставку ссылки. Проверьте, можно ли редактировать текст, и щёлкните в нужном месте. Если часть текста уже вставлена, перед повтором нажмите «Отменить».",
    "ntPlatform": "Для запуска макроса в Windows требуется 64-разрядная версия Microsoft Office. Разрядность Office указана в сведениях о программе.",
    "ntTooLong": "Скопирован слишком длинный текст. Скопируйте только одну ссылку 1С.",
    "ntEmptyClipboard": "Буфер обмена пуст. Скопируйте в 1С внешнюю ссылку и снова нажмите кнопку.",
    "ntControlInText": "В скопированном тексте есть служебный, скрытый или повреждённый символ. Скопируйте внешнюю ссылку из 1С ещё раз.",
    "ntExternalOnly": "Скопируйте в 1С полную внешнюю ссылку, которая начинается с e1c://. Внутреннему пути e1cib/ нужен полный адрес базы. Обычную веб-ссылку можно вставить прямо в текст.",
    "ntMultipleLinks": "В буфере обмена несколько ссылок 1С. Скопируйте одну ссылку.",
    "ntIncomplete": "Ссылка 1С обрывается. Скопируйте внешний адрес целиком.",
    "ntWhitespace": "В адресе есть пробел, перенос строки, скрытый символ или лишний текст после ссылки. Скопируйте адрес целиком без подписи. Пробел в адресе может быть записан как %20.",
    "ntMarkup": "Скопируйте адрес без обратных косых черт, угловых скобок, кавычек и разметки.",
    "ntInvalidPercent": "В адресе после знака процента должны стоять две шестнадцатеричные цифры. Скопируйте внешнюю ссылку из 1С ещё раз.",
    "ntUserInfo": "Часть адреса с именем сервера или базы содержит знак @. Скопируйте внешнюю ссылку без имени пользователя.",
    "ntMissingServer": "После e1c:// отсутствует адрес сервера или базы. Скопируйте полную внешнюю ссылку.",
    "ntTitleSeparator": "Поставьте двоеточие между названием и ссылкой, например «Задача: e1c://…». Можно скопировать только адрес.",
    "ntExtraLines": "Поместите название на одной строке, а ссылку — на следующей. Можно скопировать только адрес.",
    "ntEmptyTitle": "Перед ссылкой указано пустое название. Скопируйте только адрес.",
    "ntOfficeName": "Определение имени приложения Office",
    "ntProtectedView": "Документ открыт в режиме защищённого просмотра. Откройте документ, в котором разрешено редактирование.",
    "ntOpenDocument": "Откройте документ Word, в котором можно редактировать текст.",
    "ntWordCursor": "Определение документа Word и положения курсора",
    "ntOutlookWindow": "Определение активного окна Outlook",
    "ntNewOrReply": "Создайте письмо или откройте ответ в классическом Outlook.",
    "ntWindowType": "Проверка типа окна Outlook",
    "ntSeparateDraft": "Получение письма в отдельном окне",
    "ntInlineDraft": "Получение ответа в области чтения",
    "ntOpenCompose": "Откройте окно редактирования письма в классическом Outlook.",
    "ntClickDraft": "Создайте письмо или начните ответ и щёлкните в тексте. Если вы отвечаете в области чтения и поле ввода недоступно, откройте ответ в отдельном окне.",
    "ntMailType": "Проверка типа элемента Outlook",
    "ntMailOnly": "Эта кнопка вставляет ссылки в электронные письма. Откройте черновик письма.",
    "ntMailState": "Проверка состояния письма",
    "ntAlreadySent": "Это письмо уже отправлено или получено. Создайте новое письмо или ответ.",
    "ntMailFormat": "Проверка формата письма",
    "ntChooseFormat": "На вкладке «Формат текста» выберите HTML или RTF и снова нажмите кнопку.",
    "ntSeparateEditor": "Получение редактора письма в отдельном окне",
    "ntInlineEditor": "Получение редактора ответа в области чтения",
    "ntNoEditor": "Текст письма недоступен для редактирования. Откройте черновик в отдельном окне, щёлкните в тексте и снова нажмите кнопку.",
    "ntHost": "Запустите макрос в Word или классическом Outlook.",
    "ntClickText": "Щёлкните в том месте текста, куда хотите вставить ссылку.",
    "ntSelectionDoc": "Определение документа, в котором стоит курсор",
    "ntWrongEditor": "Курсор находится в другом окне. Щёлкните в тексте нужного документа или письма.",
    "ntReadOnly": "Документ или письмо открыто только для чтения.",
    "ntProtectedDocument": "Редактирование документа ограничено. Выберите документ или область, где можно вводить текст.",
    "ntSelectionBounds": "Проверка выделения и положения курсора",
    "ntCollapsedCursor": "Щёлкните один раз в месте вставки, чтобы снять выделение с текста или объекта.",
    "ntBodyArea": "Проверка области письма",
    "ntBodyCursor": "Поставьте курсор в основной текст письма.",
    "ntOrdinaryText": "Поставьте курсор в обычный текст, вне поля, гиперссылки, элемента управления или знака конца строки таблицы.",
    "ntBeforeCellEnd": "Поставьте курсор внутри ячейки таблицы перед знаком её конца.",
    "ntNoPosition": "Office не удалось определить место вставки ссылки.",
    "ntFirstWindow": "Первое окно редактора",
    "ntActiveEditorWindow": "Активное окно редактора",
    "ntAppCursor": "Активное окно приложения",
    "ntNoCursor": "курсор недоступен",
    "ntCheckOwner": " (проверка документа)",
    "ntOtherDocument": "курсор находится в другом документе",
    "ntClickAgain": "Щёлкните в тексте письма и снова нажмите кнопку.",
    "ntOutlookCursor": "Определение положения курсора в письме Outlook",
    "ntCheckReadOnly": "Проверка режима чтения",
    "ntCheckProtection": "Проверка защиты документа",
    "ntCheckContext": "Проверка положения курсора",
    "ntCheckCell": "Проверка положения курсора в ячейке",
    "ntCloseTemp": "Word не удалось подтвердить закрытие временного документа. Ссылка не вставлена. Если временный документ ещё открыт, закройте его без сохранения и повторите вставку.",
    "ntRestoreCursor": "Word не удалось восстановить положение курсора. Ссылка не вставлена. Щёлкните в нужном месте документа и снова нажмите кнопку.",
    "ntMacRead": "Word для Mac не удалось прочитать текст из буфера обмена. Скопируйте внешнюю ссылку в 1С и снова нажмите кнопку.",
    "ntClipboardBusy": "Буфер обмена занят. Подождите несколько секунд и повторите вставку.",
    "ntNoText": "В буфере обмена нет текста. Скопируйте внешнюю ссылку в 1С.",
    "ntWinRead": "Windows не удалось прочитать текст из буфера обмена. Скопируйте ссылку в 1С ещё раз.",
    "ntInvalidBuffer": "Буфер обмена пуст или содержит повреждённый текст. Скопируйте ссылку в 1С ещё раз.",
    "ntWinLock": "Windows не удалось получить доступ к тексту в буфере обмена. Скопируйте ссылку ещё раз.",
    "ntInvalidTermination": "Скопированный текст слишком длинный или повреждён. Скопируйте только одну внешнюю ссылку 1С.",
}


BAS_NAME = "NikaS_1C_Link_x64_v1.1.4.bas"
DOTM_NAME = "NikaS_1C_Word.dotm"
MODULE_NAME = "NikaS_1C_Link_x64"
SECTOR = 512
END_OF_CHAIN = 0xFFFFFFFE
FREE_SECTOR = 0xFFFFFFFF
FAT_SECTOR = 0xFFFFFFFD


def generate_bas(current):
    source = current.decode("ascii").replace("\r\n", "\n")
    enum = re.search(r"^Private Enum NikaS_MessageId\n(.*?)^End Enum$", source, re.M | re.S)
    if enum is None or list(MESSAGES) != enum.group(1).split():
        raise ValueError("Список сообщений отличается от NikaS_MessageId в .bas.")
    marker = "Private Function NikaS_Text(ByVal id As NikaS_MessageId) As String\n"
    prefix, found, previous = source.partition(marker)
    if not found or not previous.rstrip().endswith("End Function"):
        raise ValueError("Не найдено ожидаемое окончание .bas с функцией NikaS_Text.")
    if previous.rstrip().count("End Function") != 1:
        raise ValueError("NikaS_Text должна быть последней функцией модуля.")
    lines = [marker.rstrip(), "    Dim units As String", "    Select Case id"]
    for key, message in MESSAGES.items():
        units = message.encode("utf-16be").hex().upper()
        lines.append(f"        Case {key}")
        for start in range(0, len(units), 88):
            operation = "units = " if start == 0 else "    & "
            continuation = " _" if start + 88 < len(units) else ""
            lines.append(f'            {operation}"{units[start:start+88]}"{continuation}')
    lines.extend([
        "    End Select",
        "    Dim i As Long",
        "    Dim value As String",
        "    For i = 1 To Len(units) Step 4",
        '        value = value & ChrW$(CLng("&H" & Mid$(units, i, 4)))',
        "    Next i",
        "    NikaS_Text = value",
        "End Function",
        "",
    ])
    return (prefix + "\n".join(lines)).replace("\n", "\r\n").encode("ascii")


def compress_vba(source):
    """Compress into MS-OVBA chunks. A full incompressible chunk is stored raw."""
    result = bytearray(b"\x01")
    for chunk_start in range(0, len(source), 4096):
        raw = source[chunk_start:chunk_start + 4096]
        positions = defaultdict(list)
        packed = bytearray()
        position = 0
        while position < len(raw):
            flag_at = len(packed)
            packed.append(0)
            for bit in range(8):
                if position == len(raw):
                    break
                offset_bits = max(4, (position - 1).bit_length())
                max_size = min(len(raw) - position, (0xFFFF >> offset_bits) + 3)
                match_size = 0
                distance = 0
                for earlier in reversed(positions.get(raw[position:position + 3], ())):
                    size = 3
                    while size < max_size and raw[earlier + size] == raw[position + size]:
                        size += 1
                    if size > match_size:
                        match_size = size
                        distance = position - earlier
                    if match_size == max_size:
                        break
                if match_size >= 3:
                    packed[flag_at] |= 1 << bit
                    token = ((distance - 1) << (16 - offset_bits)) | (match_size - 3)
                    packed.extend(struct.pack("<H", token))
                else:
                    match_size = 1
                    packed.append(raw[position])
                for consumed in range(position, min(position + match_size, len(raw) - 2)):
                    positions[raw[consumed:consumed + 3]].append(consumed)
                position += match_size
        if len(raw) == 4096 and len(packed) >= len(raw):
            result.extend(struct.pack("<H", 0x3FFF))
            result.extend(raw)
        else:
            if len(packed) > 4096:
                raise ValueError("Последний блок VBA не помещается в секцию сжатых данных.")
            result.extend(struct.pack("<H", 0xB000 | (len(packed) - 1)))
            result.extend(packed)
    return bytes(result)


def sector(data, index):
    start = (index + 1) * SECTOR
    return data[start:start + SECTOR]


def sector_chain(start, allocation):
    chain = []
    while start != END_OF_CHAIN:
        if start >= len(allocation) or start in chain:
            raise ValueError("Недопустимая цепочка секторов в VBA-проекте.")
        chain.append(start)
        start = allocation[start]
    return chain


def update_project(project, vba_stream):
    """Replace the last regular stream in the packaged CFB v3 Word project."""
    magic = bytes.fromhex("d0cf11e0a1b11ae1")
    if project[:8] != magic or struct.unpack_from("<HHH", project, 26) != (3, 0xFFFE, 9):
        raise ValueError("Ожидался VBA-проект CFB v3 из этого комплекта.")
    fat_count, directory_start = struct.unpack_from("<II", project, 44)
    if not 1 <= fat_count <= 109 or struct.unpack_from("<I", project, 72)[0] != 0:
        raise ValueError("Структура FAT в шаблоне не соответствует этому комплекту.")
    fat_ids = struct.unpack_from(f"<{fat_count}I", project, 76)
    if fat_ids[0] != 0:
        raise ValueError("Изменилось расположение FAT в шаблоне.")
    allocation = [value for (value,) in struct.iter_unpack(
        "<I", b"".join(sector(project, index) for index in fat_ids)
    )]
    directory_chain = sector_chain(directory_start, allocation)
    module_entry = None
    encoded_name = (MODULE_NAME + "\0").encode("utf-16le")
    for index in directory_chain:
        current_sector = sector(project, index)
        for offset in range(0, SECTOR, 128):
            if current_sector[offset:offset + len(encoded_name)] == encoded_name:
                module_entry = (index + 1) * SECTOR + offset
    if module_entry is None or project[module_entry + 66] != 2:
        raise ValueError("В шаблоне не найден ожидаемый поток VBA.")
    module_start, old_length = struct.unpack_from("<IQ", project, module_entry + 116)
    old_stream = sector_chain(module_start, allocation)
    old_end = module_start + len(old_stream)
    if (old_length < 4096 or len(vba_stream) < 4096 or module_start != 7
            or old_stream != list(range(module_start, old_end))
            or fat_ids[1:] != tuple(range(old_end, old_end + fat_count - 1))
            or len(project) != (old_end + fat_count) * SECTOR):
        raise ValueError("Изменилось размещение потока модуля. Используйте шаблон из комплекта.")
    independent = bytearray(project[:(module_start + 1) * SECTOR])
    struct.pack_into("<Q", independent, module_entry + 120, len(vba_stream))
    sector_count = (len(vba_stream) + SECTOR - 1) // SECTOR
    stream_end = module_start + sector_count
    fat_count = 1
    while stream_end + fat_count - 1 > 128 * fat_count:
        fat_count += 1
    if fat_count > 109:
        raise ValueError("Для шаблона нужен дополнительный каталог FAT.")
    fat_ids = [0, *range(stream_end, stream_end + fat_count - 1)]
    new_fat = allocation[:module_start] + list(range(module_start + 1, stream_end))
    new_fat += [END_OF_CHAIN] + [FAT_SECTOR] * (fat_count - 1)
    new_fat += [FREE_SECTOR] * (128 * fat_count - len(new_fat))
    encoded_fat = struct.pack(f"<{len(new_fat)}I", *new_fat)
    struct.pack_into("<I", independent, 44, fat_count)
    struct.pack_into("<109I", independent, 76, *fat_ids, *([FREE_SECTOR] * (109 - fat_count)))
    independent[SECTOR:2 * SECTOR] = encoded_fat[:SECTOR]
    padded_stream = vba_stream.ljust(sector_count * SECTOR, b"\0")
    return bytes(independent) + padded_stream + encoded_fat[SECTOR:]


def update_template(original, bas):
    output = BytesIO()
    vba_stream = compress_vba(bas)
    with ZipFile(BytesIO(original)) as carrier, ZipFile(output, "w") as template:
        if carrier.namelist().count("word/vbaProject.bin") != 1:
            raise ValueError("В шаблоне не найден VBA-проект.")
        current = carrier.read("word/vbaProject.bin")
        project = update_project(current, vba_stream)
        if project == current:
            return original
        template.comment = carrier.comment
        for info in carrier.infolist():
            contents = project if info.filename == "word/vbaProject.bin" else carrier.read(info)
            template.writestr(info, contents)
    return output.getvalue()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--check", action="store_true", help="проверить файлы без изменений")
    args = parser.parse_args()
    here = Path(__file__).resolve().parent
    bas_path = here / BAS_NAME
    dotm_path = here / DOTM_NAME
    try:
        bas_current = bas_path.read_bytes()
        dotm_current = dotm_path.read_bytes()
        bas = generate_bas(bas_current)
        dotm = update_template(dotm_current, bas)
        files = [(bas_path, bas_current, bas), (dotm_path, dotm_current, dotm)]
        changed = [(path, updated) for path, current, updated in files if current != updated]
        if args.check and changed:
            parser.exit(1, "Требуется пересобрать: " + ", ".join(path.name for path, _ in changed) + "\n")
        for path, updated in changed:
            path.write_bytes(updated)
    except (OSError, ValueError, UnicodeError, struct.error) as error:
        parser.exit(1, str(error) + "\n")
    print("Модуль VBA и шаблон Word согласованы.")


if __name__ == "__main__":
    main()
