using System;

namespace NikaS.OfficeLinkText
{
    internal sealed class InputError : Exception
    {
        internal InputError(string message) : base(message) { }
    }

    internal sealed class Link
    {
        internal readonly string Address;
        internal readonly string Caption;

        internal Link(string address, string caption)
        {
            Address = address;
            Caption = caption;
        }
    }

    internal static class LinkParser
    {
        private const string Scheme = "e1c://";
        private const int MaxLength = 32767;
        private static readonly char[] ClipboardPadding = { ' ', '\r', '\n' };

        internal static Link Parse(string raw)
        {
            if (String.IsNullOrEmpty(raw))
                throw new InputError("Скопируйте внешнюю ссылку 1С в буфер обмена.");
            if (raw.Length > MaxLength)
                throw new InputError("Скопируйте только одну ссылку 1С.");

            string text = raw.Trim(ClipboardPadding);
            int schemeStart = text.IndexOf(Scheme, StringComparison.OrdinalIgnoreCase);
            if (schemeStart < 0 || text.IndexOf(Scheme, schemeStart + Scheme.Length, StringComparison.OrdinalIgnoreCase) >= 0)
                throw new InputError("Скопируйте одну внешнюю ссылку 1С, которая начинается с e1c://.");

            string address = text.Substring(schemeStart);
            ValidateAddress(address);
            string caption = schemeStart == 0 ? address : ReadCaption(text.Substring(0, schemeStart));
            return new Link(address, caption);
        }

        private static void ValidateAddress(string address)
        {
            if (address.Length == Scheme.Length || IsAuthorityDelimiter(address[Scheme.Length]))
                throw new InputError("После e1c:// отсутствует адрес.");

            bool insideAuthority = true;
            for (int i = Scheme.Length; i < address.Length; i++)
            {
                int scalar = ReadScalar(address, ref i);
                if (IsControl(scalar) || IsFormat(scalar) || IsAddressSpace(scalar) ||
                    scalar == '<' || scalar == '>' || scalar == '"' || scalar == '\\')
                    throw new InputError("В адресе есть пробел, перевод строки, кавычка, обратная косая черта или служебный символ.");
                if (IsAuthorityDelimiter(scalar)) insideAuthority = false;
                if (insideAuthority && scalar == '@')
                    throw new InputError("В части адреса между e1c:// и путём недопустим символ @.");
                if (scalar == '%')
                {
                    if (i + 2 >= address.Length || !IsHex(address[i + 1]) || !IsHex(address[i + 2]))
                        throw new InputError("После знака % в адресе должны стоять две шестнадцатеричные цифры.");
                    i += 2;
                }
            }
        }

        private static string ReadCaption(string prefix)
        {
            string caption = prefix.Replace("\r\n", "\n").Replace('\r', '\n').Trim(new char[] { ' ' });
            int split = caption.IndexOf('\n');
            if (split >= 0)
            {
                if (split != caption.Length - 1)
                    throw new InputError("Скопируйте одну строку названия и одну строку с адресом.");
                caption = caption.Substring(0, split).Trim(new char[] { ' ' });
            }
            else if (!caption.EndsWith(":", StringComparison.Ordinal))
                throw new InputError("Между названием и адресом поставьте двоеточие или перевод строки.");

            if (caption.EndsWith(":", StringComparison.Ordinal))
                caption = caption.Substring(0, caption.Length - 1).Trim(new char[] { ' ' });
            if (caption.Length == 0)
                throw new InputError("В скопированном тексте есть пустая подпись.");

            for (int i = 0; i < caption.Length; i++)
            {
                int scalar = ReadScalar(caption, ref i);
                if (IsControl(scalar) || IsFormat(scalar) || scalar == 0x2028 || scalar == 0x2029)
                    throw new InputError("В подписи есть перевод строки или служебный символ.");
            }
            return caption;
        }

        private static int ReadScalar(string text, ref int index)
        {
            char current = text[index];
            if (!Char.IsSurrogate(current)) return current;
            if (!Char.IsSurrogatePair(text, index))
                throw new InputError("В скопированном тексте есть некорректный символ Unicode.");
            return Char.ConvertToUtf32(current, text[++index]);
        }

        private static bool IsAuthorityDelimiter(int scalar)
        {
            return scalar == '/' || scalar == '?' || scalar == '#';
        }

        private static bool IsHex(char value)
        {
            return (value >= '0' && value <= '9') || (value >= 'A' && value <= 'F') || (value >= 'a' && value <= 'f');
        }

        private static bool IsControl(int scalar)
        {
            return scalar <= 0x1F || (scalar >= 0x7F && scalar <= 0x9F);
        }

        private static bool IsAddressSpace(int scalar)
        {
            return scalar == 0x20 || scalar == 0xA0 || scalar == 0x1680 ||
                (scalar >= 0x2000 && scalar <= 0x200A) || scalar == 0x2028 || scalar == 0x2029 ||
                scalar == 0x202F || scalar == 0x205F || scalar == 0x3000;
        }

        // Unicode 15 General_Category=Format, shared with the Word for macOS parser.
        private static bool IsFormat(int scalar)
        {
            return scalar == 0xAD || (scalar >= 0x600 && scalar <= 0x605) || scalar == 0x61C ||
                scalar == 0x6DD || scalar == 0x70F || (scalar >= 0x890 && scalar <= 0x891) ||
                scalar == 0x8E2 || scalar == 0x180E || (scalar >= 0x200B && scalar <= 0x200F) ||
                (scalar >= 0x202A && scalar <= 0x202E) || (scalar >= 0x2060 && scalar <= 0x2064) ||
                (scalar >= 0x2066 && scalar <= 0x206F) || scalar == 0xFEFF ||
                (scalar >= 0xFFF9 && scalar <= 0xFFFB) || scalar == 0x110BD || scalar == 0x110CD ||
                (scalar >= 0x13430 && scalar <= 0x1343F) || (scalar >= 0x1BCA0 && scalar <= 0x1BCA3) ||
                (scalar >= 0x1D173 && scalar <= 0x1D17A) || scalar == 0xE0001 ||
                (scalar >= 0xE0020 && scalar <= 0xE007F);
        }

        internal static void Check()
        {
            const string address = "E1C://Сервер:1541/База/%D0%90%2f#e1cib/data/Документ.Задача?ref=а%20б&key=@1";
            Verify(address, address, address);
            Verify("Задача: " + address, address, "Задача");
            Verify("Задача:\r\n" + address, address, "Задача");
            Verify("Задача\n" + address, address, "Задача");
            Verify(" \r\nЗадача  № 1 \n  " + address + " \r\n", address, "Задача  № 1");
            Verify("Название\u00A0\U0001F4C4: e1c://server/\U0001F4C4", "e1c://server/\U0001F4C4", "Название\u00A0\U0001F4C4");
            Verify("e1c://server", "e1c://server", "e1c://server");
            Verify("e1c://server#", "e1c://server#", "e1c://server#");
            Verify("e1c://server:1541/?a=@#", "e1c://server:1541/?a=@#", "e1c://server:1541/?a=@#");
            string max = "e1c://server/";
            max += new string('x', MaxLength - max.Length);
            Verify(max, max, max);

            foreach (string invalid in new[] { null, "", "https://пример", "e1c://", "e1c://#x", "e1c://?x", "e1c:///x",
                address + " " + address, address + "\r\nдобавка", "подпись " + address, ": " + address,
                "строка\nподпись\n" + address, "e1c://x\u200by", "e1c://x\u00ADy", "e1c://x\U000E0020y",
                "e1c://x\u00A0y", "e1c://x\\y", "e1c://x/\"y", "e1c://user@server/База",
                "e1c://x/%", "e1c://x/%1", "e1c://x/%0G", "e1c://x/%ＦF", "e1c://x/\uD800",
                "Под\u061Cпись: " + address, "Под\u00ADпись: " + address, "Под\u2028пись: " + address,
                "Под\u2029пись: " + address, "Под\U000110BDпись: " + address, "Под\uDC00пись: " + address, max + " " })
            {
                try { Parse(invalid); }
                catch (InputError) { continue; }
                throw new InvalidOperationException("Проверка вставки выявила ошибку. Надстройка приняла некорректную ссылку.");
            }
        }

        private static void Verify(string raw, string address, string caption)
        {
            Link parsed = Parse(raw);
            if (parsed.Address != address || parsed.Caption != caption)
                throw new InvalidOperationException("Проверка вставки выявила ошибку. Адрес или подпись ссылки изменились.");
        }
    }
}
