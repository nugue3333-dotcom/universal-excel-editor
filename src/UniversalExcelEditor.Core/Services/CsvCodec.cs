using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace UniversalExcelEditor.Core.Services;

public static class CsvCodec
{
    static CsvCodec()
    {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
    }

    public static (string Content, string EncodingName) ReadTextWithAutoEncoding(string filePath)
    {
        byte[] bytes = File.ReadAllBytes(filePath);
        return DecodeBytesWithAutoEncoding(bytes);
    }

    public static (string Content, string EncodingName) DecodeBytesWithAutoEncoding(byte[] bytes)
    {
        if (bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF)
        {
            return (Encoding.UTF8.GetString(bytes, 3, bytes.Length - 3), "utf-8-bom");
        }

        if (bytes.Length >= 2 && bytes[0] == 0xFF && bytes[1] == 0xFE)
        {
            return (Encoding.Unicode.GetString(bytes, 2, bytes.Length - 2), "utf-16-le");
        }

        if (bytes.Length >= 2 && bytes[0] == 0xFE && bytes[1] == 0xFF)
        {
            return (Encoding.BigEndianUnicode.GetString(bytes, 2, bytes.Length - 2), "utf-16-be");
        }

        // Strict UTF-8 validation (throws on invalid UTF-8 byte sequences such as CP949 Korean text)
        var strictUtf8 = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false, throwOnInvalidBytes: true);
        try
        {
            return (strictUtf8.GetString(bytes), "utf-8");
        }
        catch (DecoderFallbackException)
        {
            // Fallback to Korean Windows ANSI (CP949 / EUC-KR)
            var cp949 = Encoding.GetEncoding(949);
            return (cp949.GetString(bytes), "cp949");
        }
    }

    public static Encoding ResolveSaveEncoding(string? encodingName)
    {
        return (encodingName ?? "utf-8-bom").ToLowerInvariant() switch
        {
            "utf-8" => new UTF8Encoding(encoderShouldEmitUTF8Identifier: false),
            "cp949" or "euc-kr" => Encoding.GetEncoding(949),
            "utf-16-le" => new UnicodeEncoding(bigEndian: false, byteOrderMark: true),
            _ => new UTF8Encoding(encoderShouldEmitUTF8Identifier: true) // utf-8-bom default for Excel compatibility
        };
    }

    public static List<List<string>> Parse(string text, char delimiter = ',')
    {
        var rows = new List<List<string>>();
        if (string.IsNullOrEmpty(text)) return rows;

        var currentRow = new List<string>();
        var field = new StringBuilder();
        bool inQuotes = false;
        int i = 0;

        while (i < text.Length)
        {
            char c = text[i];

            if (inQuotes)
            {
                if (c == '"')
                {
                    if (i + 1 < text.Length && text[i + 1] == '"')
                    {
                        field.Append('"');
                        i += 2;
                    }
                    else
                    {
                        inQuotes = false;
                        i++;
                    }
                }
                else
                {
                    field.Append(c);
                    i++;
                }
            }
            else
            {
                if (c == '"' && field.Length == 0)
                {
                    inQuotes = true;
                    i++;
                }
                else if (c == delimiter)
                {
                    currentRow.Add(field.ToString());
                    field.Clear();
                    i++;
                }
                else if (c == '\r' || c == '\n')
                {
                    currentRow.Add(field.ToString());
                    field.Clear();
                    rows.Add(currentRow);
                    currentRow = new List<string>();
                    if (c == '\r' && i + 1 < text.Length && text[i + 1] == '\n')
                    {
                        i += 2;
                    }
                    else
                    {
                        i++;
                    }
                }
                else
                {
                    field.Append(c);
                    i++;
                }
            }
        }

        if (field.Length > 0 || currentRow.Count > 0)
        {
            currentRow.Add(field.ToString());
            rows.Add(currentRow);
        }

        return rows;
    }

    public static string Serialize(IEnumerable<IReadOnlyList<string>> rows, char delimiter = ',')
    {
        var sb = new StringBuilder();
        bool firstRow = true;
        foreach (var row in rows)
        {
            if (!firstRow) sb.Append("\r\n");
            firstRow = false;

            for (int c = 0; c < row.Count; c++)
            {
                if (c > 0) sb.Append(delimiter);
                string value = row[c] ?? string.Empty;
                bool needsQuotes = value.IndexOfAny(new[] { delimiter, '"', '\r', '\n' }) >= 0;
                if (needsQuotes)
                {
                    sb.Append('"');
                    sb.Append(value.Replace("\"", "\"\""));
                    sb.Append('"');
                }
                else
                {
                    sb.Append(value);
                }
            }
        }
        return sb.ToString();
    }
}
