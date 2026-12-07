using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace PPTShortcutMaster.Core.Json
{
    /// <summary>JSON 值类型。</summary>
    public enum JsonKind
    {
        Null = 0,
        Bool = 1,
        Number = 2,
        String = 3,
        Array = 4,
        Object = 5
    }

    /// <summary>
    /// 零依赖的最小 JSON 实现（对象模型 + 解析器 + 写出器）。
    ///
    /// 为什么不用 Newtonsoft.Json / System.Text.Json：
    /// 本插件 DLL 被加载进 POWERPNT.EXE 进程，与用户已安装的其他加载项共享同一个 AppDomain。
    /// 引入第三方 JSON 程序集会带来版本冲突与程序集解析失败风险（这是 Office 加载项最常见的崩溃原因之一），
    /// 且 System.Text.Json 在 net48 上还要拖入 8 个以上 facade 程序集。
    /// 本项目配置结构简单，自实现可完全消除该类风险。
    /// </summary>
    public abstract class JsonValue
    {
        public abstract JsonKind Kind { get; }

        public bool IsNull { get { return Kind == JsonKind.Null; } }

        public JsonObject AsObject()
        {
            JsonObject o = this as JsonObject;
            if (o == null) throw new JsonException("期望 JSON 对象，实际为 " + Kind + "。");
            return o;
        }

        public JsonArray AsArray()
        {
            JsonArray a = this as JsonArray;
            if (a == null) throw new JsonException("期望 JSON 数组，实际为 " + Kind + "。");
            return a;
        }

        public string AsString()
        {
            JsonString s = this as JsonString;
            if (s == null) throw new JsonException("期望 JSON 字符串，实际为 " + Kind + "。");
            return s.Value;
        }

        public bool AsBool()
        {
            JsonBool b = this as JsonBool;
            if (b == null) throw new JsonException("期望 JSON 布尔值，实际为 " + Kind + "。");
            return b.Value;
        }

        public double AsNumber()
        {
            JsonNumber n = this as JsonNumber;
            if (n == null) throw new JsonException("期望 JSON 数字，实际为 " + Kind + "。");
            return n.Value;
        }

        // ---- 宽松转换：类型不符时返回默认值而不是抛异常，用于容错读取用户配置 ----

        public string AsStringOr(string fallback)
        {
            JsonString s = this as JsonString;
            return s != null ? s.Value : fallback;
        }

        public bool AsBoolOr(bool fallback)
        {
            JsonBool b = this as JsonBool;
            if (b != null) return b.Value;
            JsonNumber n = this as JsonNumber;
            if (n != null) return n.Value != 0;
            JsonString s = this as JsonString;
            bool parsed;
            if (s != null && bool.TryParse(s.Value, out parsed)) return parsed;
            return fallback;
        }

        public int AsIntOr(int fallback)
        {
            JsonNumber n = this as JsonNumber;
            if (n != null) return (int)Math.Round(n.Value);
            JsonString s = this as JsonString;
            int parsed;
            if (s != null && int.TryParse(s.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out parsed)) return parsed;
            return fallback;
        }

        public double AsDoubleOr(double fallback)
        {
            JsonNumber n = this as JsonNumber;
            if (n != null) return n.Value;
            JsonString s = this as JsonString;
            double parsed;
            if (s != null && double.TryParse(s.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out parsed)) return parsed;
            return fallback;
        }

        public T AsEnumOr<T>(T fallback) where T : struct
        {
            JsonString s = this as JsonString;
            if (s == null) return fallback;
            T parsed;
            return Enum.TryParse(s.Value, true, out parsed) ? parsed : fallback;
        }

        public override string ToString()
        {
            return JsonWriter.Write(this, false);
        }
    }

    public sealed class JsonNull : JsonValue
    {
        public static readonly JsonNull Instance = new JsonNull();
        private JsonNull() { }
        public override JsonKind Kind { get { return JsonKind.Null; } }
    }

    public sealed class JsonBool : JsonValue
    {
        public static readonly JsonBool True = new JsonBool(true);
        public static readonly JsonBool False = new JsonBool(false);

        private readonly bool _value;
        private JsonBool(bool value) { _value = value; }

        public static JsonValue Of(bool value) { return value ? True : False; }

        public bool Value { get { return _value; } }
        public override JsonKind Kind { get { return JsonKind.Bool; } }
    }

    public sealed class JsonNumber : JsonValue
    {
        private readonly double _value;
        public JsonNumber(double value) { _value = value; }
        public double Value { get { return _value; } }
        public override JsonKind Kind { get { return JsonKind.Number; } }
    }

    public sealed class JsonString : JsonValue
    {
        private readonly string _value;
        public JsonString(string value) { _value = value ?? string.Empty; }
        public string Value { get { return _value; } }
        public override JsonKind Kind { get { return JsonKind.String; } }
    }

    public sealed class JsonArray : JsonValue, IEnumerable<JsonValue>
    {
        private readonly List<JsonValue> _items = new List<JsonValue>();

        public override JsonKind Kind { get { return JsonKind.Array; } }
        public int Count { get { return _items.Count; } }
        public List<JsonValue> Items { get { return _items; } }

        public JsonValue this[int index]
        {
            get { return _items[index]; }
            set { _items[index] = value ?? JsonNull.Instance; }
        }

        public JsonArray Add(JsonValue value) { _items.Add(value ?? JsonNull.Instance); return this; }
        public JsonArray Add(string value) { _items.Add(value == null ? (JsonValue)JsonNull.Instance : new JsonString(value)); return this; }
        public JsonArray Add(bool value) { _items.Add(JsonBool.Of(value)); return this; }
        public JsonArray Add(double value) { _items.Add(new JsonNumber(value)); return this; }

        public IEnumerator<JsonValue> GetEnumerator() { return _items.GetEnumerator(); }
        IEnumerator IEnumerable.GetEnumerator() { return _items.GetEnumerator(); }

        public static JsonArray Of(params string[] values)
        {
            JsonArray a = new JsonArray();
            if (values != null) foreach (string v in values) a.Add(v);
            return a;
        }
    }

    /// <summary>保持插入顺序的 JSON 对象，保证写出的配置文件字段顺序稳定、便于人工比对。</summary>
    public sealed class JsonObject : JsonValue, IEnumerable<KeyValuePair<string, JsonValue>>
    {
        private readonly Dictionary<string, JsonValue> _map = new Dictionary<string, JsonValue>(StringComparer.Ordinal);
        private readonly List<string> _order = new List<string>();

        public override JsonKind Kind { get { return JsonKind.Object; } }
        public int Count { get { return _order.Count; } }
        public IEnumerable<string> Keys { get { return _order; } }

        public JsonValue this[string key]
        {
            get
            {
                JsonValue v;
                return _map.TryGetValue(key, out v) ? v : null;
            }
            set
            {
                Set(key, value);
            }
        }

        public JsonObject Set(string key, JsonValue value)
        {
            if (key == null) throw new ArgumentNullException("key");
            if (!_map.ContainsKey(key)) _order.Add(key);
            _map[key] = value ?? JsonNull.Instance;
            return this;
        }

        public JsonObject Set(string key, string value) { return Set(key, value == null ? JsonNull.Instance : (JsonValue)new JsonString(value)); }
        public JsonObject Set(string key, bool value) { return Set(key, JsonBool.Of(value)); }
        public JsonObject Set(string key, int value) { return Set(key, new JsonNumber(value)); }
        public JsonObject Set(string key, double value) { return Set(key, new JsonNumber(value)); }
        public JsonObject Set(string key, IEnumerable<string> values)
        {
            return Set(key, values == null ? JsonNull.Instance : (JsonValue)JsonArray.Of(new List<string>(values).ToArray()));
        }

        public bool ContainsKey(string key) { return _map.ContainsKey(key); }

        public bool Remove(string key)
        {
            if (!_map.Remove(key)) return false;
            _order.Remove(key);
            return true;
        }

        public bool TryGet(string key, out JsonValue value) { return _map.TryGetValue(key, out value); }

        // ---- 容错读取辅助 ----

        public string GetString(string key, string fallback)
        {
            JsonValue v;
            return _map.TryGetValue(key, out v) && v != null ? v.AsStringOr(fallback) : fallback;
        }

        public bool GetBool(string key, bool fallback)
        {
            JsonValue v;
            return _map.TryGetValue(key, out v) && v != null ? v.AsBoolOr(fallback) : fallback;
        }

        public int GetInt(string key, int fallback)
        {
            JsonValue v;
            return _map.TryGetValue(key, out v) && v != null ? v.AsIntOr(fallback) : fallback;
        }

        public double GetDouble(string key, double fallback)
        {
            JsonValue v;
            return _map.TryGetValue(key, out v) && v != null ? v.AsDoubleOr(fallback) : fallback;
        }

        public T GetEnum<T>(string key, T fallback) where T : struct
        {
            JsonValue v;
            return _map.TryGetValue(key, out v) && v != null ? v.AsEnumOr(fallback) : fallback;
        }

        public JsonObject GetObject(string key)
        {
            JsonValue v;
            if (!_map.TryGetValue(key, out v)) return null;
            return v as JsonObject;
        }

        public JsonArray GetArray(string key)
        {
            JsonValue v;
            if (!_map.TryGetValue(key, out v)) return null;
            return v as JsonArray;
        }

        public List<string> GetStringList(string key)
        {
            List<string> result = new List<string>();
            JsonArray a = GetArray(key);
            if (a != null)
            {
                foreach (JsonValue item in a)
                {
                    JsonString s = item as JsonString;
                    if (s != null) result.Add(s.Value);
                }
            }
            return result;
        }

        public IEnumerator<KeyValuePair<string, JsonValue>> GetEnumerator()
        {
            foreach (string k in _order) yield return new KeyValuePair<string, JsonValue>(k, _map[k]);
        }

        IEnumerator IEnumerable.GetEnumerator() { return GetEnumerator(); }
    }

    /// <summary>JSON 解析异常，带行列号，便于定位损坏的用户配置文件。</summary>
    [Serializable]
    public sealed class JsonException : Exception
    {
        public int Line { get; private set; }
        public int Column { get; private set; }

        public JsonException(string message) : base(message) { }

        public JsonException(string message, int line, int column)
            : base(string.Format(CultureInfo.InvariantCulture, "{0} (第 {1} 行, 第 {2} 列)", message, line, column))
        {
            Line = line;
            Column = column;
        }
    }

    /// <summary>递归下降 JSON 解析器。</summary>
    public static class JsonParser
    {
        public static JsonValue Parse(string text)
        {
            if (text == null) throw new ArgumentNullException("text");
            Parser p = new Parser(text);
            p.SkipWhitespace();
            JsonValue v = p.ParseValue();
            p.SkipWhitespace();
            if (!p.Eof) p.Fail("文档结束后存在多余字符");
            return v;
        }

        public static bool TryParse(string text, out JsonValue value, out string error)
        {
            value = null;
            error = null;
            if (string.IsNullOrWhiteSpace(text))
            {
                error = "内容为空";
                return false;
            }
            try
            {
                value = Parse(text);
                return true;
            }
            catch (JsonException ex)
            {
                error = ex.Message;
                return false;
            }
        }

        private sealed class Parser
        {
            private readonly string _s;
            private int _i;
            private int _line = 1;
            private int _col = 1;

            public Parser(string s) { _s = s; }

            public bool Eof { get { return _i >= _s.Length; } }

            public void Fail(string message) { throw new JsonException(message, _line, _col); }

            private char Peek() { return _s[_i]; }

            private char Next()
            {
                char c = _s[_i++];
                if (c == '\n') { _line++; _col = 1; } else { _col++; }
                return c;
            }

            public void SkipWhitespace()
            {
                while (!Eof)
                {
                    char c = Peek();
                    if (c == ' ' || c == '\t' || c == '\r' || c == '\n') Next();
                    else break;
                }
            }

            private void Expect(char c)
            {
                if (Eof || Peek() != c) Fail("期望字符 '" + c + "'");
                Next();
            }

            public JsonValue ParseValue()
            {
                if (Eof) Fail("内容意外结束");
                char c = Peek();
                switch (c)
                {
                    case '{': return ParseObject();
                    case '[': return ParseArray();
                    case '"': return new JsonString(ParseString());
                    case 't': ExpectLiteral("true"); return JsonBool.True;
                    case 'f': ExpectLiteral("false"); return JsonBool.False;
                    case 'n': ExpectLiteral("null"); return JsonNull.Instance;
                    default: return ParseNumber();
                }
            }

            private void ExpectLiteral(string literal)
            {
                for (int k = 0; k < literal.Length; k++)
                {
                    if (Eof || Peek() != literal[k]) Fail("期望字面量 '" + literal + "'");
                    Next();
                }
            }

            private JsonObject ParseObject()
            {
                Expect('{');
                JsonObject o = new JsonObject();
                SkipWhitespace();
                if (!Eof && Peek() == '}') { Next(); return o; }
                while (true)
                {
                    SkipWhitespace();
                    if (Eof || Peek() != '"') Fail("期望对象属性名（字符串）");
                    string key = ParseString();
                    SkipWhitespace();
                    Expect(':');
                    SkipWhitespace();
                    JsonValue v = ParseValue();
                    o.Set(key, v);
                    SkipWhitespace();
                    if (Eof) Fail("对象未闭合");
                    char c = Next();
                    if (c == '}') return o;
                    if (c != ',') Fail("期望 ',' 或 '}'");
                }
            }

            private JsonArray ParseArray()
            {
                Expect('[');
                JsonArray a = new JsonArray();
                SkipWhitespace();
                if (!Eof && Peek() == ']') { Next(); return a; }
                while (true)
                {
                    SkipWhitespace();
                    a.Add(ParseValue());
                    SkipWhitespace();
                    if (Eof) Fail("数组未闭合");
                    char c = Next();
                    if (c == ']') return a;
                    if (c != ',') Fail("期望 ',' 或 ']'");
                }
            }

            private string ParseString()
            {
                Expect('"');
                StringBuilder sb = new StringBuilder();
                while (true)
                {
                    if (Eof) Fail("字符串未闭合");
                    char c = Next();
                    if (c == '"') return sb.ToString();
                    if (c != '\\')
                    {
                        if (c < ' ') Fail("字符串中存在未转义的控制字符");
                        sb.Append(c);
                        continue;
                    }
                    if (Eof) Fail("转义序列未结束");
                    char e = Next();
                    switch (e)
                    {
                        case '"': sb.Append('"'); break;
                        case '\\': sb.Append('\\'); break;
                        case '/': sb.Append('/'); break;
                        case 'b': sb.Append('\b'); break;
                        case 'f': sb.Append('\f'); break;
                        case 'n': sb.Append('\n'); break;
                        case 'r': sb.Append('\r'); break;
                        case 't': sb.Append('\t'); break;
                        case 'u':
                            if (_i + 4 > _s.Length) Fail("\\u 转义不足 4 位十六进制");
                            string hex = _s.Substring(_i, 4);
                            ushort code;
                            if (!ushort.TryParse(hex, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out code))
                                Fail("\\u 转义不是合法的十六进制: " + hex);
                            for (int k = 0; k < 4; k++) Next();
                            sb.Append((char)code);
                            break;
                        default: Fail("非法转义字符: \\" + e); break;
                    }
                }
            }

            private JsonValue ParseNumber()
            {
                int start = _i;
                if (!Eof && (Peek() == '-' || Peek() == '+')) Next();
                bool anyDigit = false;
                while (!Eof && Peek() >= '0' && Peek() <= '9') { Next(); anyDigit = true; }
                if (!Eof && Peek() == '.')
                {
                    Next();
                    while (!Eof && Peek() >= '0' && Peek() <= '9') { Next(); anyDigit = true; }
                }
                if (!anyDigit) Fail("非法数字");
                if (!Eof && (Peek() == 'e' || Peek() == 'E'))
                {
                    Next();
                    if (!Eof && (Peek() == '-' || Peek() == '+')) Next();
                    bool expDigit = false;
                    while (!Eof && Peek() >= '0' && Peek() <= '9') { Next(); expDigit = true; }
                    if (!expDigit) Fail("指数部分缺少数字");
                }
                string raw = _s.Substring(start, _i - start);
                double d;
                if (!double.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out d))
                    Fail("无法解析数字: " + raw);
                return new JsonNumber(d);
            }
        }
    }

    /// <summary>JSON 写出器，支持缩进；字符串按 UTF-8 友好方式转义（中文原样输出）。</summary>
    public static class JsonWriter
    {
        public static string Write(JsonValue value, bool indent)
        {
            StringBuilder sb = new StringBuilder();
            WriteValue(sb, value ?? JsonNull.Instance, indent, 0);
            if (indent) sb.Append(Environment.NewLine);
            return sb.ToString();
        }

        private static void WriteValue(StringBuilder sb, JsonValue v, bool indent, int depth)
        {
            switch (v.Kind)
            {
                case JsonKind.Null: sb.Append("null"); break;
                case JsonKind.Bool: sb.Append(((JsonBool)v).Value ? "true" : "false"); break;
                case JsonKind.Number: sb.Append(FormatNumber(((JsonNumber)v).Value)); break;
                case JsonKind.String: WriteString(sb, ((JsonString)v).Value); break;
                case JsonKind.Array: WriteArray(sb, (JsonArray)v, indent, depth); break;
                case JsonKind.Object: WriteObject(sb, (JsonObject)v, indent, depth); break;
            }
        }

        private static string FormatNumber(double d)
        {
            if (double.IsNaN(d) || double.IsInfinity(d)) return "0";
            if (Math.Abs(d - Math.Round(d)) < 1e-9 && Math.Abs(d) < 1e15)
                return ((long)Math.Round(d)).ToString(CultureInfo.InvariantCulture);
            return d.ToString("0.###########", CultureInfo.InvariantCulture);
        }

        private static void NewLine(StringBuilder sb, bool indent, int depth)
        {
            if (!indent) return;
            sb.Append('\n');
            for (int i = 0; i < depth; i++) sb.Append("  ");
        }

        private static void WriteArray(StringBuilder sb, JsonArray a, bool indent, int depth)
        {
            if (a.Count == 0) { sb.Append("[]"); return; }
            sb.Append('[');
            bool first = true;
            foreach (JsonValue item in a)
            {
                if (!first) sb.Append(',');
                first = false;
                NewLine(sb, indent, depth + 1);
                WriteValue(sb, item, indent, depth + 1);
            }
            NewLine(sb, indent, depth);
            sb.Append(']');
        }

        private static void WriteObject(StringBuilder sb, JsonObject o, bool indent, int depth)
        {
            if (o.Count == 0) { sb.Append("{}"); return; }
            sb.Append('{');
            bool first = true;
            foreach (KeyValuePair<string, JsonValue> kv in o)
            {
                if (!first) sb.Append(',');
                first = false;
                NewLine(sb, indent, depth + 1);
                WriteString(sb, kv.Key);
                sb.Append(':');
                if (indent) sb.Append(' ');
                WriteValue(sb, kv.Value, indent, depth + 1);
            }
            NewLine(sb, indent, depth);
            sb.Append('}');
        }

        private static void WriteString(StringBuilder sb, string s)
        {
            sb.Append('"');
            if (s != null)
            {
                foreach (char c in s)
                {
                    switch (c)
                    {
                        case '"': sb.Append("\\\""); break;
                        case '\\': sb.Append("\\\\"); break;
                        case '\b': sb.Append("\\b"); break;
                        case '\f': sb.Append("\\f"); break;
                        case '\n': sb.Append("\\n"); break;
                        case '\r': sb.Append("\\r"); break;
                        case '\t': sb.Append("\\t"); break;
                        default:
                            if (c < ' ')
                                sb.Append("\\u").Append(((int)c).ToString("x4", CultureInfo.InvariantCulture));
                            else
                                sb.Append(c);
                            break;
                    }
                }
            }
            sb.Append('"');
        }
    }
}
