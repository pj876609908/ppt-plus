using System.Collections.Generic;
using System.Linq;
using PPTShortcutMaster.Core.Json;
using Xunit;

namespace PPTShortcutMaster.Tests
{
    /// <summary>
    /// 自实现 JSON 的解析/写出测试。
    /// 配置文件损坏必须能被明确检测出来，不能静默丢数据（规划 §8.4）。
    /// </summary>
    public class JsonTests
    {
        [Fact]
        public void Parse_ObjectWithMixedTypes()
        {
            JsonValue v = JsonParser.Parse("{\"a\":1,\"b\":\"x\",\"c\":true,\"d\":null,\"e\":[1,2],\"f\":{\"g\":2}}");
            JsonObject o = v.AsObject();

            Assert.Equal(6, o.Count);
            Assert.Equal(1, o.GetInt("a", -1));
            Assert.Equal("x", o.GetString("b", null));
            Assert.True(o.GetBool("c", false));
            Assert.True(o["d"].IsNull);
            Assert.Equal(2, o.GetArray("e").Count);
            Assert.Equal(2, o.GetObject("f").GetInt("g", -1));
        }

        [Fact]
        public void Parse_PreservesKeyOrder()
        {
            // 字段顺序稳定，人工比对配置差异时才不会满屏噪音
            JsonObject o = JsonParser.Parse("{\"z\":1,\"a\":2,\"m\":3}").AsObject();
            Assert.Equal(new[] { "z", "a", "m" }, o.Keys.ToArray());
        }

        [Theory]
        [InlineData("{\"a\":")]
        [InlineData("{\"a\" 1}")]
        [InlineData("{a:1}")]
        [InlineData("[1,2")]
        [InlineData("{\"a\":1} extra")]
        [InlineData("")]
        [InlineData("   ")]
        [InlineData("'single'")]
        [InlineData("{\"a\":tru}")]
        [InlineData("{\"a\":01x}")]
        public void Parse_MalformedInput_FailsWithError(string text)
        {
            JsonValue v;
            string err;
            Assert.False(JsonParser.TryParse(text, out v, out err));
            Assert.False(string.IsNullOrEmpty(err));
        }

        [Fact]
        public void Parse_EscapesAndUnicode()
        {
            JsonObject o = JsonParser.Parse("{\"s\":\"a\\\"b\\\\c\\n\\t\\u4e2d\"}").AsObject();
            Assert.Equal("a\"b\\c\n\t中", o.GetString("s", null));
        }

        [Fact]
        public void Parse_Numbers()
        {
            JsonObject o = JsonParser.Parse("{\"i\":42,\"n\":-3.5,\"e\":1.5e3}").AsObject();
            Assert.Equal(42, o.GetInt("i", 0));
            Assert.Equal(-3.5, o.GetDouble("n", 0), 9);
            Assert.Equal(1500.0, o.GetDouble("e", 0), 9);
        }

        [Fact]
        public void Write_ChineseIsNotEscaped_AndRoundTrips()
        {
            JsonObject o = new JsonObject();
            o.Set("name", "左对齐");
            o.Set("key", "Ctrl+Shift+L");
            o.Set("n", 3);
            o.Set("b", true);
            o.Set("nested", new JsonArray().Add("x").Add("y"));

            string text = JsonWriter.Write(o, true);
            Assert.Contains("左对齐", text);          // 配置文件应可人工阅读
            Assert.DoesNotContain("\\u", text);

            JsonObject back = JsonParser.Parse(text).AsObject();
            Assert.Equal("左对齐", back.GetString("name", null));
            Assert.Equal(3, back.GetInt("n", -1));
            Assert.True(back.GetBool("b", false));
            Assert.Equal(2, back.GetArray("nested").Count);
        }

        [Fact]
        public void Write_ControlCharactersAreEscaped()
        {
            JsonObject o = new JsonObject();
            o.Set("s", "line1\nline2\t\"quoted\"");

            string text = JsonWriter.Write(o, false);
            Assert.Contains("\\n", text);
            Assert.Contains("\\t", text);
            Assert.Contains("\\\"quoted\\\"", text);

            Assert.Equal("line1\nline2\t\"quoted\"", JsonParser.Parse(text).AsObject().GetString("s", null));
        }

        [Fact]
        public void Write_IntegerValuedDoublesHaveNoDecimalPoint()
        {
            JsonObject o = new JsonObject();
            o.Set("a", 1.0);
            o.Set("b", 1.5);
            string text = JsonWriter.Write(o, false);
            Assert.Contains("\"a\":1", text);
            Assert.Contains("\"b\":1.5", text);
        }

        [Fact]
        public void LenientReaders_ReturnFallbackOnTypeMismatch()
        {
            // 用户手改配置时很容易把类型写错；容错读取比抛异常更符合"保留配置"的要求
            JsonObject o = JsonParser.Parse("{\"s\":123,\"b\":\"true\",\"n\":\"7\"}").AsObject();
            Assert.Equal("fallback", o.GetString("s", "fallback"));
            Assert.True(o.GetBool("b", false));
            Assert.Equal(7, o.GetInt("n", -1));
            Assert.Equal("dflt", o.GetString("missing", "dflt"));
        }

        [Fact]
        public void Remove_AndOverwrite_KeepOrderConsistent()
        {
            JsonObject o = new JsonObject();
            o.Set("a", 1);
            o.Set("b", 2);
            o.Set("c", 3);

            Assert.True(o.Remove("b"));
            Assert.False(o.Remove("b"));
            Assert.Equal(new[] { "a", "c" }, o.Keys.ToArray());

            o.Set("a", 99);                       // 覆盖不应改变位置
            Assert.Equal(new[] { "a", "c" }, o.Keys.ToArray());
            Assert.Equal(99, o.GetInt("a", 0));

            o.Set("d", 4);
            Assert.Equal(new[] { "a", "c", "d" }, o.Keys.ToArray());
        }

        [Fact]
        public void GetStringList_IgnoresNonStringEntries()
        {
            JsonObject o = JsonParser.Parse("{\"l\":[\"a\",1,\"b\",null]}").AsObject();
            List<string> list = o.GetStringList("l");
            Assert.Equal(new[] { "a", "b" }, list.ToArray());
        }
    }
}
