using System.Collections.Generic;
using System.IO;
using System.Text;
using Jxls.Common;
using Jxls.Expression;
using Xunit;

namespace Jxls.Tests.Core
{
    public class JsonContextExtensionsTests
    {
        [Fact]
        public void ParseJsonObject_SupportsNestedAndCaseInsensitiveAccess()
        {
            const string json = @"{
                ""company"": ""Acme Corp"",
                ""year"": 2026,
                ""margin"": 12.5,
                ""active"": true,
                ""note"": null,
                ""employees"": [
                    { ""Name"": ""Alice"", ""Salary"": 3000 },
                    { ""Name"": ""Bob"", ""Salary"": 2500.75 }
                ]
            }";

            var data = JsonContextExtensions.ParseJsonObject(json);

            Assert.Equal("Acme Corp", data["COMPANY"]);
            Assert.Equal(2026L, data["year"]);
            Assert.Equal(12.5m, data["margin"]);
            Assert.Equal(true, data["active"]);
            Assert.Null(data["note"]);

            var evaluator = new DynamicExpressoEvaluator();
            var empList = Assert.IsType<List<object?>>(data["employees"]);
            Assert.Equal(2, empList.Count);

            var evalCtx = new Dictionary<string, object?> { ["e"] = empList[0], ["company"] = data["company"] };
            Assert.Equal("Alice", evaluator.Evaluate("e.name", evalCtx));
            Assert.Equal(3000L, evaluator.Evaluate("e.salary", evalCtx));
            Assert.Equal("Acme Corp", evaluator.Evaluate("COMPANY", evalCtx));
        }

        [Fact]
        public void PutJson_StreamAndString_WorkTogether()
        {
            var data = new Dictionary<string, object?>();
            data.PutJson("title", "\"Report\"");

            using var stream = new MemoryStream(Encoding.UTF8.GetBytes(@"[{""id"":1},{""id"":2}]"));
            data.PutJson("items", stream);

            Assert.Equal("Report", data["title"]);
            var items = Assert.IsType<List<object?>>(data["items"]);
            Assert.Equal(2, items.Count);
        }

        [Fact]
        public void ParseJsonObject_ThrowsOnArrayRoot()
        {
            Assert.Throws<JxlsException>(() => JsonContextExtensions.ParseJsonObject("[1, 2, 3]"));
        }

        [Fact]
        public void ParseJsonArray_ThrowsOnObjectRoot()
        {
            Assert.Throws<JxlsException>(() => JsonContextExtensions.ParseJsonArray("{}"));
        }
    }
}
