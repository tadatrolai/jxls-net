using System.Collections.Generic;
using Jxls.Expression;
using Xunit;

namespace Jxls.Tests.Core
{
    public class DynamicExpressoEvaluatorCacheTests
    {
        private sealed record Employee(string Name, decimal Salary);

        [Fact]
        public void Evaluate_ReusesCacheAcrossValuesAndInsertionOrder()
        {
            var evaluator = new DynamicExpressoEvaluator();

            var d1 = new Dictionary<string, object?>
            {
                ["emp"] = new Employee("Alice", 3000m),
                ["bonus"] = 200m
            };
            var d2 = new Dictionary<string, object?>
            {
                ["bonus"] = 500m,
                ["emp"] = new Employee("Bob", 2500m)
            };

            Assert.Equal(3200m, evaluator.Evaluate("emp.Salary + bonus", d1));
            Assert.Equal(3000m, evaluator.Evaluate("emp.Salary + bonus", d2));
        }

        [Fact]
        public void Evaluate_DistinguishesParameterTypesInCacheKey()
        {
            var evaluator = new DynamicExpressoEvaluator();

            var intCtx = new Dictionary<string, object?> { ["x"] = 10 };
            var strCtx = new Dictionary<string, object?> { ["x"] = "hello" };

            Assert.Equal(15, evaluator.Evaluate("x + 5", intCtx));
            Assert.Equal("hello5", evaluator.Evaluate("x + 5", strCtx));
        }

        [Fact]
        public void Evaluate_StillBlocksDisallowedTokens()
        {
            var evaluator = new DynamicExpressoEvaluator();
            var ctx = new Dictionary<string, object?> { ["x"] = 1 };

            Assert.Throws<EvaluationException>(() => evaluator.Evaluate("System.IO.File.Exists(\"a\")", ctx));
            Assert.Throws<EvaluationException>(() => evaluator.Evaluate("x.GetType()", ctx));
        }

        [Fact]
        public void Evaluate_EmptyHelperWorksWithCache()
        {
            var evaluator = new DynamicExpressoEvaluator();

            Assert.Equal(true, evaluator.Evaluate("empty(s)", new Dictionary<string, object?> { ["s"] = "" }));
            Assert.Equal(false, evaluator.Evaluate("empty(s)", new Dictionary<string, object?> { ["s"] = "abc" }));
            Assert.Equal(true, evaluator.Evaluate("empty(s)", new Dictionary<string, object?> { ["s"] = null }));
        }
    }
}
