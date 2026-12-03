using System;
using System.Collections.Generic;
using System.Dynamic;
using System.Threading.Tasks;
using Jxls.Expression;
using Xunit;

namespace Jxls.Tests.Core;

public class ExpressionEvaluatorTests
{
    private sealed class Employee
    {
        public string Name { get; set; } = string.Empty;
        public decimal Salary { get; set; }
        public Department? Dept { get; set; }
    }

    private sealed class Department
    {
        public string Title { get; set; } = string.Empty;
    }

    [Fact]
    public void Evaluate_PocoPropertiesAndNestedObjects()
    {
        var evaluator = new DynamicExpressoEvaluator();
        var ctx = new Dictionary<string, object?>
        {
            ["emp"] = new Employee
            {
                Name = "Alice",
                Salary = 1200m,
                Dept = new Department { Title = "Engineering" }
            }
        };

        Assert.Equal("Alice", evaluator.Evaluate("emp.Name", ctx));
        Assert.Equal("Engineering", evaluator.Evaluate("emp.Dept.Title", ctx));
    }

    [Fact]
    public void Evaluate_CamelCaseToPascalCaseResolution()
    {
        var evaluator = new DynamicExpressoEvaluator();
        var ctx = new Dictionary<string, object?>
        {
            ["emp"] = new Employee
            {
                Name = "Bob",
                Salary = 2500m,
                Dept = new Department { Title = "QA" }
            }
        };

        Assert.Equal("Bob", evaluator.Evaluate("emp.name", ctx));
        Assert.Equal("QA", evaluator.Evaluate("emp.dept.title", ctx));
    }

    [Fact]
    public void Evaluate_DictionaryAndExpandoObject()
    {
        var evaluator = new DynamicExpressoEvaluator();
        dynamic expando = new ExpandoObject();
        expando.Code = "EXP-42";

        var ctx = new Dictionary<string, object?>
        {
            ["dict"] = new Dictionary<string, object?> { ["key"] = "val-1" },
            ["exp"] = expando
        };

        Assert.Equal("val-1", evaluator.Evaluate("dict[\"key\"]", ctx));
        Assert.Equal("EXP-42", evaluator.Evaluate("exp.Code", ctx));
    }

    [Fact]
    public void Evaluate_ArithmeticTernaryBooleanAndEmpty()
    {
        var evaluator = new DynamicExpressoEvaluator();
        var ctx = new Dictionary<string, object?>
        {
            ["a"] = 10,
            ["b"] = 3,
            ["flag"] = true,
            ["emptyList"] = new List<int>(),
            ["nonEmptyList"] = new List<int> { 1 },
            ["nullVal"] = null
        };

        Assert.Equal(13, evaluator.Evaluate("a + b", ctx));
        Assert.Equal("yes", evaluator.Evaluate("flag ? \"yes\" : \"no\"", ctx));
        Assert.Equal(true, evaluator.Evaluate("a > 5 && flag", ctx));
        Assert.Equal(true, evaluator.Evaluate("empty(emptyList)", ctx));
        Assert.Equal(true, evaluator.Evaluate("empty(nullVal)", ctx));
        Assert.Equal(false, evaluator.Evaluate("empty(nonEmptyList)", ctx));
    }

    [Fact]
    public void Evaluate_IsThreadSafeAcrossParallelEvaluations()
    {
        var evaluator = new DynamicExpressoEvaluator();
        Parallel.For(0, 100, i =>
        {
            var ctx = new Dictionary<string, object?> { ["x"] = i, ["y"] = 2 };
            var result = evaluator.Evaluate("x * y + 1", ctx);
            Assert.Equal(i * 2 + 1, result);
        });
    }

    [Theory]
    [InlineData("System.Diagnostics.Process.Start(\"calc.exe\")")]
    [InlineData("System.IO.File.ReadAllText(\"secret.txt\")")]
    public void Evaluate_SecuritySandbox_RejectsDangerousCalls(string dangerousExpression)
    {
        var evaluator = new DynamicExpressoEvaluator();
        var ctx = new Dictionary<string, object?>();

        Assert.ThrowsAny<Exception>(() => evaluator.Evaluate(dangerousExpression, ctx));
    }
}
