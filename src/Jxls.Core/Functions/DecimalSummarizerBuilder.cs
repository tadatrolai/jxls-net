using System;
using System.Globalization;

namespace Jxls.Functions
{
    public class DecimalSummarizerBuilder : ISummarizerBuilder<decimal>
    {
        public ISummarizer<decimal> Build() => new DecimalSummarizer();

        private sealed class DecimalSummarizer : ISummarizer<decimal>
        {
            private decimal _sum;

            public void Add(object? number)
            {
                if (number != null)
                {
                    _sum += Convert.ToDecimal(number, CultureInfo.InvariantCulture);
                }
            }

            public decimal GetSum() => _sum;
        }
    }
}
