using System;
using System.Globalization;

namespace Jxls.Functions
{
    public class DoubleSummarizerBuilder : ISummarizerBuilder<double>
    {
        public ISummarizer<double> Build() => new DoubleSummarizer();

        private sealed class DoubleSummarizer : ISummarizer<double>
        {
            private double _sum;

            public void Add(object? number)
            {
                if (number != null)
                {
                    _sum += Convert.ToDouble(number, CultureInfo.InvariantCulture);
                }
            }

            public double GetSum() => _sum;
        }
    }
}
