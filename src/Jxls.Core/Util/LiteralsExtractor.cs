using System;
using System.Collections.Generic;
using System.Linq;
using Jxls.Builder.Xls;

namespace Jxls.Util
{
    public class LiteralsExtractor
    {
        private static readonly int CommandPrefixLength = XlsCommentAreaBuilder.CommandPrefix.Length;

        public List<string> Extract(string text)
        {
            var literalList = new List<string>();
            var literal = string.Empty;
            for (int i = 0, n = text.Length; i < n; i++)
            {
                var lineElems = literal.Split('\n');
                var jxLineElem = lineElems.Length == 0
                    ? Array.Empty<string>()
                    : lineElems[lineElems.Length - 1].Split(new[] { XlsCommentAreaBuilder.CommandPrefix }, StringSplitOptions.None);

                if (literal.EndsWith(XlsCommentAreaBuilder.CommandPrefix, StringComparison.Ordinal)
                    && !(jxLineElem.Length > 0 && jxLineElem[0].Contains("//")))
                {
                    literal = literal.Substring(0, literal.Length - CommandPrefixLength);
                    MakeCommentLines(literal, literalList);
                    string remainingText = text.Substring(i - CommandPrefixLength, n - (i - CommandPrefixLength));
                    string cmd = MakeOperators(remainingText);
                    literal = string.Empty;
                    literalList.Add(cmd);
                    i += cmd.Length - CommandPrefixLength;

                    literal = i < n ? text[i].ToString() : string.Empty;
                }
                else
                {
                    literal += text[i];
                }
            }

            if (!string.IsNullOrEmpty(literal))
            {
                MakeCommentLines(literal, literalList);
            }
            return literalList;
        }

        private static void MakeCommentLines(string literal, List<string> literalList)
        {
            literalList.AddRange(
                literal.Split('\n')
                    .Where(line => !string.IsNullOrWhiteSpace(line.Replace("\r", string.Empty))));
        }

        private static string MakeOperators(string text)
        {
            var cmd = string.Empty;
            var bracketsStack = new Stack<char>();
            var quotationsStack = new Stack<char>();

            for (int i = 0; i < text.Length; i++)
            {
                char symbol = text[i];
                switch (symbol)
                {
                    case '"':
                    case '\'':
                        if (quotationsStack.Count > 0 && quotationsStack.Peek() == symbol)
                        {
                            quotationsStack.Pop();
                        }
                        else
                        {
                            quotationsStack.Push(symbol);
                        }
                        break;
                    case '(':
                        if (quotationsStack.Count == 0)
                        {
                            bracketsStack.Push(symbol);
                        }
                        break;
                    case ')':
                        if (quotationsStack.Count == 0)
                        {
                            if (bracketsStack.Count > 0 && bracketsStack.Peek() == '(')
                            {
                                bracketsStack.Pop();
                                if (bracketsStack.Count == 0)
                                {
                                    return cmd + symbol;
                                }
                            }
                            else
                            {
                                throw new ArgumentException($"Got ')' but not '(' of it. Pos: {text.Substring(0, i)}");
                            }
                        }
                        break;
                }

                cmd += symbol;
            }
            return cmd;
        }
    }
}
