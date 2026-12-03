using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using Jxls.Area;
using Jxls.Command;
using Jxls.Common;
using Jxls.Formula;
using Jxls.Logging;
using Jxls.Transform;
using Jxls.Util;

namespace Jxls.Builder.Xls
{
    public class XlsCommentAreaBuilder : AbstractAreaBuilder, ICommandMappings
    {
        public const string CommandPrefix = "jx:";
        private const string AttrPrefix = "(";
        private const string AttrSuffix = ")";
        public const string LineSeparator = "__LINE_SEPARATOR__";
        public static bool MultiLineSqlFeature { get; set; } = true;

        private const string AttrRegex = "\\s*\\w+\\s*=\\s*([\"|'\u201C\u201D\u201E\u201F\u2033\u2036\u2018\u2019\u201A\u201B\u2032\u2035])(?:(?!\\1).)*\\1";
        private static readonly Regex AttrRegexPattern = new(AttrRegex, RegexOptions.Compiled);
        private const string AreasAttrRegex = @"areas\s*=\s*\[[^\]]*\]";
        private static readonly Regex AreasAttrRegexPattern = new(AreasAttrRegex, RegexOptions.Compiled);
        private const string LastCellAttrName = "lastCell";
        private const string RegexSimpleCellRef = "[a-zA-Z]+[0-9]+";
        private static readonly string RegexAreaRef = AbstractFormulaProcessor.RegexCellRef + ":" + RegexSimpleCellRef;
        private static readonly Regex RegexAreaRefPattern = new(RegexAreaRef, RegexOptions.Compiled);

        private readonly ConcurrentDictionary<string, Type> _commandMap = new(StringComparer.Ordinal);

        public XlsCommentAreaBuilder()
        {
            AddCommandMapping(EachCommand.CommandName, typeof(EachCommand));
            AddCommandMapping(IfCommand.CommandName, typeof(IfCommand));
            AddCommandMapping(AreaCommand.CommandName, typeof(AreaCommand));
            AddCommandMapping(GridCommand.CommandName, typeof(GridCommand));
            AddCommandMapping(UpdateCellCommand.CommandName, typeof(UpdateCellCommand));
        }

        public void AddCommandMapping(string commandName, Type commandClass)
            => _commandMap[commandName] = commandClass;

        public void RemoveCommandMapping(string commandName)
            => _commandMap.TryRemove(commandName, out _);

        public Type? GetCommandClass(string commandName)
            => _commandMap.TryGetValue(commandName, out var type) ? type : null;

        protected override List<CommandData> BuildCommands(ITransformer transformer, CellData cellData, string text)
        {
            var commandDatas = new List<CommandData>();
            var commentLines = MultiLineSqlFeature
                ? new LiteralsExtractor().Extract(text)
                : new List<string>(text.Split('\n'));

            foreach (var commentLine in commentLines)
            {
                string line = commentLine.Trim();
                if (MultiLineSqlFeature)
                {
                    line = line.Replace("\r\n", LineSeparator)
                               .Replace("\r", LineSeparator)
                               .Replace("\n", LineSeparator);
                }
                if (!IsCommandString(line))
                {
                    continue;
                }
                int nameEndIndex = line.IndexOf(AttrPrefix, CommandPrefix.Length, StringComparison.Ordinal);
                if (nameEndIndex < 0)
                {
                    throw new JxlsCommentException($"Failed to parse command line [{line}]. Expected '{AttrPrefix}' symbol.");
                }
                string commandName = line.Substring(CommandPrefix.Length, nameEndIndex - CommandPrefix.Length).Trim();
                var attrMap = BuildAttrMap(line, nameEndIndex);
                var commandData = CreateCommandData(cellData, commandName, attrMap, transformer.Logger);
                if (commandData != null)
                {
                    commandDatas.Add(commandData);
                    var areas = BuildAreas(transformer, cellData, line);
                    foreach (var area in areas)
                    {
                        commandData.Command.AddArea(area);
                    }
                    if (areas.Count == 0)
                    {
                        var area = new XlsArea(commandData.AreaRef, transformer);
                        commandData.Command.AddArea(area);
                    }
                }
            }
            return commandDatas;
        }

        public static bool IsCommandString(string str)
            => str.StartsWith(CommandPrefix, StringComparison.Ordinal)
               && !str.StartsWith(CellData.JxParamsPrefix, StringComparison.Ordinal);

        private List<IArea> BuildAreas(ITransformer transformer, CellData cellData, string commandLine)
        {
            var areas = new List<IArea>();
            var match = AreasAttrRegexPattern.Match(commandLine);
            if (match.Success)
            {
                var areaRefs = ExtractAreaRefs(cellData, match.Value);
                foreach (var areaRef in areaRefs)
                {
                    areas.Add(new XlsArea(areaRef, transformer));
                }
            }
            return areas;
        }

        private static List<AreaRef> ExtractAreaRefs(CellData cellData, string areasAttr)
        {
            var areaRefs = new List<AreaRef>();
            foreach (Match match in RegexAreaRefPattern.Matches(areasAttr))
            {
                var areaRef = new AreaRef(match.Value);
                if (string.IsNullOrWhiteSpace(areaRef.SheetName))
                {
                    areaRef.FirstCellRef.SheetName = cellData.SheetName;
                    areaRef.LastCellRef.SheetName = cellData.SheetName;
                }
                areaRefs.Add(areaRef);
            }
            return areaRefs;
        }

        private static IDictionary<string, string> BuildAttrMap(string commandLine, int nameEndIndex)
        {
            int paramsEndIndex = commandLine.LastIndexOf(AttrSuffix, StringComparison.Ordinal);
            if (paramsEndIndex < 0)
            {
                throw new JxlsCommentException($"Failed to parse command line '{commandLine}'. Expected '{AttrSuffix}' symbol.");
            }
            string attrString = commandLine.Substring(nameEndIndex + 1, paramsEndIndex - nameEndIndex - 1).Trim();
            return ParseCommandAttributes(attrString);
        }

        private CommandData CreateCommandData(CellData cellData, string commandName, IDictionary<string, string> attrMap, IJxlsLogger logger)
        {
            var clazz = GetCommandClass(commandName);
            if (clazz == null)
            {
                throw new JxlsCommentException($"Failed to find Command class mapped to command name '{commandName}'");
            }
            try
            {
                if (Activator.CreateInstance(clazz) is not ICommand command)
                {
                    throw new JxlsCommentException($"Class '{clazz.FullName}' does not implement ICommand.");
                }
                foreach (var attr in attrMap)
                {
                    if (!string.Equals(attr.Key, LastCellAttrName, StringComparison.Ordinal))
                    {
                        ObjectPropertyAccess.SetObjectProperty(command, attr.Key, attr.Value, logger);
                    }
                }
                if (!attrMap.TryGetValue(LastCellAttrName, out var lastCellRef) || string.IsNullOrEmpty(lastCellRef))
                {
                    throw new JxlsCommentException($"Failed to find attribute '{LastCellAttrName}' for command '{commandName}' in cell {cellData.CellRef}");
                }
                var lastCell = new CellRef(lastCellRef);
                if (string.IsNullOrWhiteSpace(lastCell.SheetName))
                {
                    lastCell.SheetName = cellData.SheetName;
                }
                return new CommandData(new AreaRef(cellData.CellRef, lastCell), command);
            }
            catch (JxlsCommentException)
            {
                throw;
            }
            catch (Exception e)
            {
                throw new JxlsCommentException($"Failed to instantiate command class '{clazz.FullName}' mapped to command name '{commandName}'", e);
            }
        }

        private static IDictionary<string, string> ParseCommandAttributes(string attrString)
        {
            var attrMap = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (Match match in AttrRegexPattern.Matches(attrString))
            {
                string attrData = match.Value;
                int attrNameEndIndex = attrData.IndexOf('=');
                string attrName = attrData.Substring(0, attrNameEndIndex).Trim();
                string attrValuePart = attrData.Substring(attrNameEndIndex + 1).Trim();
                string attrValue = attrValuePart.Substring(1, attrValuePart.Length - 2);
                attrMap[attrName] = attrValue;
            }
            return attrMap;
        }

        protected void AddAreaListener(IAreaListener areaListener, AreaRef areaRef, List<IArea> areas)
        {
            foreach (var area in areas)
            {
                if (areaRef.Equals(area.AreaRef))
                {
                    area.AddAreaListener(areaListener);
                    return;
                }
                foreach (var command in area.CommandDataList)
                {
                    AddAreaListener(areaListener, areaRef, command.Command.AreaList);
                }
            }
        }
    }
}
