using System.Collections.Generic;
using Jxls.Area;
using Jxls.Common;
using Jxls.Transform;

namespace Jxls.Builder.Xls
{
    public abstract class AbstractAreaBuilder : IAreaBuilder
    {
        public virtual List<IArea> Build(ITransformer transformer, bool clearTemplateCells)
        {
            var allCommands = new List<CommandData>();
            var allAreas = new List<IArea>();
            var userAreas = new List<IArea>();

            foreach (var d in transformer.GetCommentedCells())
            {
                if (d.CellComment != null)
                {
                    var commandDatas = BuildCommands(transformer, d, d.CellComment);
                    ProcessCommandData(commandDatas, allCommands, allAreas, userAreas, transformer);
                }
            }

            return ProcessCommands(allCommands, allAreas, userAreas, clearTemplateCells);
        }

        protected abstract List<CommandData> BuildCommands(ITransformer transformer, CellData cellData, string text);

        protected virtual void ProcessCommandData(
            List<CommandData> commandDatas,
            List<CommandData> allCommands,
            List<IArea> allAreas,
            List<IArea> userAreas,
            ITransformer transformer)
        {
            foreach (var commandData in commandDatas)
            {
                if (commandData.Command is AreaCommand)
                {
                    var userArea = new XlsArea(commandData.AreaRef, transformer);
                    allAreas.Add(userArea);
                    userAreas.Add(userArea);
                }
                else
                {
                    var areas = commandData.Command.AreaList;
                    allAreas.AddRange(areas);
                    allCommands.Add(commandData);
                }
            }
        }

        protected virtual List<IArea> ProcessCommands(
            List<CommandData> allCommands,
            List<IArea> allAreas,
            List<IArea> userAreas,
            bool clearTemplateCells)
        {
            for (int i = 0; i < allCommands.Count; i++)
            {
                var commandData = allCommands[i];
                var commandAreaRef = commandData.AreaRef;
                var commandAreas = commandData.Command.AreaList;
                IArea? minArea = null;
                var minAreas = new List<IArea>();

                foreach (var area in allAreas)
                {
                    if (commandAreas.Contains(area) || !area.AreaRef.Contains(commandAreaRef))
                    {
                        continue;
                    }
                    bool belongsToNextCommand = false;
                    for (int j = i + 1; j < allCommands.Count; j++)
                    {
                        var nextCommand = allCommands[j];
                        if (nextCommand.Command.AreaList.Contains(area))
                        {
                            belongsToNextCommand = true;
                            break;
                        }
                    }
                    if (belongsToNextCommand || (minArea != null && !minArea.AreaRef.Contains(area.AreaRef)))
                    {
                        continue;
                    }
                    if (minArea != null && minArea.Equals(area))
                    {
                        minAreas.Add(area);
                    }
                    else
                    {
                        minArea = area;
                        minAreas.Clear();
                        minAreas.Add(minArea);
                    }
                }

                foreach (var area in minAreas)
                {
                    area.AddCommand(commandData.AreaRef, commandData.Command);
                }
            }

            if (clearTemplateCells)
            {
                foreach (var area in userAreas)
                {
                    area.ClearCells();
                }
            }
            return userAreas;
        }
    }
}
