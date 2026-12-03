using Jxls.Command;
using Jxls.Common;

namespace Jxls.Area
{
    public class CommandData
    {
        public CellRef SourceStartCellRef { get; set; }
        public Size SourceSize { get; set; }
        public CellRef StartCellRef { get; set; }
        public Size Size { get; set; }
        public ICommand Command { get; }

        public CommandData(AreaRef areaRef, ICommand command)
        {
            StartCellRef = areaRef.FirstCellRef;
            Size = areaRef.Size;
            Command = command;
            SourceStartCellRef = StartCellRef;
            SourceSize = Size;
        }

        public CommandData(string areaRef, ICommand command)
            : this(new AreaRef(areaRef), command)
        {
        }

        public CommandData(CellRef startCellRef, Size size, ICommand command)
        {
            StartCellRef = startCellRef;
            Size = size;
            Command = command;
            SourceStartCellRef = startCellRef;
            SourceSize = size;
        }

        public AreaRef AreaRef => new(StartCellRef, Size);

        public void Reset()
        {
            StartCellRef = SourceStartCellRef;
            Size = SourceSize;
            Command.Reset();
        }

        public void ResetStartCellAndSize()
        {
            StartCellRef = SourceStartCellRef;
            Size = SourceSize;
        }
    }
}
