namespace Jxls.Builder
{
    public interface ISheetCreator
    {
        object CreateSheet(object workbook, string sourceSheetName, string targetSheetName);
    }
}
