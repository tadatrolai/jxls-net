namespace Jxls.Functions
{
    public interface ISummarizer<out T>
    {
        void Add(object? number);
        T GetSum();
    }
}
