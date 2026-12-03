namespace Jxls.Functions
{
    public interface ISummarizerBuilder<out T>
    {
        ISummarizer<T> Build();
    }
}
