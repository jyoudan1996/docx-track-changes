namespace TrackChanges.Core;

public class RevisionContext
{
    private int _nextId = 1;

    public string Author { get; }
    public DateTime Date  { get; }
    public string DateStr => Date.ToString("yyyy-MM-ddTHH:mm:ssZ");

    public RevisionContext(string author, DateTime? date = null)
    {
        Author = author;
        Date   = date ?? DateTime.UtcNow;
    }

    public string NextId() => (_nextId++).ToString();
}
