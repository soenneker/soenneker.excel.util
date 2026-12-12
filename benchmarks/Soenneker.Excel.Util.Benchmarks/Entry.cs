public sealed record Entry
{
    public int Id { get; set; }
    public string Name { get; set; } = "";
    public double Amount { get; set; }
    public bool Active { get; set; }
    public string Region { get; set; } = "";
}
