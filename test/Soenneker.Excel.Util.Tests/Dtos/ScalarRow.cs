using System;

namespace Soenneker.Excel.Util.Tests.Dtos;

public sealed record ScalarRow
{
    public string? Text { get; set; }
    public bool? Flag { get; set; }
    public decimal? Amount { get; set; }
    public long? Id { get; set; }
    public DateTimeOffset? When { get; set; }
    public DateOnly? Day { get; set; }
    public TimeOnly? At { get; set; }
    public TimeSpan? Duration { get; set; }
    public Guid? Key { get; set; }
    public double? Ratio { get; set; }
}
