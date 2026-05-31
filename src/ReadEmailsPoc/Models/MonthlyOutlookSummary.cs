namespace ReadEmailsPoc.Models;

public sealed record MonthlyOutlookSummary(
    int EmailCount,
    int EventCount,
    DateTimeOffset MonthStart,
    DateTimeOffset MonthEnd);
