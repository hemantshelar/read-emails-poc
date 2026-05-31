using ReadEmailsPoc.Models;

namespace ReadEmailsPoc.Services;

public interface IOutlookReader
{
    Task<MonthlyOutlookSummary> GetCurrentMonthSummaryAsync(CancellationToken cancellationToken = default);
}
