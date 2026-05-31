using Microsoft.Graph;
using Microsoft.Graph.Models;
using ReadEmailsPoc.Models;

namespace ReadEmailsPoc.Services;

public sealed class OutlookReader(GraphServiceClient graphClient) : IOutlookReader
{
    private readonly GraphServiceClient _graphClient = graphClient;

    public async Task<MonthlyOutlookSummary> GetCurrentMonthSummaryAsync(
        CancellationToken cancellationToken = default)
    {
        var (monthStart, monthEnd) = GetCurrentMonthUtcRange();

        var emailCountTask = GetEmailCountAsync(monthStart, monthEnd, cancellationToken);
        var eventCountTask = GetEventCountAsync(monthStart, monthEnd, cancellationToken);

        await Task.WhenAll(emailCountTask, eventCountTask);

        return new MonthlyOutlookSummary(
            EmailCount: await emailCountTask,
            EventCount: await eventCountTask,
            MonthStart: monthStart,
            MonthEnd: monthEnd);
    }

    private static (DateTimeOffset MonthStart, DateTimeOffset MonthEnd) GetCurrentMonthUtcRange()
    {
        var now = DateTimeOffset.UtcNow;
        var monthStart = new DateTimeOffset(now.Year, now.Month, 1, 0, 0, 0, TimeSpan.Zero);
        var monthEnd = monthStart.AddMonths(1);
        return (monthStart, monthEnd);
    }

    private async Task<int> GetEmailCountAsync(
        DateTimeOffset monthStart,
        DateTimeOffset monthEnd,
        CancellationToken cancellationToken)
    {
        var filter =
            $"receivedDateTime ge {monthStart:yyyy-MM-ddTHH:mm:ssZ} and receivedDateTime lt {monthEnd:yyyy-MM-ddTHH:mm:ssZ}";

        var response = await _graphClient.Me.Messages.GetAsync(requestConfiguration =>
        {
            requestConfiguration.QueryParameters.Filter = filter;
            requestConfiguration.QueryParameters.Count = true;
            requestConfiguration.QueryParameters.Top = 1;
            requestConfiguration.QueryParameters.Select = ["id"];
            requestConfiguration.Headers.Add("ConsistencyLevel", "eventual");
        }, cancellationToken);

        return (int?)(response?.OdataCount) ?? 0;
    }

    private async Task<int> GetEventCountAsync(
        DateTimeOffset monthStart,
        DateTimeOffset monthEnd,
        CancellationToken cancellationToken)
    {
        var response = await _graphClient.Me.CalendarView.GetAsync(requestConfiguration =>
        {
            requestConfiguration.QueryParameters.StartDateTime = monthStart.ToString("o");
            requestConfiguration.QueryParameters.EndDateTime = monthEnd.ToString("o");
            requestConfiguration.QueryParameters.Select = ["id"];
            requestConfiguration.QueryParameters.Top = 999;
        }, cancellationToken);

        if (response?.Value is null)
        {
            return 0;
        }

        var count = 0;
        var pageIterator = PageIterator<Event, EventCollectionResponse>.CreatePageIterator(
            _graphClient,
            response,
            _ =>
            {
                count++;
                return true;
            });

        await pageIterator.IterateAsync(cancellationToken);
        return count;
    }
}
