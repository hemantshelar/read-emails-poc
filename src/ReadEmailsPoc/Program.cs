using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.DependencyInjection;
using ReadEmailsPoc.Auth;
using ReadEmailsPoc.Configuration;
using ReadEmailsPoc.Services;

var configuration = new ConfigurationBuilder()
    .SetBasePath(AppContext.BaseDirectory)
    .AddJsonFile("appsettings.json", optional: false, reloadOnChange: true)
    .AddUserSecrets<Program>(optional: true)
    .Build();

var azureAdOptions = configuration.GetSection(AzureAdOptions.SectionName).Get<AzureAdOptions>()
    ?? throw new InvalidOperationException("AzureAd configuration section is missing.");

var authProvider = new GraphAuthProvider(azureAdOptions);

Console.WriteLine("Signing in to Microsoft 365...");
var graphClient = await authProvider.CreateAuthenticatedClientAsync();

var me = await graphClient.Me.GetAsync();
var userEmail = me?.UserPrincipalName ?? me?.Mail ?? "signed-in user";

var services = new ServiceCollection();
services.AddSingleton(graphClient);
services.AddSingleton<IOutlookReader, OutlookReader>();

using var serviceProvider = services.BuildServiceProvider();
var outlookReader = serviceProvider.GetRequiredService<IOutlookReader>();

Console.WriteLine($"Fetching current month summary for {userEmail}...");
var summary = await outlookReader.GetCurrentMonthSummaryAsync();

var monthLabel = summary.MonthStart.ToString("MMMM yyyy");
Console.WriteLine();
Console.WriteLine($"{monthLabel} summary for {userEmail}:");
Console.WriteLine($"  Emails received: {summary.EmailCount}");
Console.WriteLine($"  Calendar events: {summary.EventCount}");
