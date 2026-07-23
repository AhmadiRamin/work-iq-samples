// Part 4 — Long-running agents with Work IQ.
// A weekly digest agent over the Work IQ REST (Chat) domain, with a workspace
// seam for persistent state. Today the seam is a local folder; when the
// Work IQ Workspaces API reference is published, swap LocalFolderWorkspace
// for an implementation against it — nothing else changes.
// Blog post: https://codingwithramin.com (Part 4 of the Work IQ series).

using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using Microsoft.Identity.Client;

const string ClientId = "<your-app-client-id>";
const string TenantId = "<your-tenant-id>";
const string Scope    = "api://workiq.svc.cloud.microsoft/.default";

// --- Auth: same delegated flow as every part of this series ---
var app = PublicClientApplicationBuilder
    .Create(ClientId)
    .WithAuthority($"https://login.microsoftonline.com/{TenantId}")
    .WithDefaultRedirectUri()
    .Build();

var auth = await app.AcquireTokenInteractive([Scope]).ExecuteAsync();

var http = new HttpClient();
http.DefaultRequestHeaders.Authorization =
    new AuthenticationHeaderValue("Bearer", auth.AccessToken);

var workspace = new LocalFolderWorkspace("contoso-migration"); // the seam
var client    = new WorkIQRestClient(http);

// --- The weekly run: persist -> recall -> compare ---
var lastDigest = await workspace.LoadAsync("latest-digest.md");
var conversationId = await client.CreateConversationAsync();
Console.WriteLine($"Conversation: {conversationId}");
Console.WriteLine(lastDigest is null
    ? "No previous digest found — this is week one.\n"
    : "Loaded last week's digest from the workspace.\n");

// Turn 1: what happened this week?
var (thisWeek, citations) = await client.ChatAsync(conversationId,
    "Summarize activity on the Contoso migration project this week: decisions made, " +
    "open blockers, and who owns each. Use my email, Teams messages, meetings, and files.");

// Turn 2: same conversation, last week's digest injected as extra grounding.
string digest;
if (lastDigest is not null)
{
    (digest, _) = await client.ChatAsync(conversationId,
        "Compare this week's status against last week's digest below. What moved, " +
        "what's newly blocked, and what has been stalled for two weeks or more?",
        extraContext: lastDigest);
}
else
{
    digest = thisWeek; // first run: nothing to compare against yet
}

await workspace.SaveAsync("latest-digest.md", digest);
await workspace.SaveAsync($"digest-{DateTime.UtcNow:yyyy-MM-dd}.md", digest);

Console.WriteLine(digest);
Console.WriteLine("\nSources:");
foreach (var (name, url) in citations)
    Console.WriteLine($"  • {name}  {url}");

// --- The seam. Two methods; the agent never knows where state lives. ---
public interface IAgentWorkspace
{
    Task<string?> LoadAsync(string name);
    Task SaveAsync(string name, string content);
}

// Today: a local folder. Replace with a Work IQ Workspaces implementation
// (tenant-boundary SharePoint Embedded storage) once its API reference ships.
public sealed class LocalFolderWorkspace(string workspaceName) : IAgentWorkspace
{
    private readonly string _root = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
        "WorkIQAgent", workspaceName);

    public async Task<string?> LoadAsync(string name)
    {
        var path = Path.Combine(_root, name);
        return File.Exists(path) ? await File.ReadAllTextAsync(path) : null;
    }

    public async Task SaveAsync(string name, string content)
    {
        Directory.CreateDirectory(_root);
        await File.WriteAllTextAsync(Path.Combine(_root, name), content);
    }
}

// --- Thin client over the Work IQ REST Chat API ---
public sealed class WorkIQRestClient(HttpClient http)
{
    private const string BaseUrl = "https://workiq.svc.cloud.microsoft/rest";

    public async Task<string> CreateConversationAsync()
    {
        var response = await http.PostAsync($"{BaseUrl}/conversations",
            new StringContent("{}", Encoding.UTF8, "application/json"));
        response.EnsureSuccessStatusCode();

        using var doc = JsonDocument.Parse(await response.Content.ReadAsStringAsync());
        return doc.RootElement.GetProperty("id").GetString()!;
    }

    public async Task<(string Text, List<(string Name, string Url)> Citations)> ChatAsync(
        string conversationId, string prompt, string? extraContext = null)
    {
        var body = new Dictionary<string, object?>
        {
            ["message"]      = new { text = prompt },
            // Required on every chat call — this is not A2A's optional metadata.
            // The API wants IANA (e.g. "America/Los_Angeles"), but TimeZoneInfo.Local.Id
            // returns the Windows name (e.g. "Pacific Standard Time") on Windows.
            ["locationHint"] = new { timeZone = TimeZoneInfo.TryConvertWindowsIdToIanaId(TimeZoneInfo.Local.Id, out var ianaId) ? ianaId : TimeZoneInfo.Local.Id }
        };

        // additionalContext is documented "extra grounding" — it's how we hand
        // the agent its own memory of last week without any retrieval pipeline.
        if (extraContext is not null)
            body["additionalContext"] = new[] { new { text = extraContext } };

        var response = await http.PostAsync(
            $"{BaseUrl}/conversations/{conversationId}/chat",
            new StringContent(JsonSerializer.Serialize(body), Encoding.UTF8, "application/json"));
        if (!response.IsSuccessStatusCode)
        {
            var errorBody = await response.Content.ReadAsStringAsync();
            Console.Error.WriteLine($"Chat failed ({(int)response.StatusCode} {response.StatusCode}): {errorBody}");
        }
        response.EnsureSuccessStatusCode();

        using var doc = JsonDocument.Parse(await response.Content.ReadAsStringAsync());

        // The turn comes back as messages[]: our prompt first, Copilot's answer last.
        var answer = doc.RootElement.GetProperty("messages").EnumerateArray().Last();
        var text = answer.GetProperty("text").GetString() ?? "";

        var citations = new List<(string, string)>();
        if (answer.TryGetProperty("attributions", out var attrs))
            foreach (var a in attrs.EnumerateArray())
                if (a.TryGetProperty("attributionType", out var t) && t.GetString() == "citation")
                    citations.Add((
                        a.GetProperty("providerDisplayName").GetString() ?? "(source)",
                        a.GetProperty("seeMoreWebUrl").GetString() ?? ""));

        return (text, citations);
    }
}
