using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using Microsoft.Identity.Client;

// --- 1. Acquire a delegated token for the Work IQ resource ---
const string ClientId = "<your-app-client-id>";
const string TenantId = "<your-tenant-id>";
const string Scope    = "api://workiq.svc.cloud.microsoft/.default";
const string Endpoint = "https://workiq.svc.cloud.microsoft/a2a/";

var app = PublicClientApplicationBuilder
    .Create(ClientId)
    .WithAuthority($"https://login.microsoftonline.com/{TenantId}")
    .WithDefaultRedirectUri()
    .Build();

var auth = await app
    .AcquireTokenInteractive(new[] { Scope })
    .ExecuteAsync();

// --- 2. Build an HttpClient pointed at the Work IQ gateway ---
var http = new HttpClient();
http.DefaultRequestHeaders.Authorization =
    new AuthenticationHeaderValue("Bearer", auth.AccessToken);
http.DefaultRequestHeaders.Accept.Add(
    new MediaTypeWithQualityHeaderValue("application/json"));

// Opt in to the A2A v1.0 wire format. Without this header the gateway
// defaults to v0.3 and the v1.0 method name below returns
// JSON-RPC -32601 "Method not found". This one line costs people hours.
http.DefaultRequestHeaders.TryAddWithoutValidation("A2A-Version", "1.0");

// --- 3. Build an A2A message wrapped in a JSON-RPC envelope ---
var message = new Dictionary<string, object?>
{
    ["role"]      = "ROLE_USER",
    ["messageId"] = Guid.NewGuid().ToString(),
    ["parts"]     = new object[] { new { text = "What meetings do I have today?" } },
    // Location lets Work IQ resolve "today" / "this week" in the user's local time.
    ["metadata"]  = new Dictionary<string, object>
    {
        ["Location"] = new
        {
            timeZoneOffset = (int)TimeZoneInfo.Local.BaseUtcOffset.TotalMinutes,
            timeZone = TimeZoneInfo.Local.Id
        }
    }
};

var rpc = new
{
    jsonrpc = "2.0",
    id      = Guid.NewGuid().ToString(),
    method  = "SendMessage",   // sync; "SendStreamingMessage" for SSE (Part 2)
    @params = new { message }
};

var content = new StringContent(
    JsonSerializer.Serialize(rpc), Encoding.UTF8, "application/json");

// --- 4. POST to the gateway base URL — the method lives in the body, not the path ---
var response = await http.PostAsync(Endpoint, content);
var body = await response.Content.ReadAsStringAsync();

if (!response.IsSuccessStatusCode)
{
    Console.WriteLine($"{(int)response.StatusCode} {response.StatusCode}\n{body}");
    return;
}

// --- 5. Pull the answer out of result.task.artifacts[].parts[].text ---
using var doc = JsonDocument.Parse(body);
var result = doc.RootElement.GetProperty("result");

Console.WriteLine(ExtractAnswer(result));
PrintCitations(result);

static string ExtractAnswer(JsonElement result)
{
    // A completed task carries the answer as one or more artifacts.
    if (result.TryGetProperty("task", out var task) &&
        task.TryGetProperty("artifacts", out var artifacts))
    {
        var sb = new StringBuilder();
        foreach (var artifact in artifacts.EnumerateArray())
            if (artifact.TryGetProperty("parts", out var parts))
                foreach (var p in parts.EnumerateArray())
                    if (p.TryGetProperty("text", out var t))
                        sb.Append(t.GetString());
        return sb.ToString();
    }
    return "(no answer found)";
}

static void PrintCitations(JsonElement result)
{
    // Metadata can sit on the task's status message; shape mirrors the streaming case.
    if (!result.TryGetProperty("task", out var task) ||
        !task.TryGetProperty("status", out var status) ||
        !status.TryGetProperty("message", out var msg) ||
        !msg.TryGetProperty("metadata", out var meta) ||
        !meta.TryGetProperty("attributions", out var attributions) ||
        attributions.ValueKind != JsonValueKind.Array)
        return;

    Console.WriteLine("\nSources:");
    foreach (var a in attributions.EnumerateArray())
    {
        var name = a.TryGetProperty("providerDisplayName", out var n) ? n.GetString() : "(source)";
        var url  = a.TryGetProperty("seeMoreWebUrl", out var u) ? u.GetString() : "";
        Console.WriteLine($"  • {name}  {url}");
    }
}
