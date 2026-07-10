// Part 3 — Work IQ as MCP tools.
// Connects to the remote Work IQ MCP server (GA) and runs the full loop:
// list tools -> search_paths -> get_schema -> fetch -> ask -> create_entity.
// Blog post: https://codingwithramin.com (Part 3 of the Work IQ series).

using System.Text.Json;
using Microsoft.Identity.Client;
using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;

const string ClientId = "<your-app-client-id>";
const string TenantId = "<your-tenant-id>";
const string Scope    = "api://workiq.svc.cloud.microsoft/.default";
const string Endpoint = "https://workiq.svc.cloud.microsoft/mcp";

// --- Auth: same delegated flow as Parts 1 and 2 ---
var app = PublicClientApplicationBuilder
    .Create(ClientId)
    .WithAuthority($"https://login.microsoftonline.com/{TenantId}")
    .WithDefaultRedirectUri()
    .Build();

var auth = await app.AcquireTokenInteractive([Scope]).ExecuteAsync();

// --- Connect: hand the bearer token to the MCP transport ---
var transport = new HttpClientTransport(new HttpClientTransportOptions
{
    Endpoint = new Uri(Endpoint),
    AdditionalHeaders = new Dictionary<string, string>
    {
        ["Authorization"] = $"Bearer {auth.AccessToken}"
    }
});

await using var mcp = await McpClient.CreateAsync(transport);

// --- Act 1: the entire M365 surface, ten tools ---
Console.WriteLine("== The ten tools ==");
foreach (var tool in await mcp.ListToolsAsync())
    Console.WriteLine($"  {tool.Name,-16} {tool.Description}");

// --- Act 2: discover a path, then introspect its schema ---
var paths = await mcp.CallToolAsync("search_paths",
    new Dictionary<string, object?> { ["filter"] = "messages" });
PrintResult("search_paths(\"messages\")", paths);

var schema = await mcp.CallToolAsync("get_schema",
    new Dictionary<string, object?>
    {
        ["path"] = "/me/messages",
        ["operationType"] = "create",
        ["format"] = "typescript"   // TS is compact and model-friendly
    });
PrintResult("get_schema(/me/messages, create)", schema);

// --- Act 3: read, reason, write ---
var inbox = await mcp.CallToolAsync("fetch",
    new Dictionary<string, object?>
    {
        ["entityUrls"] = new[] { "/me/messages?$top=5&$select=subject,from,receivedDateTime" }
    });
PrintResult("fetch(/me/messages)", inbox);

var answer = await mcp.CallToolAsync("ask",
    new Dictionary<string, object?>
    {
        ["question"] = "Which of my unread emails from this week most needs a reply, and why?",
        ["timeZone"] = TimeZoneInfo.Local.Id
    });
PrintResult("ask(...)", answer);

// jsonBody is a JSON *string* — serialize, don't pass an object.
var draftJson = JsonSerializer.Serialize(new
{
    subject = "Follow-up: Contoso migration",
    body = new
    {
        contentType = "text",
        content = "Drafted by my Work IQ MCP agent — review before sending."
    }
});

var draft = await mcp.CallToolAsync("create_entity",
    new Dictionary<string, object?>
    {
        ["parentUrl"] = "/me/messages",
        ["jsonBody"]  = draftJson
    });
PrintResult("create_entity(/me/messages)", draft);

Console.WriteLine("\nDone. Check your Drafts folder in Outlook for the proof.");

// MCP results carry data in two places: text content blocks and structuredContent.
static void PrintResult(string label, CallToolResult result)
{
    Console.WriteLine($"\n== {label} ==");

    if (result.IsError == true)
        Console.WriteLine("  (tool returned an error)");

    foreach (var block in result.Content)
        if (block is TextContentBlock text)
            Console.WriteLine(Truncate(text.Text));

    if (result.StructuredContent is { } structured)
        Console.WriteLine(Truncate(JsonSerializer.Serialize(structured,
            new JsonSerializerOptions { WriteIndented = true })));

    static string Truncate(string s) =>
        s.Length <= 2000 ? s : s[..2000] + "\n  … (truncated for console)";
}
