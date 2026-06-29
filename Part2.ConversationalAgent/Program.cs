using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using A2A;
using Microsoft.Identity.Client;

// ─────────────────────────────────────────────────────────────────────────
// Work IQ — Part 2: a conversational agent over A2A (SDK + multi-turn + streaming)
// Companion code for codingwithramin.com.
//
// Replace the two placeholders below, then: dotnet run
// ─────────────────────────────────────────────────────────────────────────

const string ClientId = "<your-app-client-id>";
const string TenantId = "<your-tenant-id>";
const string Scope    = "api://workiq.svc.cloud.microsoft/.default";
const string Endpoint = "https://workiq.svc.cloud.microsoft/a2a/";

// --- Auth: interactive sign-in (same flow as Part 1) ---
var app = PublicClientApplicationBuilder
    .Create(ClientId)
    .WithAuthority($"https://login.microsoftonline.com/{TenantId}")
    .WithDefaultRedirectUri()
    .Build();

var auth = await app.AcquireTokenInteractive(new[] { Scope }).ExecuteAsync();

// --- Bring your own authed HttpClient, then hand it to the SDK ---
var http = new HttpClient();
http.DefaultRequestHeaders.Authorization =
    new AuthenticationHeaderValue("Bearer", auth.AccessToken);
// Still required — opts in to the A2A v1.0 wire format (see Part 1).
http.DefaultRequestHeaders.TryAddWithoutValidation("A2A-Version", "1.0");

var client = new A2AClient(new Uri(Endpoint), http);

// --- Conversation loop, carrying contextId across turns ---
string? contextId = null;
Console.WriteLine("Ask Work IQ something ('quit' to exit).\n");

while (true)
{
    Console.Write("You > ");
    var input = Console.ReadLine();
    if (string.IsNullOrWhiteSpace(input) ||
        input.Equals("quit", StringComparison.OrdinalIgnoreCase))
        break;

    var message = new Message
    {
        Role      = Role.User,
        MessageId = Guid.NewGuid().ToString(),
        ContextId = contextId,                 // null on turn 1, reused after
        Parts     = [Part.FromText(input)],
        Metadata  = new Dictionary<string, JsonElement>
        {
            ["Location"] = JsonSerializer.SerializeToElement(new
            {
                timeZoneOffset = (int)TimeZoneInfo.Local.BaseUtcOffset.TotalMinutes,
                timeZone = TimeZoneInfo.Local.Id
            })
        }
    };

    Console.Write("Agent > ");
    contextId = await StreamAnswer(client, message);
    Console.WriteLine("\n");
}

// ─────────────────────────────────────────────────────────────────────────
// Streaming: consume the A2A event stream and print the answer as it arrives.
// Returns the contextId so the caller can continue the thread on the next turn.
// ─────────────────────────────────────────────────────────────────────────
static async Task<string?> StreamAnswer(A2AClient client, Message message)
{
    string? contextId = null;
    var buffers = new Dictionary<string, StringBuilder>();
    Dictionary<string, JsonElement>? finalMetadata = null;

    await foreach (var evt in client.SendStreamingMessageAsync(
        new SendMessageRequest { Message = message }))
    {
        switch (evt.PayloadCase)
        {
            case StreamResponseCase.Task:
                contextId = evt.Task!.ContextId;
                break;

            case StreamResponseCase.StatusUpdate:
                var status = evt.StatusUpdate!;
                if (status.Status.Message is { } m)
                {
                    contextId     = m.ContextId ?? contextId;
                    finalMetadata = m.Metadata;          // where citations currently arrive (terminal event)

                    var thought = JoinText(m.Parts);
                    if (!string.IsNullOrEmpty(thought))
                        WriteDim($"\n  [{thought}]");     // progress / status line
                }
                break;

            case StreamResponseCase.ArtifactUpdate:
                var au = evt.ArtifactUpdate!;
                var id = au.Artifact.ArtifactId;
                if (!buffers.TryGetValue(id, out var sb))
                    buffers[id] = sb = new StringBuilder();

                var chunk = JoinText(au.Artifact.Parts);

                if (au.Append)
                {
                    sb.Append(chunk);
                    Console.Write(chunk);                 // print the delta
                }
                else
                {
                    // Replace: each chunk is a prefix-extension — print only the new suffix.
                    var old = sb.ToString();
                    sb.Clear();
                    sb.Append(chunk);
                    Console.Write(chunk.StartsWith(old, StringComparison.Ordinal)
                        ? chunk[old.Length..]
                        : chunk);
                }
                break;
        }
    }

    if (finalMetadata is not null) PrintCitations(finalMetadata);
    return contextId;

    static string JoinText(IEnumerable<Part> parts) =>
        string.Join("", parts
            .Where(p => p.ContentCase == PartContentCase.Text)
            .Select(p => p.Text));
}

static void PrintCitations(Dictionary<string, JsonElement> metadata)
{
    if (!metadata.TryGetValue("attributions", out var attrs) ||
        attrs.ValueKind != JsonValueKind.Array)
        return;

    Console.WriteLine("\n\nSources:");
    foreach (var a in attrs.EnumerateArray())
    {
        var name = a.TryGetProperty("providerDisplayName", out var n) ? n.GetString() : "(source)";
        var url  = a.TryGetProperty("seeMoreWebUrl", out var u) ? u.GetString() : "";
        Console.WriteLine($"  • {name}  {url}");
    }
}

static void WriteDim(string s)
{
    Console.ForegroundColor = ConsoleColor.DarkGray;
    Console.WriteLine(s);
    Console.ResetColor();
}