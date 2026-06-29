# Work IQ API Series

Code samples for the blog series **"Meet Work IQ: The Intelligence Behind Copilot, Now an API You Can Build On"** published at [codingwithramin.com](https://codingwithramin.com/?p=624).

Work IQ is the intelligence layer that powers Microsoft 365 Copilot, now available as a developer API. It lets you build agents that can reason across email, meetings, files, chats, and people — with permission trimming built in, no RAG pipeline required.

## Series overview

| Part | Project | What it covers |
|------|---------|----------------|
| 1 | `Part1.GettingStarted` | First A2A call with raw `HttpClient` — token, message, answer, citations |
| 2 | `Part2.ConversationalAgent` | A2A .NET SDK, multi-turn conversations, streaming (SSE) |
| 3 | *(coming soon)* | Work IQ MCP tools |
| 4 | *(coming soon)* | Workspaces for long-running agents, REST protocol |

## Prerequisites

- [.NET 10 SDK](https://dotnet.microsoft.com/download)
- A Microsoft 365 tenant
- An Entra app registration with the `WorkIQAgent.Ask` delegated permission (`api://workiq.svc.cloud.microsoft/.default`) and admin consent granted
- Copilot Credits available in the tenant (Work IQ is billed consumptively — no per-user Copilot license required as of GA on June 16, 2026)

## Part 1 — Getting Started

**`Part1.GettingStarted`** is the smallest thing that proves the concept: a console app that sends one question to Work IQ over A2A and prints the grounded answer with its citations. It uses raw `HttpClient` + `System.Text.Json` (no A2A SDK) so you can see exactly what goes over the wire.

### Setup

1. [Register an Entra app](https://portal.azure.com) with a **Public client/native** redirect URI of `http://localhost`.
2. Add the delegated permission `api://workiq.svc.cloud.microsoft/.default` and grant admin consent.
3. Copy your **Application (client) ID** and **Directory (tenant) ID**.
4. Open [Part1.GettingStarted/Program.cs](Part1.GettingStarted/Program.cs) and replace the two placeholders at the top:

```csharp
const string ClientId = "<your-app-client-id>";
const string TenantId = "<your-tenant-id>";
```

### Run

```bash
cd Part1.GettingStarted
dotnet run
```

A browser window opens for interactive sign-in. After sign-in, you'll see a grounded answer and the source citations:

```
Today you have: 9 AM standup, 11 AM review with Dana, 2 PM customer call.

Sources:
  • Calendar  https://outlook.office.com/...
```

### Key things to know

- **POST to the base URL.** A2A puts the method name (`SendMessage`) inside the JSON-RPC body, not the URL path.
- **`A2A-Version: 1.0` header is required.** Without it the gateway defaults to v0.3 and returns JSON-RPC `-32601 Method not found`.
- **`role` is `ROLE_USER`** (screaming snake case) — that's the A2A v1.0 wire shape.
- **Send `Location` metadata** for any time-sensitive question ("today", "this week") so Work IQ can resolve the user's local time.
- **Application-only auth is not supported by design.** Every call runs as the signed-in user; Work IQ never returns content outside that user's permissions.

## Part 2 — Conversational Agent

**`Part2.ConversationalAgent`** rebuilds the same Work IQ call with the A2A .NET SDK, then turns it into a real conversation: it reuses `contextId` across turns, streams the answer as it arrives, and prints source citations at the end.

### Setup

1. Use the same Entra app registration and delegated permission from Part 1.
2. Open [Part2.ConversationalAgent/Program.cs](Part2.ConversationalAgent/Program.cs) and replace the two placeholders at the top:

```csharp
const string ClientId = "<your-app-client-id>";
const string TenantId = "<your-tenant-id>";
```

### Run

```bash
cd Part2.ConversationalAgent
dotnet run
```

After interactive sign-in, you'll get a simple REPL:

```text
Ask Work IQ something ('quit' to exit).

You > What meetings do I have today?
Agent > Today you have: 9 AM standup, 11 AM review with Dana, 2 PM customer call.

Sources:
  • Calendar  https://outlook.office.com/...
```

Ask a follow-up and the sample will continue the same thread by sending back the previous `contextId`:

```text
You > Who's organizing the 2 PM one?
Agent > The 2 PM customer call is organized by Priya Nair.
```

### Key things to know

- **The SDK handles the JSON-RPC plumbing.** You still bring your own authenticated `HttpClient` and set the `A2A-Version: 1.0` header yourself.
- **Conversation state is just `contextId`.** The sample captures it from the response stream and sends it back on the next turn.
- **Streaming answers arrive as `ArtifactUpdate` events.** The sample handles both append and replace semantics so output renders cleanly in the console.
- **Citations currently arrive in status metadata.** The sample reads `attributions` from `Status.Message.Metadata` and prints them after the streamed answer completes.

## License

MIT
