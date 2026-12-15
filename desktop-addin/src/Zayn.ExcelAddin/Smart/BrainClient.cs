using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Net.Http;
using System.Text;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using Zayn.ExcelAddin.Diagnostics;

namespace Zayn.ExcelAddin.Smart;

/// <summary>Everything the AI needs to plan, captured on Excel's main thread. Plain data, no COM.</summary>
internal sealed class BrainJob
{
    public BrainJob(string question, string sheet, Table table, IReadOnlyList<ColumnProfile> profiles,
        IReadOnlyList<(string Role, string Text)> history, QueryPlan? lastPlan)
    {
        Question = question;
        Sheet = sheet;
        Table = table;
        Profiles = profiles;
        History = history;
        LastPlan = lastPlan;
    }

    public string Question { get; }

    public string Sheet { get; }

    public Table Table { get; }

    public IReadOnlyList<ColumnProfile> Profiles { get; }

    public IReadOnlyList<(string Role, string Text)> History { get; }

    public QueryPlan? LastPlan { get; }
}

/// <summary>What came back: a plan to run locally, a short reply to show as-is, or one of Zayn's own commands.</summary>
/// <param name="Command">The message rephrased as a Zayn command ("compare this week vs last week"), run locally.</param>
internal sealed record BrainResult(QueryPlan? Plan, string Intro, string? Reply, string? Command = null);

/// <summary>
/// Talks to the Zayn backend (which holds the Gemini key; the add-in never does).
/// </summary>
/// <remarks>
/// What is sent: column names and meanings, the values of category columns (so "Avondale" can be
/// recognised), 5 sample rows, the recent chat and the last plan. Never the whole sheet.
/// What comes back: column NAMES, mapped here to column positions. Unknown names are dropped.
///
/// Runs on a background thread so Excel never freezes while the AI thinks. Uses only
/// .NET Framework's own HttpClient and JavaScriptSerializer: no extra DLLs inside Excel.
/// </remarks>
internal static class BrainClient
{
    private const int SampleRows = 5;
    private const int MaxValuesPerColumn = 40;

    // Must be LONGER than the backend's worst case (2 Gemini attempts × 20 s), or a slow but
    // working answer would be reported as a failure. In the cloud, add the free server's wake-up (~1 min).
    private static readonly TimeSpan Wait = TimeSpan.FromSeconds(60);
    private static readonly TimeSpan CloudWait = TimeSpan.FromSeconds(100);

    // The brain lives on the same server as the owner's dashboard (AppInfo.CloudUrl): in the cloud
    // for the branches, or on this PC while developing. In the cloud the server only answers
    // connected PCs, so the PC's token goes with each question; the Gemini key never leaves it.
    // On this PC: UseProxy = false, a company proxy must never be asked to reach 127.0.0.1.
    private static readonly HttpClient Local = new(new HttpClientHandler { UseProxy = false }) { Timeout = Wait };
    private static readonly HttpClient Cloud = new() { Timeout = CloudWait };

    private static bool IsLocal(string url) => Uri.TryCreate(url, UriKind.Absolute, out var u) && u.IsLoopback;

    public static async Task<BrainResult> AskAsync(BrainJob job)
    {
        var server = AppInfo.CloudUrl;
        var local = IsLocal(server);
        if (!AppInfo.CloudUrlIsSafe(server))
        {
            Log.Warn("Brain: refused, the server address isn't https");
            return new BrainResult(null, string.Empty,
                "I can only use my AI brain over a secure (https) connection. Ask whoever set up Zayn to check its address.");
        }

        var json = new JavaScriptSerializer().Serialize(Request(job));
        try
        {
            using var request = new HttpRequestMessage(HttpMethod.Post, server + "/v1/brain")
            {
                Content = new StringContent(json, Encoding.UTF8, "application/json"),
            };
            if (Evidence.Sync.DeviceToken is { } token)
            {
                request.Headers.Authorization = new System.Net.Http.Headers.AuthenticationHeaderValue("Bearer", token);
            }

            using var response = await (local ? Local : Cloud).SendAsync(request).ConfigureAwait(false);
            var body = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
            if (response.StatusCode == System.Net.HttpStatusCode.Unauthorized)
            {
                Log.Warn("Brain: the server wants a connected PC");
                return new BrainResult(null, string.Empty,
                    "My AI brain works once this PC is connected to the owner's dashboard (Zayn → Help → Connect). " +
                    "Until then I can answer the simpler questions.");
            }

            if (!response.IsSuccessStatusCode)
            {
                Log.Warn($"Brain returned HTTP {(int)response.StatusCode}");
                return new BrainResult(null, string.Empty, "My AI brain had a problem with that question. Please try rephrasing it.");
            }

            return Parse(new JavaScriptSerializer().Deserialize<Dictionary<string, object>>(body), job.Table);
        }
        catch (TaskCanceledException ex)
        {
            // Connected, but no answer in time: usually a slow internet connection to Gemini.
            Log.Warn($"Brain timed out after {(local ? Wait : CloudWait).TotalSeconds:0} s", ex);
            return new BrainResult(null, string.Empty,
                "My AI brain is taking too long to answer (probably a slow internet connection). Please try again in a moment.");
        }
        catch (HttpRequestException ex)
        {
            Log.Warn("Brain not reachable", ex);
            return local
                // Nothing listening on the port: the backend isn't running (development).
                ? new BrainResult(null, string.Empty,
                    "My AI brain isn't running on this PC, so I can only answer the simpler questions right now.\n\n" +
                    "To start it: open the backend folder and run the command in its README, then ask again.")
                // No internet: Zayn's own answers still work offline.
                : new BrainResult(null, string.Empty,
                    "I can't reach my AI brain (no internet right now?), so I can only answer the simpler questions. Try again in a moment.");
        }
    }

    private static object Request(BrainJob job) => new
    {
        question = job.Question,
        sheet = new
        {
            name = job.Sheet,
            rows = job.Table.DataRows.Count(),
            columns = job.Profiles.Where(p => p.Kind != ColumnKind.Empty).Select(p => new
            {
                name = p.Name,
                kind = p.Kind.ToString().ToLowerInvariant(),
                values = p.Kind == ColumnKind.Category ? job.Table.Vocabulary(p.Column).Take(MaxValuesPerColumn).ToArray() : new string[0],
            }).ToArray(),
            sample_rows = job.Table.DataRows.Take(SampleRows)
                .Select(r => Enumerable.Range(0, job.Table.Grid.Columns).Select(c => Shorten(job.Table.Text(r, c))).ToArray())
                .ToArray(),
        },
        history = job.History.Select(h => new { role = h.Role, text = Shorten(h.Text, 1500) }).ToArray(),
        last_plan = job.LastPlan == null ? null : Describe(job.LastPlan, job.Table),
    };

    /// <summary>A plan expressed with column NAMES, the language the AI speaks.</summary>
    private static object Describe(QueryPlan plan, Table table) => new
    {
        aggregate = plan.Aggregate.ToString().ToLowerInvariant(),
        measures = plan.Measures.Select(c => table.Names[c]).ToArray(),
        group_by = plan.GroupBy is int g ? table.Names[g] : null,
        filters = plan.Filters.Select(f => new { column = table.Names[f.Column], values = f.Values.ToArray() }).ToArray(),
        top = plan.Top,
        ascending = plan.Ascending,
    };

    private static BrainResult Parse(Dictionary<string, object> answer, Table table)
    {
        var type = Text(answer, "type");
        var intro = Text(answer, "intro");
        if (type == "command" && Text(answer, "text") is { Length: > 0 and <= 300 } command)
        {
            return new BrainResult(null, intro, null, command);
        }

        if (type != "plan" || answer.TryGetValue("plan", out var planObject) is false || planObject is not IDictionary<string, object> p)
        {
            var reply = Text(answer, "text");
            return new BrainResult(null, string.Empty, reply.Length > 0 ? reply : "I'm not sure how to answer that from this sheet.");
        }

        int? Column(object? name) =>
            name is string s && table.Names.ToList().FindIndex(n => string.Equals(n, s, StringComparison.OrdinalIgnoreCase)) is var i && i >= 0
                ? i
                : null;

        var aggregate = Text(p, "aggregate") switch
        {
            "average" => Aggregate.Average,
            "count" => Aggregate.Count,
            "max" => Aggregate.Max,
            "min" => Aggregate.Min,
            _ => Aggregate.Sum,
        };

        var measures = List(p, "measures").Select(Column).Where(c => c.HasValue).Select(c => c!.Value).ToList();

        var filters = new List<Filter>();
        foreach (var f in List(p, "filters").OfType<IDictionary<string, object>>())
        {
            var column = Column(f.TryGetValue("column", out var name) ? name : null);
            var values = List(f, "values").OfType<string>().ToList();
            if (column.HasValue && values.Count > 0)
            {
                filters.Add(new Filter(column.Value, values));
            }
        }

        Difference? difference = null;
        if (p.TryGetValue("difference", out var d) && d is IDictionary<string, object> diff)
        {
            var plus = Column(diff.TryGetValue("plus", out var a) ? a : null);
            var minus = Column(diff.TryGetValue("minus", out var b) ? b : null);
            if (plus.HasValue && minus.HasValue)
            {
                difference = new Difference(Text(diff, "name") is { Length: > 0 } n ? n : "Profit", plus.Value, minus.Value);
            }
        }

        int? top = p.TryGetValue("top", out var t) && t != null ? Convert.ToInt32(t, CultureInfo.InvariantCulture) : null;
        var ascending = p.TryGetValue("ascending", out var asc) && asc is bool ab && ab;
        var groupBy = Column(p.TryGetValue("group_by", out var gb) ? gb : null);

        var plan = new QueryPlan(aggregate, measures, groupBy, filters, top, ascending, Breakdown: groupBy == null && top != null, difference);
        return new BrainResult(plan, intro, null);
    }

    private static string Text(IDictionary<string, object> d, string key) =>
        d.TryGetValue(key, out var v) && v is string s ? s.Trim() : string.Empty;

    /// <summary>JavaScriptSerializer gives arrays as ArrayList or object[]; treat both the same.</summary>
    private static IEnumerable<object?> List(IDictionary<string, object> d, string key) =>
        d.TryGetValue(key, out var v) && v is IEnumerable items && v is not string ? items.Cast<object?>() : Enumerable.Empty<object?>();

    private static string Shorten(string text, int max = 40) => text.Length > max ? text.Substring(0, max) : text;
}
