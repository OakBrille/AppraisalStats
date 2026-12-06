using Microsoft.Extensions.Configuration;
using System.Globalization;
using System.Net.Http.Headers;
using System.Reflection;
using System.Text;
using System.Text.Json;

var config = new ConfigurationBuilder()
    .SetBasePath(AppContext.BaseDirectory)
    .AddJsonFile("appsettings.json", optional: false)
    .AddUserSecrets(Assembly.GetExecutingAssembly())
    .AddEnvironmentVariables()
    .Build();

string Require(string key) =>
    config[key] ?? throw new InvalidOperationException(
        $"Missing setting '{key}'. Set it in user secrets or appsettings.json (see README).");

var org = Require("AzureDevOps:Org").TrimEnd('/');
var pat = Require("AzureDevOps:Pat");
var keyword = Require("AzureDevOps:BreakdownKeyword");
var tasksTemplate = Require("Wiql:Tasks");
var storiesTemplate = Require("Wiql:BreakdownStories");

var outputFolder = config["Output:Folder"];
if (string.IsNullOrWhiteSpace(outputFolder))
    outputFolder = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);

DateTime ParseUtc(string s) =>
    DateTime.SpecifyKind(DateTime.ParseExact(s, "yyyy-MM-dd", CultureInfo.InvariantCulture), DateTimeKind.Utc);

var from = ParseUtc(Require("AzureDevOps:StartDate"));
var to = ParseUtc(Require("AzureDevOps:EndDate"));
string fromS = from.ToString("yyyy-MM-dd"), toS = to.ToString("yyyy-MM-dd");

using var http = new HttpClient();
http.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue(
    "Basic", Convert.ToBase64String(Encoding.ASCII.GetBytes($":{pat}")));

async Task<JsonElement> GetJson(string url)
{
    var resp = await http.GetAsync(url);
    resp.EnsureSuccessStatusCode();
    using var doc = JsonDocument.Parse(await resp.Content.ReadAsStringAsync());
    return doc.RootElement.Clone();
}

async Task<JsonElement> PostJson(string url, object body)
{
    var content = new StringContent(JsonSerializer.Serialize(body), Encoding.UTF8, "application/json");
    var resp = await http.PostAsync(url, content);
    resp.EnsureSuccessStatusCode();
    using var doc = JsonDocument.Parse(await resp.Content.ReadAsStringAsync());
    return doc.RootElement.Clone();
}

// Fetches title and created date for work item ids (API allows 200 per call)
async Task<Dictionary<int, (string Title, string Created)>> GetWorkItemInfo(string encodedProject, IEnumerable<int> ids)
{
    var result = new Dictionary<int, (string Title, string Created)>();
    foreach (var chunk in ids.Chunk(200))
    {
        var json = await PostJson(
            $"{org}/{encodedProject}/_apis/wit/workitemsbatch?api-version=7.1",
            new { ids = chunk, fields = new[] { "System.Title", "System.CreatedDate" } });

        foreach (var wi in json.GetProperty("value").EnumerateArray())
        {
            var f = wi.GetProperty("fields");
            var title = f.TryGetProperty("System.Title", out var t) ? t.GetString() ?? "" : "";
            var created = f.TryGetProperty("System.CreatedDate", out var c)
                ? c.GetDateTime().ToUniversalTime().ToString("yyyy-MM-dd") : "";
            result[wi.GetProperty("id").GetInt32()] = (title, created);
        }
    }
    return result;
}

string Csv(string? value)
{
    value ??= "";
    // Stop Excel from treating text as a formula
    if (value.Length > 0 && "=+-@".Contains(value[0])) value = "'" + value;
    return value.IndexOfAny(new[] { ',', '"', '\n', '\r' }) >= 0
        ? $"\"{value.Replace("\"", "\"\"")}\""
        : value;
}

var me = (await GetJson($"{org}/_apis/connectionData"))
    .GetProperty("authenticatedUser").GetProperty("id").GetString()!;

var projects = (await GetJson($"{org}/_apis/projects?$top=500&api-version=7.1"))
    .GetProperty("value").EnumerateArray()
    .Select(p => p.GetProperty("name").GetString()!).ToList();

int reviewed = 0, approved = 0, tasks = 0, breakdowns = 0;
var evidence = new List<Evidence>();

foreach (var project in projects)
{
    var p = Uri.EscapeDataString(project);
    var projectName = project.Replace("'", "''");
    Console.WriteLine($"Scanning {project}...");

    string Fill(string template) => template
        .Replace("{project}", projectName)
        .Replace("{from}", fromS)
        .Replace("{to}", toS)
        .Replace("{keyword}", keyword.Replace("'", "''"));

    // ---- Pull requests (paged) ----
    int skip = 0;
    while (true)
    {
        var url = $"{org}/{p}/_apis/git/pullrequests?searchCriteria.status=all" +
                  $"&searchCriteria.queryTimeRangeType=created" +
                  $"&searchCriteria.minTime={fromS}&searchCriteria.maxTime={toS}" +
                  $"&$top=100&$skip={skip}&api-version=7.1";
        var prs = (await GetJson(url)).GetProperty("value").EnumerateArray().ToList();
        if (prs.Count == 0) break;

        foreach (var pr in prs)
        {
            var prId = pr.GetProperty("pullRequestId").GetInt32();
            var repo = pr.GetProperty("repository");
            var repoId = repo.GetProperty("id").GetString();
            var repoName = repo.GetProperty("name").GetString() ?? "";
            var createdByMe = pr.GetProperty("createdBy").GetProperty("id").GetString() == me;

            if (createdByMe) continue;

            var title = pr.TryGetProperty("title", out var tt) ? tt.GetString() ?? "" : "";
            var prDate = pr.GetProperty("creationDate").GetDateTime().ToUniversalTime().ToString("yyyy-MM-dd");
            var prUrl = $"{org}/{p}/_git/{Uri.EscapeDataString(repoName)}/pullrequest/{prId}";

            if (pr.TryGetProperty("reviewers", out var reviewers))
            {
                foreach (var r in reviewers.EnumerateArray())
                {
                    if (r.GetProperty("id").GetString() != me) continue;
                    var vote = r.GetProperty("vote").GetInt32();
                    if (vote >= 5)
                    {
                        approved++;
                        evidence.Add(new Evidence("PR approved", project, prId, title, prUrl, prDate,
                            vote == 10 ? "Approved" : "Approved with suggestions"));
                    }
                }
            }

            var threads = (await GetJson(
                $"{org}/{p}/_apis/git/repositories/{repoId}/pullRequests/{prId}/threads?api-version=7.1"))
                .GetProperty("value").EnumerateArray();

            bool commented = threads.Any(t =>
                t.TryGetProperty("comments", out var cs) &&
                cs.EnumerateArray().Any(c =>
                    c.TryGetProperty("author", out var a) &&
                    a.GetProperty("id").GetString() == me &&
                    c.GetProperty("commentType").GetString() == "text" &&
                    !(c.TryGetProperty("isDeleted", out var d) && d.GetBoolean())));
            if (commented)
            {
                reviewed++;
                evidence.Add(new Evidence("PR reviewed", project, prId, title, prUrl, prDate, "Left comment(s)"));
            }
        }
        skip += 100;
    }

    // ---- Tasks created (query comes from appsettings.json) ----
    var taskIds = (await PostJson($"{org}/{p}/_apis/wit/wiql?api-version=7.1", new { query = Fill(tasksTemplate) }))
        .GetProperty("workItems").EnumerateArray().Select(w => w.GetProperty("id").GetInt32()).ToList();
    tasks += taskIds.Count;

    if (taskIds.Count > 0)
    {
        var info = await GetWorkItemInfo(p, taskIds);
        foreach (var id in taskIds)
        {
            var (title, created) = info.TryGetValue(id, out var i) ? i : ("", "");
            evidence.Add(new Evidence("Task created", project, id, title,
                $"{org}/{p}/_workitems/edit/{id}", created, "Dev Task"));
        }
    }

    // ---- Technical breakdown comments on stories (query comes from appsettings.json) ----
    var storyIds = (await PostJson($"{org}/{p}/_apis/wit/wiql?api-version=7.1", new { query = Fill(storiesTemplate) }))
        .GetProperty("workItems").EnumerateArray().Select(w => w.GetProperty("id").GetInt32()).ToList();

    var foundStories = new Dictionary<int, string>(); // story id -> date of your first matching comment
    foreach (var id in storyIds)
    {
        var comments = (await GetJson($"{org}/{p}/_apis/wit/workItems/{id}/comments?api-version=7.1-preview.4"))
            .GetProperty("comments").EnumerateArray();
        foreach (var c in comments)
        {
            var date = c.GetProperty("createdDate").GetDateTime();
            if (c.GetProperty("createdBy").GetProperty("id").GetString() == me &&
                date >= from && date < to &&
                c.GetProperty("text").GetString()!.Contains(keyword, StringComparison.OrdinalIgnoreCase))
            {
                foundStories[id] = date.ToUniversalTime().ToString("yyyy-MM-dd");
                break;
            }
        }
    }
    breakdowns += foundStories.Count;

    if (foundStories.Count > 0)
    {
        var info = await GetWorkItemInfo(p, foundStories.Keys);
        foreach (var (id, commentDate) in foundStories)
        {
            var title = info.TryGetValue(id, out var i) ? i.Title : "";
            evidence.Add(new Evidence("Technical breakdown", project, id, title,
                $"{org}/{p}/_workitems/edit/{id}", commentDate, $"Comment containing '{keyword}'"));
        }
    }
}

// ---- CSV export ----
Directory.CreateDirectory(outputFolder);
var csvPath = Path.Combine(outputFolder, $"AppraisalEvidence-{DateTime.Now:yyyyMMdd-HHmmss}.csv");

var lines = new List<string> { "Category,Project,Id,Title,Url,Date,Detail" };
lines.AddRange(evidence
    .OrderBy(e => e.Category).ThenBy(e => e.Date)
    .Select(e => string.Join(",", Csv(e.Category), Csv(e.Project), e.Id, Csv(e.Title), Csv(e.Url), Csv(e.Date), Csv(e.Detail))));
File.WriteAllLines(csvPath, lines, new UTF8Encoding(true)); // BOM so Excel reads UTF-8 correctly

Console.WriteLine();
Console.WriteLine($"PRs reviewed (commented): {reviewed}");
Console.WriteLine($"PRs approved:             {approved}");
Console.WriteLine($"Tasks created:            {tasks}");
Console.WriteLine($"Technical breakdowns:     {breakdowns}");
Console.WriteLine();
Console.WriteLine($"Evidence saved to: {csvPath}");

record Evidence(string Category, string Project, int Id, string Title, string Url, string Date, string Detail);