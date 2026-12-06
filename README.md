# AppraisalStats

A small .NET console app that counts your Azure DevOps contributions for a performance appraisal:

- Pull requests reviewed (you left at least one comment on someone else's PR)
- Pull requests approved (vote of Approved or Approved with suggestions)
- Work items you created (for example Dev Tasks)
- Technical breakdowns (user stories where you posted a comment containing a keyword)

Azure DevOps has no built-in report for these, so this uses the REST API.

## Requirements
- .NET 8 SDK
- An Azure DevOps Personal Access Token (PAT) with read access to **Code** and **Work Items**

## Setup

### 1. Your PAT and organization (user secrets)
These stay on your machine and are never committed.

In Visual Studio, right-click the project, choose **Manage User Secrets**, and add:

```json
{
  "AzureDevOps:Org": "https://dev.azure.com/YOUR_ORG",
  "AzureDevOps:Pat": "YOUR_PAT"
}
```

Command line alternative:

```
dotnet user-secrets set "AzureDevOps:Org" "https://dev.azure.com/YOUR_ORG"
dotnet user-secrets set "AzureDevOps:Pat" "YOUR_PAT"
```

### 2. Your WIQL queries (appsettings.json)
Open `appsettings.json` and adjust the `Wiql` section to match your process template:

- Change `'Dev Task'` to the work item type you use.
- Change `'User Story','Product Backlog Item'` to your story types.

Placeholders filled in by the app: `{project}`, `{from}`, `{to}`, `{keyword}`.

### 3. Optional settings (appsettings.json)
- `StartDate` and `EndDate`: the appraisal window (`yyyy-MM-dd`)
- `BreakdownKeyword`: the text your breakdown comments contain, such as `Technical Breakdown`

### 4. Excel evidence export (appsettings.json)
After each run the app writes `AppraisalEvidence-<timestamp>.xlsx` with one row per counted item:
Category, Project, Id, Title, Url, Date, Detail.

`Output:Folder` sets where it is saved. Leave it empty to use your Documents folder.
The Excel file contains your work item and PR titles, so don't commit it to a public repo.

## Run
Press **F5** in Visual Studio, or run `dotnet run`. The app scans every project in the organization and prints the four counts.

## Notes and limitations
- PR counts use the PR's creation date, not the date you commented or approved.
- Votes reflect their current state, so a vote you later reset is not counted.
- Always spot-check against a manual Boards query before submitting numbers.
- Revoke your PAT when you're done.

## License
MIT