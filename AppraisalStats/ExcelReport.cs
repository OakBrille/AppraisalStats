using ClosedXML.Excel;
using System.Globalization;

static class ExcelReport
{
    // First Ally brand
    static readonly XLColor Gold = XLColor.FromHtml("#D1AF28");      // primary
    static readonly XLColor Charcoal = XLColor.FromHtml("#393E43");  // secondary
    static readonly XLColor Slate = XLColor.FromHtml("#3F5466");     // accent
    static readonly XLColor Band = XLColor.FromHtml("#EDEFF1");
    static readonly XLColor Line = XLColor.FromHtml("#D9D9D9");
    static readonly XLColor LinkBlue = XLColor.FromHtml("#0563C1");

    const string Font = "Century Gothic";
    const int LastCol = 9; // Summary uses columns B to I

    record Section(string Sheet, string Category, string DateHeader, string Meaning);

    static readonly Section[] Sections =
    {
        new("PRs Reviewed", "PR reviewed", "PR created",
            "Pull requests raised by colleagues where a review comment was left"),
        new("PRs Approved", "PR approved", "PR created",
            "Pull requests raised by colleagues that were approved"),
        new("My PRs Approved", "My PR approved", "PR created",
            "Pull requests raised by the employee that were approved by at least one reviewer"),
        new("Dev Tasks Created", "Task created", "Task created",
            "Dev Tasks created by the employee"),
        new("Dev Tasks Assigned", "Task assigned", "Task created",
            "Dev Tasks currently assigned to the employee"),
        new("Issues Created", "Issue created", "Issue created",
            "Issues and bugs raised by the employee"),
        new("Technical Breakdowns", "Technical breakdown", "Comment date",
            "User stories with a technical breakdown comment")
    };

    static DateTime? ParseDate(string s) =>
        DateTime.TryParseExact(s, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var d) ? d : null;

    public static void Save(string path, string employee, DateTime from, DateTime toExclusive,
        string org, string keyword, List<Evidence> evidence)
    {
        using var wb = new XLWorkbook();
        wb.Style.Font.FontName = Font;
        wb.Style.Font.FontSize = 11;
        wb.Style.Font.FontColor = Charcoal;

        BuildSummary(wb, employee, from, toExclusive.AddDays(-1), org, keyword, evidence);
        foreach (var s in Sections)
            BuildDetail(wb, s, evidence.Where(e => e.Category == s.Category).ToList());
        wb.SaveAs(path);
    }

    static void BuildSummary(XLWorkbook wb, string employee, DateTime from, DateTime lastDay,
        string org, string keyword, List<Evidence> evidence)
    {
        var ws = wb.AddWorksheet("Summary");
        ws.TabColor = Gold;
        ws.ShowGridLines = false;
        ws.Column(1).Width = 3;
        ws.Column(2).Width = 32;
        for (var c = 3; c <= LastCol; c++) ws.Column(c).Width = 17;

        // Title bar
        var title = ws.Range(2, 2, 2, LastCol).Merge();
        title.Value = "Technical Contributions - Year-End Appraisal";
        title.Style.Font.Bold = true;
        title.Style.Font.FontSize = 22;
        title.Style.Font.FontColor = XLColor.White;
        title.Style.Fill.BackgroundColor = Charcoal;
        title.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        title.Style.Alignment.Indent = 1;
        ws.Row(2).Height = 54;

        // Gold accent line under the title
        ws.Range(3, 2, 3, LastCol).Style.Fill.BackgroundColor = Gold;
        ws.Row(3).Height = 4;

        // Optional logo (logo.png next to the app)
        var logoPath = Path.Combine(AppContext.BaseDirectory, "logo.png");
        if (File.Exists(logoPath))
        {
            var pic = ws.AddPicture(logoPath);
            pic.Height = 46;
            pic.MoveTo(ws.Cell(2, LastCol), 4, 4);
        }

        // Info block
        var info = new (string Label, string Value)[]
        {
            ("Employee", string.IsNullOrWhiteSpace(employee) ? "-" : employee),
            ("Organisation", org.Split('/').Last()),
            ("Period", $"{from:dd MMM yyyy} to {lastDay:dd MMM yyyy}"),
            ("Report generated", DateTime.Now.ToString("dd MMM yyyy"))
        };
        var row = 5;
        foreach (var (label, value) in info)
        {
            ws.Cell(row, 2).Value = label;
            ws.Cell(row, 2).Style.Font.Bold = true;
            ws.Cell(row, 2).Style.Font.FontColor = Slate;
            var v = ws.Range(row, 3, row, LastCol).Merge();
            v.Value = value;
            v.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
            row++;
        }

        // KPI table
        row = 10;
        ws.Cell(row, 2).Value = "Contribution";
        ws.Cell(row, 3).Value = "Count";
        ws.Range(row, 4, row, LastCol).Merge().Value = "What is counted";
        StyleHeader(ws.Range(row, 2, row, LastCol));
        ws.Cell(row, 3).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        ws.Row(row).Height = 26;
        row++;

        var kpiStart = row;
        foreach (var s in Sections)
        {
            var name = ws.Cell(row, 2);
            name.Value = s.Sheet;
            name.SetHyperlink(new XLHyperlink($"'{s.Sheet}'!A1"));
            name.Style.Font.FontColor = Slate;
            name.Style.Font.Underline = XLFontUnderlineValues.Single;
            name.Style.Font.Bold = true;

            var count = ws.Cell(row, 3);
            count.Value = evidence.Count(e => e.Category == s.Category);
            count.Style.Font.Bold = true;
            count.Style.Font.FontSize = 16;
            count.Style.Font.FontColor = Gold;
            count.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

            var meaning = ws.Range(row, 4, row, LastCol).Merge();
            meaning.Value = s.Meaning;
            meaning.Style.Alignment.WrapText = true;

            var r = ws.Range(row, 2, row, LastCol);
            r.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
            r.Style.Border.BottomBorder = XLBorderStyleValues.Thin;
            r.Style.Border.BottomBorderColor = Line;
            if ((row - kpiStart) % 2 == 1) r.Style.Fill.BackgroundColor = Band;
            ws.Row(row).Height = 34;
            row++;
        }

        // Monthly activity
        row += 1;
        SectionHeading(ws.Cell(row, 2), "Activity by month");
        row++;

        ws.Cell(row, 2).Value = "Month";
        for (var i = 0; i < Sections.Length; i++)
            ws.Cell(row, 3 + i).Value = Sections[i].Sheet;
        StyleHeader(ws.Range(row, 2, row, LastCol));
        ws.Range(row, 3, row, LastCol).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        ws.Range(row, 3, row, LastCol).Style.Alignment.WrapText = true;
        ws.Row(row).Height = 44;
        row++;

        var monthStart = row;
        var end = lastDay < DateTime.Today ? lastDay : DateTime.Today;
        for (var m = new DateTime(from.Year, from.Month, 1); m <= end; m = m.AddMonths(1))
        {
            var monthCell = ws.Cell(row, 2);
            monthCell.Value = m;
            monthCell.Style.DateFormat.Format = "mmm yyyy";
            monthCell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;

            for (var i = 0; i < Sections.Length; i++)
            {
                var cat = Sections[i].Category;
                var n = evidence.Count(e => e.Category == cat
                    && ParseDate(e.Date) is DateTime d && d.Year == m.Year && d.Month == m.Month);
                var cell = ws.Cell(row, 3 + i);
                cell.Value = n;
                cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            }
            row++;
        }
        var monthEnd = row - 1;

        if (monthEnd >= monthStart)
        {
            for (var col = 3; col <= LastCol; col++)
                ws.Range(monthStart, col, monthEnd, col).AddConditionalFormat()
                  .DataBar(Gold).LowestValue().HighestValue();

            var body = ws.Range(monthStart, 2, monthEnd, LastCol);
            body.Style.Border.BottomBorder = XLBorderStyleValues.Thin;
            body.Style.Border.BottomBorderColor = Line;
        }

        // Notes
        row += 1;
        SectionHeading(ws.Cell(row, 2), "Notes on method");
        row++;

        var notes = new[]
        {
            "Pull request counts are based on the date the pull request was created.",
            "PRs Reviewed and PRs Approved cover pull requests raised by colleagues. My PRs Approved covers pull requests raised by the employee that at least one other reviewer approved.",
            "Dev Tasks Assigned lists tasks currently assigned to the employee that were created in the period. A task can appear in both Created and Assigned.",
            "Issues Created covers work items of type Issue or Bug created by the employee.",
            $"A technical breakdown is a distinct user story where the employee posted a comment containing \"{keyword}\" during the period.",
            "Every row on the detail sheets links to the original item in Azure DevOps so any figure can be verified."
        };
        foreach (var note in notes)
        {
            var n = ws.Range(row, 2, row, LastCol).Merge();
            n.Value = "- " + note;
            n.Style.Alignment.WrapText = true;
            n.Style.Alignment.Vertical = XLAlignmentVerticalValues.Top;
            ws.Row(row).Height = 36;
            row++;
        }

        ws.PageSetup.PageOrientation = XLPageOrientation.Landscape;
        ws.PageSetup.FitToPages(1, 1);
    }

    static void BuildDetail(XLWorkbook wb, Section s, List<Evidence> rows)
    {
        var ws = wb.AddWorksheet(s.Sheet);
        ws.TabColor = Gold;

        string[] headers = { "#", "Reference", "Title", "Project", s.DateHeader, "Detail" };
        for (var i = 0; i < headers.Length; i++)
            ws.Cell(1, i + 1).Value = headers[i];
        StyleHeader(ws.Range(1, 1, 1, headers.Length));
        ws.Row(1).Height = 26;

        // Century Gothic is wider than Calibri, so columns are a little wider
        double[] widths = { 6, 16, 90, 22, 18, 44 };
        for (var i = 0; i < widths.Length; i++) ws.Column(i + 1).Width = widths[i];

        var r = 2;
        foreach (var e in rows.OrderBy(x => x.Date).ThenBy(x => x.Id))
        {
            ws.Cell(r, 1).Value = r - 1;

            var link = ws.Cell(r, 2);
            link.Value = (e.Category.Contains("PR") ? "PR " : "Item ") + e.Id;
            if (Uri.TryCreate(e.Url, UriKind.Absolute, out var uri))
                link.SetHyperlink(new XLHyperlink(uri));
            link.Style.Font.FontColor = LinkBlue;
            link.Style.Font.Underline = XLFontUnderlineValues.Single;

            ws.Cell(r, 3).Value = e.Title;
            ws.Cell(r, 4).Value = e.Project;

            var dateCell = ws.Cell(r, 5);
            if (ParseDate(e.Date) is DateTime d)
            {
                dateCell.Value = d;
                dateCell.Style.DateFormat.Format = "dd mmm yyyy";
            }
            else dateCell.Value = e.Date;

            ws.Cell(r, 6).Value = e.Detail;
            r++;
        }

        if (rows.Count > 0)
        {
            var data = ws.Range(2, 1, r - 1, headers.Length);
            data.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
            data.Style.Border.BottomBorder = XLBorderStyleValues.Thin;
            data.Style.Border.BottomBorderColor = Line;
            ws.Range(2, 3, r - 1, 3).Style.Alignment.WrapText = true;
            ws.Range(2, 6, r - 1, 6).Style.Alignment.WrapText = true;
            ws.Range(2, 1, r - 1, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Range(2, 5, r - 1, 5).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

            for (var i = 3; i < r; i += 2)
                ws.Range(i, 1, i, headers.Length).Style.Fill.BackgroundColor = Band;

            ws.Range(1, 1, r - 1, headers.Length).SetAutoFilter();
        }

        ws.SheetView.FreezeRows(1);
        ws.PageSetup.PageOrientation = XLPageOrientation.Landscape;
        ws.PageSetup.FitToPages(1, 0);
        ws.PageSetup.SetRowsToRepeatAtTop(1, 1);
    }

    static void SectionHeading(IXLCell cell, string text)
    {
        cell.Value = text;
        cell.Style.Font.Bold = true;
        cell.Style.Font.FontSize = 14;
        cell.Style.Font.FontColor = Slate;
    }

    static void StyleHeader(IXLRange range)
    {
        range.Style.Font.Bold = true;
        range.Style.Font.FontColor = XLColor.White;
        range.Style.Fill.BackgroundColor = Slate;
        range.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
    }
}