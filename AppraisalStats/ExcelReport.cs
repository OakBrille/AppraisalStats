using ClosedXML.Excel;
using System.Globalization;

static class ExcelReport
{
    static readonly XLColor Navy = XLColor.FromHtml("#1F3864");
    static readonly XLColor Band = XLColor.FromHtml("#F2F5FA");
    static readonly XLColor Line = XLColor.FromHtml("#D9D9D9");
    static readonly XLColor LinkBlue = XLColor.FromHtml("#0563C1");

    record Section(string Sheet, string Category, string DateHeader, string Meaning);

    static readonly Section[] Sections =
    {
        new("PRs Reviewed", "PR reviewed", "PR created",
            "Pull requests raised by colleagues where a review comment was left"),
        new("PRs Approved", "PR approved", "PR created",
            "Pull requests raised by colleagues that were approved"),
        new("Dev Tasks", "Task created", "Task created",
            "Dev Tasks created"),
        new("Technical Breakdowns", "Technical breakdown", "Comment date",
            "User stories with a technical breakdown comment")
    };

    static DateTime? ParseDate(string s) =>
        DateTime.TryParseExact(s, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var d) ? d : null;

    public static void Save(string path, string employee, DateTime from, DateTime toExclusive,
        string org, string keyword, List<Evidence> evidence)
    {
        using var wb = new XLWorkbook();
        BuildSummary(wb, employee, from, toExclusive.AddDays(-1), org, keyword, evidence);
        foreach (var s in Sections)
            BuildDetail(wb, s, evidence.Where(e => e.Category == s.Category).ToList());
        wb.SaveAs(path);
    }

    static void BuildSummary(XLWorkbook wb, string employee, DateTime from, DateTime lastDay,
        string org, string keyword, List<Evidence> evidence)
    {
        var ws = wb.AddWorksheet("Summary");
        ws.TabColor = Navy;
        ws.ShowGridLines = false;
        ws.Column(1).Width = 3;
        ws.Column(2).Width = 28;
        foreach (var c in new[] { 3, 4, 5, 6 }) ws.Column(c).Width = 16;

        // Title
        var title = ws.Range("B2:F2").Merge();
        title.Value = "Technical Contributions - Year-End Appraisal";
        title.Style.Font.Bold = true;
        title.Style.Font.FontSize = 18;
        title.Style.Font.FontColor = XLColor.White;
        title.Style.Fill.BackgroundColor = Navy;
        title.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        ws.Row(2).Height = 36;

        // Info block
        var info = new (string Label, string Value)[]
        {
            ("Employee", string.IsNullOrWhiteSpace(employee) ? "-" : employee),
            ("Organisation", org.Split('/').Last()),
            ("Period", $"{from:dd MMM yyyy} to {lastDay:dd MMM yyyy}"),
            ("Report generated", DateTime.Now.ToString("dd MMM yyyy"))
        };
        var row = 4;
        foreach (var (label, value) in info)
        {
            ws.Cell(row, 2).Value = label;
            ws.Cell(row, 2).Style.Font.Bold = true;
            ws.Cell(row, 2).Style.Font.FontColor = XLColor.FromHtml("#595959");
            var v = ws.Range(row, 3, row, 6).Merge();
            v.Value = value;
            row++;
        }

        // KPI table
        row = 9;
        ws.Cell(row, 2).Value = "Contribution";
        ws.Cell(row, 3).Value = "Count";
        ws.Range(row, 4, row, 6).Merge().Value = "What is counted";
        StyleHeader(ws.Range(row, 2, row, 6));
        ws.Cell(row, 3).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        row++;

        var kpiStart = row;
        foreach (var s in Sections)
        {
            var name = ws.Cell(row, 2);
            name.Value = s.Sheet;
            name.SetHyperlink(new XLHyperlink($"'{s.Sheet}'!A1"));
            name.Style.Font.FontColor = LinkBlue;
            name.Style.Font.Underline = XLFontUnderlineValues.Single;
            name.Style.Font.Bold = true;

            var count = ws.Cell(row, 3);
            count.Value = evidence.Count(e => e.Category == s.Category);
            count.Style.Font.Bold = true;
            count.Style.Font.FontSize = 16;
            count.Style.Font.FontColor = Navy;
            count.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

            var meaning = ws.Range(row, 4, row, 6).Merge();
            meaning.Value = s.Meaning;
            meaning.Style.Alignment.WrapText = true;

            var r = ws.Range(row, 2, row, 6);
            r.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
            r.Style.Border.BottomBorder = XLBorderStyleValues.Thin;
            r.Style.Border.BottomBorderColor = Line;
            if ((row - kpiStart) % 2 == 1) r.Style.Fill.BackgroundColor = Band;
            ws.Row(row).Height = 32;
            row++;
        }

        // Monthly activity
        row += 1;
        ws.Cell(row, 2).Value = "Activity by month";
        ws.Cell(row, 2).Style.Font.Bold = true;
        ws.Cell(row, 2).Style.Font.FontSize = 13;
        ws.Cell(row, 2).Style.Font.FontColor = Navy;
        row++;

        ws.Cell(row, 2).Value = "Month";
        for (var i = 0; i < Sections.Length; i++)
            ws.Cell(row, 3 + i).Value = Sections[i].Sheet;
        StyleHeader(ws.Range(row, 2, row, 6));
        ws.Range(row, 3, row, 6).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        ws.Range(row, 3, row, 6).Style.Alignment.WrapText = true;
        ws.Row(row).Height = 32;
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
            for (var col = 3; col <= 6; col++)
                ws.Range(monthStart, col, monthEnd, col).AddConditionalFormat()
                  .DataBar(XLColor.FromHtml("#9DC3E6")).LowestValue().HighestValue();

            var body = ws.Range(monthStart, 2, monthEnd, 6);
            body.Style.Border.BottomBorder = XLBorderStyleValues.Thin;
            body.Style.Border.BottomBorderColor = Line;
        }

        // Notes
        row += 1;
        ws.Cell(row, 2).Value = "Notes on method";
        ws.Cell(row, 2).Style.Font.Bold = true;
        ws.Cell(row, 2).Style.Font.FontSize = 13;
        ws.Cell(row, 2).Style.Font.FontColor = Navy;
        row++;

        var notes = new[]
        {
            "Pull request counts are based on the date the pull request was created. Pull requests raised by the employee are excluded.",
            $"A technical breakdown is a distinct user story where the employee posted a comment containing \"{keyword}\" during the period.",
            "Every row on the detail sheets links to the original item in Azure DevOps so any figure can be verified."
        };
        foreach (var note in notes)
        {
            var n = ws.Range(row, 2, row, 6).Merge();
            n.Value = "- " + note;
            n.Style.Alignment.WrapText = true;
            n.Style.Alignment.Vertical = XLAlignmentVerticalValues.Top;
            n.Style.Font.FontColor = XLColor.FromHtml("#595959");
            ws.Row(row).Height = 32;
            row++;
        }

        ws.PageSetup.PageOrientation = XLPageOrientation.Landscape;
        ws.PageSetup.FitToPages(1, 1);
    }

    static void BuildDetail(XLWorkbook wb, Section s, List<Evidence> rows)
    {
        var ws = wb.AddWorksheet(s.Sheet);
        ws.TabColor = Navy;

        string[] headers = { "#", "Reference", "Title", "Project", s.DateHeader, "Detail" };
        for (var i = 0; i < headers.Length; i++)
            ws.Cell(1, i + 1).Value = headers[i];
        StyleHeader(ws.Range(1, 1, 1, headers.Length));
        ws.Row(1).Height = 24;

        double[] widths = { 6, 14, 80, 18, 14, 36 };
        for (var i = 0; i < widths.Length; i++) ws.Column(i + 1).Width = widths[i];

        var r = 2;
        foreach (var e in rows.OrderBy(x => x.Date).ThenBy(x => x.Id))
        {
            ws.Cell(r, 1).Value = r - 1;

            var link = ws.Cell(r, 2);
            link.Value = (e.Category.StartsWith("PR") ? "PR " : "Item ") + e.Id;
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
            ws.Range(2, 1, r - 1, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Range(2, 5, r - 1, 5).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

            for (var i = 2; i < r; i += 2)
                ws.Range(i, 1, i, headers.Length).Style.Fill.BackgroundColor = Band;

            ws.Range(1, 1, r - 1, headers.Length).SetAutoFilter();
        }

        ws.SheetView.FreezeRows(1);
        ws.PageSetup.PageOrientation = XLPageOrientation.Landscape;
        ws.PageSetup.FitToPages(1, 0);
        ws.PageSetup.SetRowsToRepeatAtTop(1, 1);
    }

    static void StyleHeader(IXLRange range)
    {
        range.Style.Font.Bold = true;
        range.Style.Font.FontColor = XLColor.White;
        range.Style.Fill.BackgroundColor = Navy;
        range.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
    }
}