using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using ClosedXML.Excel;
using SCTCCD.Models;

namespace SCTCCD.Services;

public static partial class SubjectCatalogService
{
    [GeneratedRegex(@"^(?:(?:(?:hoc\s*)?ky|hk|k)\s*\d+[\s._\-:]*|\[\s*k\d+\s*\][\s._\-:]*|\d{1,2}[\s._\-]+(?=[a-zA-ZÀ-ỹ])|(?:bang\s*diem|danh\s*sach\s*diem)\s*(?:mon|mh|md)?\s*[:\-_]*)", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex PrefixNoiseRegex();

    [GeneratedRegex(@"\s+")]
    private static partial Regex MultiSpaceRegex();

    public static string CleanSubjectLabel(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw)) return string.Empty;
        var s = Path.GetFileNameWithoutExtension(raw.Trim());
        // Nếu người dùng truyền tên môn thuần (không có đuôi file) thì tránh cắt nhầm dấu chấm trong chữ viết tắt nếu không phải .xlsx/.xls/.csv
        if (!raw.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase) &&
            !raw.EndsWith(".xls", StringComparison.OrdinalIgnoreCase) &&
            !raw.EndsWith(".csv", StringComparison.OrdinalIgnoreCase))
        {
            s = raw.Trim();
        }

        s = s.Replace('_', ' ').Trim();
        // Lặp tối đa 2 lần để bóc các tiền tố ghép (ví dụ "01_K1 KỸ NĂNG...")
        for (int pass = 0; pass < 2; pass++)
        {
            var folded = FoldAscii(s);
            var m = PrefixNoiseRegex().Match(folded);
            if (m.Success && m.Length > 0 && m.Length < s.Length)
            {
                s = s[m.Length..].TrimStart(' ', '-', '_', '.', ':');
            }
            else
            {
                break;
            }
        }

        return MultiSpaceRegex().Replace(s, " ").Trim();
    }

    public static string FoldAscii(string? text)
    {
        if (string.IsNullOrWhiteSpace(text)) return string.Empty;
        var decomposed = text.Normalize(NormalizationForm.FormD);
        var sb = new StringBuilder(decomposed.Length);
        foreach (var ch in decomposed)
        {
            var cat = CharUnicodeInfo.GetUnicodeCategory(ch);
            if (cat == UnicodeCategory.NonSpacingMark) continue;
            sb.Append(ch switch
            {
                'đ' => 'd',
                'Đ' => 'D',
                _ => ch
            });
        }
        return MultiSpaceRegex().Replace(sb.ToString().Normalize(NormalizationForm.FormC), " ").Trim().ToLowerInvariant();
    }

    public static SubjectCatalogItem? MatchFromCatalog(
        IReadOnlyList<SubjectCatalogItem> catalog,
        string? rawNameOrFilename,
        string? rawCode = null)
    {
        if (catalog.Count == 0) return null;

        var code = rawCode?.Trim();
        if (!string.IsNullOrWhiteSpace(code))
        {
            var byCode = catalog.FirstOrDefault(c =>
                !string.IsNullOrWhiteSpace(c.SubjectCode) &&
                c.SubjectCode.Trim().Equals(code, StringComparison.OrdinalIgnoreCase));
            if (byCode is not null) return byCode;
        }

        if (string.IsNullOrWhiteSpace(rawNameOrFilename)) return null;

        var rawTrimmed = rawNameOrFilename.Trim();
        var cleaned = CleanSubjectLabel(rawTrimmed);

        // Nếu tên file chỉ chứa Mã môn (ví dụ "NLN-ATSH.xlsx")
        var byFileAsCode = catalog.FirstOrDefault(c =>
            !string.IsNullOrWhiteSpace(c.SubjectCode) &&
            (c.SubjectCode.Trim().Equals(rawTrimmed, StringComparison.OrdinalIgnoreCase) ||
             c.SubjectCode.Trim().Equals(cleaned, StringComparison.OrdinalIgnoreCase)));
        if (byFileAsCode is not null) return byFileAsCode;

        // 1. Khớp chính xác có dấu (sau khi bóc tiền tố K1/HK1...)
        var exactClean = catalog.FirstOrDefault(c =>
            c.Name.Trim().Equals(cleaned, StringComparison.OrdinalIgnoreCase) ||
            c.Name.Trim().Equals(rawTrimmed, StringComparison.OrdinalIgnoreCase));
        if (exactClean is not null) return exactClean;

        var foldedCleaned = FoldAscii(cleaned);
        if (string.IsNullOrWhiteSpace(foldedCleaned)) return null;

        // 2. Khớp chính xác không phân biệt dấu tiếng Việt
        var exactAscii = catalog.FirstOrDefault(c => FoldAscii(c.Name) == foldedCleaned);
        if (exactAscii is not null) return exactAscii;

        // 3. Khớp tiền tố / chứa chuỗi (hỗ trợ tên file bị Windows/trình duyệt cắt ngắn như "K1 KỸ NĂNG GIAO TIẾP TRONG DU")
        if (foldedCleaned.Length >= 6)
        {
            var prefixMatches = catalog
                .Select(c => (Item: c, FoldedName: FoldAscii(c.Name)))
                .Where(x => !string.IsNullOrWhiteSpace(x.FoldedName) &&
                            (x.FoldedName.StartsWith(foldedCleaned, StringComparison.Ordinal) ||
                             foldedCleaned.StartsWith(x.FoldedName, StringComparison.Ordinal)))
                .OrderBy(x => Math.Abs(x.FoldedName.Length - foldedCleaned.Length))
                .ToList();
            if (prefixMatches.Count > 0)
                return prefixMatches[0].Item;

            var containsMatches = catalog
                .Select(c => (Item: c, FoldedName: FoldAscii(c.Name)))
                .Where(x => !string.IsNullOrWhiteSpace(x.FoldedName) &&
                            x.FoldedName.Length >= 6 &&
                            (x.FoldedName.Contains(foldedCleaned, StringComparison.Ordinal) ||
                             foldedCleaned.Contains(x.FoldedName, StringComparison.Ordinal)))
                .OrderBy(x => Math.Abs(x.FoldedName.Length - foldedCleaned.Length))
                .ToList();
            if (containsMatches.Count > 0)
                return containsMatches[0].Item;
        }

        return null;
    }

    public static (int Added, int Updated) ImportCatalogFromExcel(CohortWorkspace workspace, string filePath)
    {
        var sheets = ExcelImportService.ReadAllSheetsAsGrid(filePath);
        int added = 0;
        int updated = 0;

        foreach (var (_, rows) in sheets)
        {
            if (rows.Count < 2) continue;

            int headerIdx = -1;
            int maxScan = Math.Min(15, rows.Count - 1);
            for (int r = 0; r <= maxScan; r++)
            {
                bool hasName = rows[r].Any(c =>
                    FoldAscii(c) is "ten mon" or "ten mon hoc" or "ten mh" or "mon hoc" or "ten mh/md" or "ten hoc phan");
                bool hasCodeOrCred = rows[r].Any(c =>
                    FoldAscii(c) is "ma mon" or "ma mh" or "ma mon hoc" or "dvht" or "tin chi" or "so tc" or "tc" or "so tin chi");
                if (hasName && hasCodeOrCred)
                {
                    headerIdx = r;
                    break;
                }
            }
            if (headerIdx < 0) continue;

            int codeCol = FindCol(rows[headerIdx], "ma mon", "ma mh", "ma mon hoc", "subjectcode", "code");
            int nameCol = FindCol(rows[headerIdx], "ten mon", "ten mon hoc", "ten mh", "mon hoc", "ten mh/md", "ten hoc phan", "name");
            int creditCol = FindCol(rows[headerIdx], "dvht", "tin chi", "so tc", "tc", "so tin chi", "so dvht", "credits");
            int excludeCol = FindCol(rows[headerIdx], "khong tinh tk", "khong tinh diem", "khong tinh", "exclude");
            int noteCol = FindCol(rows[headerIdx], "ghi chu", "note");

            if (nameCol < 0) continue;

            for (int r = headerIdx + 1; r < rows.Count; r++)
            {
                var row = rows[r];
                string rawName = nameCol < row.Count ? row[nameCol].Trim() : string.Empty;
                if (string.IsNullOrWhiteSpace(rawName)) continue;

                string rawCode = codeCol >= 0 && codeCol < row.Count ? row[codeCol].Trim() : string.Empty;
                double credits = 3;
                if (creditCol >= 0 && creditCol < row.Count)
                {
                    var credStr = row[creditCol].Trim().Replace(',', '.');
                    if (double.TryParse(credStr, NumberStyles.Any, CultureInfo.InvariantCulture, out var parsedCr) && parsedCr > 0)
                        credits = parsedCr;
                }

                bool exclude = false;
                if (excludeCol >= 0 && excludeCol < row.Count)
                {
                    var exStr = FoldAscii(row[excludeCol]);
                    exclude = exStr is "1" or "x" or "true" or "co" or "yes" or "checked";
                }

                string note = noteCol >= 0 && noteCol < row.Count ? row[noteCol].Trim() : string.Empty;

                var existing = workspace.SubjectCatalog.FirstOrDefault(x =>
                    (!string.IsNullOrWhiteSpace(rawCode) && x.SubjectCode.Trim().Equals(rawCode, StringComparison.OrdinalIgnoreCase)) ||
                    (string.IsNullOrWhiteSpace(rawCode) && FoldAscii(x.Name) == FoldAscii(rawName)));

                if (existing is not null)
                {
                    existing.Name = rawName;
                    if (!string.IsNullOrWhiteSpace(rawCode)) existing.SubjectCode = rawCode;
                    existing.Credits = credits;
                    if (excludeCol >= 0) existing.ExcludeFromSummary = exclude;
                    if (!string.IsNullOrWhiteSpace(note)) existing.Note = note;
                    updated++;
                }
                else
                {
                    workspace.SubjectCatalog.Add(new SubjectCatalogItem
                    {
                        SubjectCode = rawCode,
                        Name = rawName,
                        Credits = credits,
                        ExcludeFromSummary = exclude,
                        Note = note
                    });
                    added++;
                }
            }
        }

        return (added, updated);
    }

    public static void ExportCatalogToExcel(IReadOnlyList<SubjectCatalogItem> catalog, string outputPath)
    {
        using var wb = new XLWorkbook();
        var ws = wb.Worksheets.Add("DanhMucMonHoc");

        ws.Cell(1, 1).Value = "DANH MỤC MÔN HỌC CHUẨN (MÃ MÔN - TÊN MÔN - ĐVHT/TÍN CHỈ)";
        ws.Range(1, 1, 1, 6).Merge();
        ws.Cell(1, 1).Style.Font.Bold = true;
        ws.Cell(1, 1).Style.Font.FontSize = 13;
        ws.Cell(1, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        string[] headers = ["TT", "Mã môn", "Tên môn", "ĐVHT", "Không tính TK", "Ghi chú"];
        for (int c = 0; c < headers.Length; c++)
        {
            var cell = ws.Cell(3, c + 1);
            cell.Value = headers[c];
            cell.Style.Font.Bold = true;
            cell.Style.Fill.BackgroundColor = XLColor.FromHtml("#EEF4FF");
            cell.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
            cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        }

        int r = 4;
        for (int i = 0; i < catalog.Count; i++)
        {
            var item = catalog[i];
            ws.Cell(r, 1).Value = i + 1;
            ws.Cell(r, 2).Value = item.SubjectCode;
            ws.Cell(r, 3).Value = item.Name;
            ws.Cell(r, 4).Value = item.Credits;
            ws.Cell(r, 5).Value = item.ExcludeFromSummary ? "X" : string.Empty;
            ws.Cell(r, 6).Value = item.Note;
            ws.Range(r, 1, r, 6).Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
            ws.Range(r, 1, r, 6).Style.Border.InsideBorder = XLBorderStyleValues.Thin;
            r++;
        }

        ws.Columns().AdjustToContents(3, 45);
        ws.PageSetup.PaperSize = XLPaperSize.A4Paper;
        ws.PageSetup.PageOrientation = XLPageOrientation.Portrait;
        ws.PageSetup.FitToPages(1, 0);
        ws.PageSetup.CenterHorizontally = true;
        wb.SaveAs(outputPath);
    }

    public static int ApplyCatalogToClassSubjects(SchoolClass schoolClass, IReadOnlyList<SubjectCatalogItem> catalog)
    {
        int matchedCount = 0;
        foreach (var sub in schoolClass.Subjects)
        {
            var hit = MatchFromCatalog(catalog, sub.Name, sub.SubjectCode);
            if (hit is null) continue;

            if (!string.IsNullOrWhiteSpace(hit.SubjectCode))
                sub.SubjectCode = hit.SubjectCode;
            sub.Name = hit.Name;
            if (hit.Credits > 0)
                sub.Credits = hit.Credits;
            if (hit.ExcludeFromSummary)
                sub.ExcludeFromSummary = true;
            matchedCount++;
        }
        return matchedCount;
    }

    private static int FindCol(List<string> headers, params string[] candidates)
    {
        for (int c = 0; c < headers.Count; c++)
        {
            var folded = FoldAscii(headers[c]);
            if (candidates.Any(k => folded == k || folded.Contains(k, StringComparison.Ordinal)))
                return c;
        }
        return -1;
    }
}
