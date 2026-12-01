using HPHT.Data;
using HPHT.Models;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.Mvc.Rendering;
using Microsoft.EntityFrameworkCore;
using OfficeOpenXml;
using OfficeOpenXml.Style;
using System.Drawing;

namespace HPHT.Controllers
{
    [Authorize(Roles = "Admin,User")]
    public class ReportsController : Controller
    {
        private readonly ApplicationDbContext _context;

        public ReportsController(ApplicationDbContext context)
        {
            _context = context;
        }

        // ============================================================
        // REPORT DASHBOARD
        // ============================================================
        [HttpGet]
        public async Task<IActionResult> Index()
        {
            await LoadClients();
            return View();
        }

        // ============================================================
        // 1. ISSUED STONES
        // Date filter is IssueDate
        // ============================================================
        [HttpGet]
        public async Task<IActionResult> IssuedReport(
            int? ccode,
            DateTime? fromDate,
            DateTime? toDate)
        {
            if (!ValidDates(fromDate, toDate))
            {
                await LoadClients();
                ModelState.AddModelError("", "From Date cannot be greater than To Date.");
                return View("IssuedReport", new List<Issues>());
            }

            var data = await GetIssuedQuery(ccode, fromDate, toDate)
                .OrderBy(x => x.IssueDate)
                .ThenBy(x => x.ClientCode)
                .ThenBy(x => x.ClientId)
                .ThenBy(x => x.KAID)
                .ThenBy(x => x.Id)
                .ToListAsync();

            await LoadClients();
            SetCommonViewBag(ccode, fromDate, toDate);

            return View("IssuedReport", data);
        }

        [HttpGet]
        public async Task<IActionResult> ExportIssuedReport(
            int? ccode,
            DateTime? fromDate,
            DateTime? toDate)
        {
            if (!ValidDates(fromDate, toDate))
                return BadRequest("From Date cannot be greater than To Date.");

            var data = await GetIssuedQuery(ccode, fromDate, toDate)
                .OrderBy(x => x.IssueDate)
                .ThenBy(x => x.ClientCode)
                .ThenBy(x => x.ClientId)
                .ThenBy(x => x.KAID)
                .ThenBy(x => x.Id)
                .ToListAsync();

            using var package = CreatePackage();
            WriteIssueSummary(package.Workbook.Worksheets.Add("Summary"), data, fromDate, toDate, ccode);
            WriteIssueSheet(package.Workbook.Worksheets.Add("All Clients"), data,
                "DATE-WISE ISSUED STONES - ALL CLIENTS", fromDate, toDate);

            AddClientIssueSheets(package, data, fromDate, toDate);

            return ExcelFile(package, "Issued_Stones_Report", fromDate, toDate);
        }

        // ============================================================
        // 2. RETURNED STONES
        // Date filter is RETURNDATE
        // ============================================================
        [HttpGet]
        public async Task<IActionResult> ReturnReport(
            int? ccode,
            DateTime? fromDate,
            DateTime? toDate)
        {
            if (!ValidDates(fromDate, toDate))
            {
                await LoadClients();
                ModelState.AddModelError("", "From Date cannot be greater than To Date.");
                return View("ReturnReport", new List<Issues>());
            }

            var data = await GetReturnedQuery(ccode, fromDate, toDate)
                .OrderBy(x => x.RETURNDATE)
                .ThenBy(x => x.ClientCode)
                .ThenBy(x => x.ClientId)
                .ThenBy(x => x.KAID)
                .ThenBy(x => x.Id)
                .ToListAsync();

            await LoadClients();
            SetCommonViewBag(ccode, fromDate, toDate);

            return View("ReturnReport", data);
        }

        [HttpGet]
        public async Task<IActionResult> ExportReturnReport(
            int? ccode,
            DateTime? fromDate,
            DateTime? toDate)
        {
            if (!ValidDates(fromDate, toDate))
                return BadRequest("From Date cannot be greater than To Date.");

            var data = await GetReturnedQuery(ccode, fromDate, toDate)
                .OrderBy(x => x.RETURNDATE)
                .ThenBy(x => x.ClientCode)
                .ThenBy(x => x.ClientId)
                .ThenBy(x => x.KAID)
                .ThenBy(x => x.Id)
                .ToListAsync();

            using var package = CreatePackage();
            WriteReturnSummary(package.Workbook.Worksheets.Add("Summary"), data, fromDate, toDate, ccode);
            WriteReturnSheet(package.Workbook.Worksheets.Add("All Clients"), data,
                "DATE-WISE RETURNED STONES - ALL CLIENTS", fromDate, toDate);

            AddClientReturnSheets(package, data, fromDate, toDate);

            return ExcelFile(package, "Returned_Stones_Report", fromDate, toDate);
        }

        // ============================================================
        // 3. REPEATED STONES
        // Uses RepeatHistory - this is the actual repeat transaction
        // table in the supplied application.
        // Date filter is RepeatIssueDate.
        // ============================================================
        [HttpGet]
        public async Task<IActionResult> RepeatedReport(
            int? ccode,
            DateTime? fromDate,
            DateTime? toDate)
        {
            if (!ValidDates(fromDate, toDate))
            {
                await LoadClients();
                ModelState.AddModelError("", "From Date cannot be greater than To Date.");
                return View("RepeatedReport", new List<RepeatHistory>());
            }

            var data = await GetRepeatedQuery(ccode, fromDate, toDate)
                .OrderBy(x => x.RepeatIssueDate)
                .ThenBy(x => x.ClientCode)
                .ThenBy(x => x.ClientId)
                .ThenBy(x => x.KAID)
                .ThenBy(x => x.RepeatNo)
                .ThenBy(x => x.Id)
                .ToListAsync();

            await LoadClients();
            SetCommonViewBag(ccode, fromDate, toDate);

            return View("RepeatedReport", data);
        }

        [HttpGet]
        public async Task<IActionResult> ExportRepeatedReport(
            int? ccode,
            DateTime? fromDate,
            DateTime? toDate)
        {
            if (!ValidDates(fromDate, toDate))
                return BadRequest("From Date cannot be greater than To Date.");

            var data = await GetRepeatedQuery(ccode, fromDate, toDate)
                .OrderBy(x => x.RepeatIssueDate)
                .ThenBy(x => x.ClientCode)
                .ThenBy(x => x.ClientId)
                .ThenBy(x => x.KAID)
                .ThenBy(x => x.RepeatNo)
                .ThenBy(x => x.Id)
                .ToListAsync();

            using var package = CreatePackage();
            WriteRepeatSummary(package.Workbook.Worksheets.Add("Summary"), data, fromDate, toDate, ccode);
            WriteRepeatSheet(package.Workbook.Worksheets.Add("All Clients"), data,
                "DATE-WISE REPEATED STONES - ALL CLIENTS", fromDate, toDate);

            AddClientRepeatSheets(package, data, fromDate, toDate);

            return ExcelFile(package, "Repeated_Stones_Report", fromDate, toDate);
        }

        // ============================================================
        // OPTIONAL: PENDING RETURN
        // Kept because it existed in the original ReportsController.
        // Date filter remains IssueDate.
        // ============================================================
        [HttpGet]
        public async Task<IActionResult> PendingReturnReport(
            int? ccode,
            DateTime? fromDate,
            DateTime? toDate)
        {
            if (!ValidDates(fromDate, toDate))
                return BadRequest("From Date cannot be greater than To Date.");

            var data = await _context.Issues
                .AsNoTracking()
                .Include(x => x.Client)
                .Where(x => !x.IsReturned && !x.RETURNDATE.HasValue)
                .Where(x => !ccode.HasValue || x.ClientCode == ccode.Value)
                .Where(x => !fromDate.HasValue ||
                            (x.IssueDate.HasValue && x.IssueDate.Value >= fromDate.Value.Date))
                .Where(x => !toDate.HasValue ||
                            (x.IssueDate.HasValue && x.IssueDate.Value < toDate.Value.Date.AddDays(1)))
                .OrderBy(x => x.IssueDate)
                .ToListAsync();

            return View("PendingReturnReport", data);
        }

        // ============================================================
        // QUERY BUILDERS
        // ============================================================
        private IQueryable<Issues> GetIssuedQuery(
            int? ccode,
            DateTime? fromDate,
            DateTime? toDate)
        {
            var query = _context.Issues
                .AsNoTracking()
                .Include(x => x.Client)
                .AsQueryable();

            if (ccode.HasValue)
                query = query.Where(x => x.ClientCode == ccode.Value);

            if (fromDate.HasValue)
                query = query.Where(x =>
                    x.IssueDate.HasValue &&
                    x.IssueDate.Value >= fromDate.Value.Date);

            if (toDate.HasValue)
                query = query.Where(x =>
                    x.IssueDate.HasValue &&
                    x.IssueDate.Value < toDate.Value.Date.AddDays(1));

            return query;
        }

        private IQueryable<Issues> GetReturnedQuery(
            int? ccode,
            DateTime? fromDate,
            DateTime? toDate)
        {
            var query = _context.Issues
                .AsNoTracking()
                .Include(x => x.Client)
                .Where(x => x.RETURNDATE.HasValue || x.IsReturned)
                .AsQueryable();

            if (ccode.HasValue)
                query = query.Where(x => x.ClientCode == ccode.Value);

            if (fromDate.HasValue)
                query = query.Where(x =>
                    x.RETURNDATE.HasValue &&
                    x.RETURNDATE.Value >= fromDate.Value.Date);

            if (toDate.HasValue)
                query = query.Where(x =>
                    x.RETURNDATE.HasValue &&
                    x.RETURNDATE.Value < toDate.Value.Date.AddDays(1));

            return query;
        }

        private IQueryable<RepeatHistory> GetRepeatedQuery(
            int? ccode,
            DateTime? fromDate,
            DateTime? toDate)
        {
            var query = _context.RepeatHistories
                .AsNoTracking()
                .Include(x => x.Issue)
                    .ThenInclude(x => x!.Client)
                .AsQueryable();

            if (ccode.HasValue)
                query = query.Where(x => x.ClientCode == ccode.Value);

            if (fromDate.HasValue)
                query = query.Where(x =>
                    x.RepeatIssueDate >= fromDate.Value.Date);

            if (toDate.HasValue)
                query = query.Where(x =>
                    x.RepeatIssueDate < toDate.Value.Date.AddDays(1));

            return query;
        }

        // ============================================================
        // VIEW HELPERS
        // ============================================================
        private async Task LoadClients()
        {
            ViewBag.Clients = await _context.Clients
                .AsNoTracking()
                .OrderBy(x => x.Name)
                .Select(x => new SelectListItem
                {
                    Value = x.ClientCode.ToString(),
                    Text = x.Name
                })
                .ToListAsync();
        }

        private void SetCommonViewBag(
            int? ccode,
            DateTime? fromDate,
            DateTime? toDate)
        {
            ViewBag.CCode = ccode;
            ViewBag.FromDate = fromDate?.ToString("yyyy-MM-dd");
            ViewBag.ToDate = toDate?.ToString("yyyy-MM-dd");
        }

        private static bool ValidDates(DateTime? fromDate, DateTime? toDate)
        {
            return !fromDate.HasValue ||
                   !toDate.HasValue ||
                   fromDate.Value.Date <= toDate.Value.Date;
        }

        // ============================================================
        // EXCEL
        // ============================================================
        private static ExcelPackage CreatePackage()
        {
            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            return new ExcelPackage();
        }

        private FileContentResult ExcelFile(
            ExcelPackage package,
            string prefix,
            DateTime? fromDate,
            DateTime? toDate)
        {
            var bytes = package.GetAsByteArray();

            var datePart =
                fromDate.HasValue || toDate.HasValue
                    ? $"{fromDate:ddMMyyyy}_{toDate:ddMMyyyy}"
                    : DateTime.Now.ToString("ddMMyyyy");

            return File(
                bytes,
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                $"{prefix}_{datePart}.xlsx");
        }

        // ============================================================
        // ISSUE EXCEL
        // ============================================================
        private void WriteIssueSummary(
            ExcelWorksheet ws,
            List<Issues> data,
            DateTime? fromDate,
            DateTime? toDate,
            int? ccode)
        {
            ws.Cells["A1"].Value = "ISSUED STONES REPORT";
            ws.Cells["A2"].Value = "From Date";
            ws.Cells["B2"].Value = fromDate?.ToString("dd-MM-yyyy") ?? "All";
            ws.Cells["A3"].Value = "To Date";
            ws.Cells["B3"].Value = toDate?.ToString("dd-MM-yyyy") ?? "All";
            ws.Cells["A4"].Value = "Client";
            ws.Cells["B4"].Value = ccode?.ToString() ?? "All Clients";

            ws.Cells["A6"].Value = "Clients";
            ws.Cells["B6"].Value = data.Select(x => x.ClientCode).Distinct().Count();
            ws.Cells["A7"].Value = "Total Stones";
            ws.Cells["B7"].Value = data.Count;
            ws.Cells["A8"].Value = "Total PCS";
            ws.Cells["B8"].Value = data.Sum(x => x.PCS ?? 0);
            ws.Cells["A9"].Value = "Total Issue Weight";
            ws.Cells["B9"].Value = data.Sum(x => x.IssueWeight ?? 0);

            int row = 11;
            string[] headers = { "Client", "Stones", "PCS", "Issue Weight" };
            WriteHeaders(ws, row, headers);

            foreach (var group in data.GroupBy(x => new
            {
                x.ClientCode,
                ClientName = x.Client?.Name ?? "Unknown Client"
            }).OrderBy(x => x.Key.ClientName))
            {
                row++;
                ws.Cells[row, 1].Value = group.Key.ClientName;
                ws.Cells[row, 2].Value = group.Count();
                ws.Cells[row, 3].Value = group.Sum(x => x.PCS ?? 0);
                ws.Cells[row, 4].Value = group.Sum(x => x.IssueWeight ?? 0);
            }

            StyleSheet(ws, 4);
        }

        private void WriteIssueSheet(
            ExcelWorksheet ws,
            List<Issues> data,
            string title,
            DateTime? fromDate,
            DateTime? toDate)
        {
            ws.Cells["A1"].Value = title;
            ws.Cells["A2"].Value = "From";
            ws.Cells["B2"].Value = fromDate?.ToString("dd-MM-yyyy") ?? "All";
            ws.Cells["A3"].Value = "To";
            ws.Cells["B3"].Value = toDate?.ToString("dd-MM-yyyy") ?? "All";

            int headerRow = 5;
            string[] headers =
            {
                "Issue Date",  "Return Date","Client", "Client ID", "KAID", "Sr No",
                "Issue Weight",
                "Shape", "Rough Type", "Remarks"
            };

            WriteHeaders(ws, headerRow, headers);

            int row = headerRow + 1;

            foreach (var item in data)
            {
                ws.Cells[row, 1].Value = item.IssueDate;
                ws.Cells[row, 1].Style.Numberformat.Format = "dd-MM-yyyy";
                ws.Cells[row, 2].Value = item.RETURNDATE;
                ws.Cells[row, 2].Style.Numberformat.Format = "dd-MM-yyyy";
                ws.Cells[row, 3].Value = item.Client?.Name ?? item.CLIENTNAME;
                ws.Cells[row, 4].Value = item.ClientId;
                ws.Cells[row, 5].Value = item.KAID;
                ws.Cells[row, 6].Value = item.SrNo;               
                ws.Cells[row, 7].Value = item.IssueWeight;
                ws.Cells[row, 8].Value = item.Shape;
                ws.Cells[row, 9].Value = item.ROUGHTYPE;
                ws.Cells[row, 10].Value = item.Remarks;
                row++;
            }

            AddAutoFilterAndFreeze(ws, headerRow, row - 1, headers.Length);
            StyleSheet(ws, headers.Length);
        }

        private void AddClientIssueSheets(
            ExcelPackage package,
            List<Issues> data,
            DateTime? fromDate,
            DateTime? toDate)
        {
            var used = new HashSet<string>(
                package.Workbook.Worksheets.Select(x => x.Name),
                StringComparer.OrdinalIgnoreCase);

            foreach (var group in data.GroupBy(x => new
            {
                x.ClientCode,
                ClientName = x.Client?.Name ?? "Unknown Client"
            }).OrderBy(x => x.Key.ClientName))
            {
                var name = MakeUniqueSheetName(group.Key.ClientName, used);
                used.Add(name);

                WriteIssueSheet(
                    package.Workbook.Worksheets.Add(name),
                    group.OrderBy(x => x.IssueDate)
                         .ThenBy(x => x.KAID)
                         .ThenBy(x => x.Id)
                         .ToList(),
                    $"ISSUED STONES - {group.Key.ClientName}",
                    fromDate,
                    toDate);
            }
        }

        // ============================================================
        // RETURN EXCEL
        // ============================================================
        private void WriteReturnSummary(
            ExcelWorksheet ws,
            List<Issues> data,
            DateTime? fromDate,
            DateTime? toDate,
            int? ccode)
        {
            ws.Cells["A1"].Value = "RETURNED STONES REPORT";
            ws.Cells["A2"].Value = "From Date";
            ws.Cells["B2"].Value = fromDate?.ToString("dd-MM-yyyy") ?? "All";
            ws.Cells["A3"].Value = "To Date";
            ws.Cells["B3"].Value = toDate?.ToString("dd-MM-yyyy") ?? "All";
            ws.Cells["A4"].Value = "Client";
            ws.Cells["B4"].Value = ccode?.ToString() ?? "All Clients";

            ws.Cells["A6"].Value = "Clients";
            ws.Cells["B6"].Value = data.Select(x => x.ClientCode).Distinct().Count();
            ws.Cells["A7"].Value = "Total Returned Stones";
            ws.Cells["B7"].Value = data.Count;
            ws.Cells["A8"].Value = "Total PCS";
            ws.Cells["B8"].Value = data.Sum(x => x.PCS ?? 0);
            ws.Cells["A9"].Value = "Total Issue Weight";
            ws.Cells["B9"].Value = data.Sum(x => x.IssueWeight ?? 0);
            ws.Cells["A10"].Value = "Total Return Weight";
            ws.Cells["B10"].Value = data.Sum(x => x.RETURNWEIGHT ?? 0);

            int row = 12;
            WriteHeaders(ws, row, new[] { "Client", "Stones", "PCS", "Issue Weight", "Return Weight" });

            foreach (var group in data.GroupBy(x => new
            {
                x.ClientCode,
                ClientName = x.Client?.Name ?? "Unknown Client"
            }).OrderBy(x => x.Key.ClientName))
            {
                row++;
                ws.Cells[row, 1].Value = group.Key.ClientName;
                ws.Cells[row, 2].Value = group.Count();
                ws.Cells[row, 3].Value = group.Sum(x => x.PCS ?? 0);
                ws.Cells[row, 4].Value = group.Sum(x => x.IssueWeight ?? 0);
                ws.Cells[row, 5].Value = group.Sum(x => x.RETURNWEIGHT ?? 0);
            }

            StyleSheet(ws, 5);
        }

        private void WriteReturnSheet(
            ExcelWorksheet ws,
            List<Issues> data,
            string title,
            DateTime? fromDate,
            DateTime? toDate)
        {
            ws.Cells["A1"].Value = title;
            ws.Cells["A2"].Value = "From";
            ws.Cells["B2"].Value = fromDate?.ToString("dd-MM-yyyy") ?? "All";
            ws.Cells["A3"].Value = "To";
            ws.Cells["B3"].Value = toDate?.ToString("dd-MM-yyyy") ?? "All";

            int headerRow = 5;
            string[] headers =
            {
                "Return Date", "Client", "Client ID", "KAID", "Sr No",
                "Lot No", "Pkt No", "PCS", "Issue Weight",
                "Return Weight", "Issue Date", "Shape",
                "Rough Type", "Remarks", "Return By"
            };

            WriteHeaders(ws, headerRow, headers);

            int row = headerRow + 1;

            foreach (var item in data)
            {
                ws.Cells[row, 1].Value = item.RETURNDATE;
                ws.Cells[row, 1].Style.Numberformat.Format = "dd-MM-yyyy";
                ws.Cells[row, 2].Value = item.Client?.Name ?? item.CLIENTNAME;
                ws.Cells[row, 3].Value = item.ClientId;
                ws.Cells[row, 4].Value = item.KAID;
                ws.Cells[row, 5].Value = item.SrNo;
                ws.Cells[row, 6].Value = item.LotNo;
                ws.Cells[row, 7].Value = item.PktNo;
                ws.Cells[row, 8].Value = item.PCS;
                ws.Cells[row, 9].Value = item.IssueWeight;
                ws.Cells[row, 10].Value = item.RETURNWEIGHT;
                ws.Cells[row, 11].Value = item.IssueDate;
                ws.Cells[row, 11].Style.Numberformat.Format = "dd-MM-yyyy";
                ws.Cells[row, 12].Value = item.Shape;
                ws.Cells[row, 13].Value = item.ROUGHTYPE;
                ws.Cells[row, 14].Value = item.Remarks;
                ws.Cells[row, 15].Value = item.ReturnedBy;
                row++;
            }

            AddAutoFilterAndFreeze(ws, headerRow, row - 1, headers.Length);
            StyleSheet(ws, headers.Length);
        }

        private void AddClientReturnSheets(
            ExcelPackage package,
            List<Issues> data,
            DateTime? fromDate,
            DateTime? toDate)
        {
            var used = new HashSet<string>(
                package.Workbook.Worksheets.Select(x => x.Name),
                StringComparer.OrdinalIgnoreCase);

            foreach (var group in data.GroupBy(x => new
            {
                x.ClientCode,
                ClientName = x.Client?.Name ?? "Unknown Client"
            }).OrderBy(x => x.Key.ClientName))
            {
                var name = MakeUniqueSheetName(group.Key.ClientName, used);
                used.Add(name);

                WriteReturnSheet(
                    package.Workbook.Worksheets.Add(name),
                    group.OrderBy(x => x.RETURNDATE)
                         .ThenBy(x => x.KAID)
                         .ThenBy(x => x.Id)
                         .ToList(),
                    $"RETURNED STONES - {group.Key.ClientName}",
                    fromDate,
                    toDate);
            }
        }

        // ============================================================
        // REPEAT EXCEL
        // ============================================================
        private void WriteRepeatSummary(
            ExcelWorksheet ws,
            List<RepeatHistory> data,
            DateTime? fromDate,
            DateTime? toDate,
            int? ccode)
        {
            ws.Cells["A1"].Value = "REPEATED STONES REPORT";
            ws.Cells["A2"].Value = "From Date";
            ws.Cells["B2"].Value = fromDate?.ToString("dd-MM-yyyy") ?? "All";
            ws.Cells["A3"].Value = "To Date";
            ws.Cells["B3"].Value = toDate?.ToString("dd-MM-yyyy") ?? "All";
            ws.Cells["A4"].Value = "Client";
            ws.Cells["B4"].Value = ccode?.ToString() ?? "All Clients";

            ws.Cells["A6"].Value = "Clients";
            ws.Cells["B6"].Value = data.Select(x => x.ClientCode).Distinct().Count();
            ws.Cells["A7"].Value = "Total Repeat Records";
            ws.Cells["B7"].Value = data.Count;
            ws.Cells["A8"].Value = "Total Repeat Issue Weight";
            ws.Cells["B8"].Value = data.Sum(x => x.RepeatIssueWeight);
            ws.Cells["A9"].Value = "Total Repeat Return Weight";
            ws.Cells["B9"].Value = data.Sum(x => x.RepeatReturnWeight ?? 0);
            ws.Cells["A10"].Value = "Returned Repeats";
            ws.Cells["B10"].Value = data.Count(x => x.IsReturned);
            ws.Cells["A11"].Value = "Pending Repeats";
            ws.Cells["B11"].Value = data.Count(x => !x.IsReturned);

            int row = 13;
            WriteHeaders(ws, row, new[] { "Client", "Repeat Records", "Repeat Issue Weight", "Repeat Return Weight", "Returned", "Pending" });

            foreach (var group in data.GroupBy(x => new
            {
                x.ClientCode,
                ClientName = x.Issue?.Client?.Name ?? "Unknown Client"
            }).OrderBy(x => x.Key.ClientName))
            {
                row++;
                ws.Cells[row, 1].Value = group.Key.ClientName;
                ws.Cells[row, 2].Value = group.Count();
                ws.Cells[row, 3].Value = group.Sum(x => x.RepeatIssueWeight);
                ws.Cells[row, 4].Value = group.Sum(x => x.RepeatReturnWeight ?? 0);
                ws.Cells[row, 5].Value = group.Count(x => x.IsReturned);
                ws.Cells[row, 6].Value = group.Count(x => !x.IsReturned);
            }

            StyleSheet(ws, 6);
        }

        private void WriteRepeatSheet(
            ExcelWorksheet ws,
            List<RepeatHistory> data,
            string title,
            DateTime? fromDate,
            DateTime? toDate)
        {
            ws.Cells["A1"].Value = title;
            ws.Cells["A2"].Value = "From";
            ws.Cells["B2"].Value = fromDate?.ToString("dd-MM-yyyy") ?? "All";
            ws.Cells["A3"].Value = "To";
            ws.Cells["B3"].Value = toDate?.ToString("dd-MM-yyyy") ?? "All";

            int headerRow = 5;
            string[] headers =
            {
                "Repeat Issue Date", "Client", "Client ID", "KAID",
                "Repeat No", "Repeat Issue Weight",
                "Repeat Return Date", "Repeat Return Weight",
                "Status", "Remarks", "Original Issue Date",
                "Original Issue Weight"
            };

            WriteHeaders(ws, headerRow, headers);

            int row = headerRow + 1;

            foreach (var item in data)
            {
                ws.Cells[row, 1].Value = item.RepeatIssueDate;
                ws.Cells[row, 1].Style.Numberformat.Format = "dd-MM-yyyy";
                ws.Cells[row, 2].Value = item.Issue?.Client?.Name;
                ws.Cells[row, 3].Value = item.ClientId;
                ws.Cells[row, 4].Value = item.KAID;
                ws.Cells[row, 5].Value = item.RepeatNo;
                ws.Cells[row, 6].Value = item.RepeatIssueWeight;
                ws.Cells[row, 7].Value = item.RepeatReturnDate;
                ws.Cells[row, 7].Style.Numberformat.Format = "dd-MM-yyyy";
                ws.Cells[row, 8].Value = item.RepeatReturnWeight;
                ws.Cells[row, 9].Value = item.IsReturned ? "Returned" : "Pending";
                ws.Cells[row, 10].Value = item.Remarks;
                ws.Cells[row, 11].Value = item.Issue?.IssueDate;
                ws.Cells[row, 11].Style.Numberformat.Format = "dd-MM-yyyy";
                ws.Cells[row, 12].Value = item.Issue?.IssueWeight;
                row++;
            }

            AddAutoFilterAndFreeze(ws, headerRow, row - 1, headers.Length);
            StyleSheet(ws, headers.Length);
        }

        private void AddClientRepeatSheets(
            ExcelPackage package,
            List<RepeatHistory> data,
            DateTime? fromDate,
            DateTime? toDate)
        {
            var used = new HashSet<string>(
                package.Workbook.Worksheets.Select(x => x.Name),
                StringComparer.OrdinalIgnoreCase);

            foreach (var group in data.GroupBy(x => new
            {
                x.ClientCode,
                ClientName = x.Issue?.Client?.Name ?? "Unknown Client"
            }).OrderBy(x => x.Key.ClientName))
            {
                var name = MakeUniqueSheetName(group.Key.ClientName, used);
                used.Add(name);

                WriteRepeatSheet(
                    package.Workbook.Worksheets.Add(name),
                    group.OrderBy(x => x.RepeatIssueDate)
                         .ThenBy(x => x.KAID)
                         .ThenBy(x => x.RepeatNo)
                         .ToList(),
                    $"REPEATED STONES - {group.Key.ClientName}",
                    fromDate,
                    toDate);
            }
        }

        // ============================================================
        // EXCEL FORMATTING
        // ============================================================
        private static void WriteHeaders(
            ExcelWorksheet ws,
            int row,
            string[] headers)
        {
            for (int i = 0; i < headers.Length; i++)
                ws.Cells[row, i + 1].Value = headers[i];

            using var range = ws.Cells[row, 1, row, headers.Length];
            range.Style.Font.Bold = true;
            range.Style.Fill.PatternType = ExcelFillStyle.Solid;
            range.Style.Fill.BackgroundColor.SetColor(Color.DarkSlateGray);
            range.Style.Font.Color.SetColor(Color.White);
        }

        private static void AddAutoFilterAndFreeze(
            ExcelWorksheet ws,
            int headerRow,
            int lastRow,
            int lastColumn)
        {
            if (lastRow >= headerRow)
                ws.Cells[headerRow, 1, lastRow, lastColumn].AutoFilter = true;

            ws.View.FreezePanes(headerRow + 1, 1);
        }

        private static void StyleSheet(
            ExcelWorksheet ws,
            int lastColumn)
        {
            ws.Cells.AutoFitColumns();

            for (int i = 1; i <= lastColumn; i++)
            {
                if (ws.Column(i).Width > 35)
                    ws.Column(i).Width = 35;
            }

            ws.Cells["A1"].Style.Font.Bold = true;
            ws.Cells["A1"].Style.Font.Size = 14;
        }

        private static string MakeUniqueSheetName(
            string name,
            HashSet<string> used)
        {
            var invalid = new[] { ':', '\\', '/', '?', '*', '[', ']' };

            foreach (var c in invalid)
                name = name.Replace(c, '_');

            name = string.IsNullOrWhiteSpace(name)
                ? "Client"
                : name.Trim();

            if (name.Length > 31)
                name = name[..31];

            var original = name;
            int counter = 1;

            while (used.Contains(name))
            {
                var suffix = $"_{counter++}";
                var max = 31 - suffix.Length;
                name = original[..Math.Min(original.Length, max)] + suffix;
            }

            return name;
        }
    }
}
