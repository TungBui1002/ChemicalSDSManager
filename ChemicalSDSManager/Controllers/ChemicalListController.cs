using ChemicalSDSManager.Data;
using ChemicalSDSManager.Models;
using Microsoft.AspNetCore.Mvc;
using Microsoft.EntityFrameworkCore;
using ClosedXML.Excel;
using System.IO;
using System.Net.Mail;
using System.Text;
using Microsoft.AspNetCore.Authorization;

namespace ChemicalSDSManager.Controllers
{
    [Authorize]
    public class ChemicalListController : Controller
    {
        private readonly ChemicalDbContext _db;
        private readonly IConfiguration _config;

        public ChemicalListController(ChemicalDbContext db, IConfiguration config)
        {
            _db = db;
            _config = config;
        }

        // GET: /ChemicalList
        public async Task<IActionResult> Index(string search, string status)
        {
            var baseQuery = _db.ChemicalLists.AsQueryable();
            var today = DateTime.Now.Date;

            // 1. Áp dụng bộ lọc tìm kiếm trước
            if (!string.IsNullOrWhiteSpace(search))
            {
                baseQuery = baseQuery.Where(c =>
                    c.ItemCode.Contains(search) ||
                    (c.NameVN != null && c.NameVN.Contains(search)) ||
                    (c.NameEN != null && c.NameEN.Contains(search)) ||
                    (c.NameCN != null && c.NameCN.Contains(search)));
            }

            // 2. Lấy danh sách sau khi lọc tìm kiếm để hiển thị số liệu thống kê Dashboard (không bị ảnh hưởng bởi bộ lọc status)
            var statsList = await baseQuery.ToListAsync();
            ViewBag.StatsList = statsList;

            // 3. Áp dụng bộ lọc trạng thái (status) - dùng so sánh ngày trực tiếp để EF Core dịch được sang SQL
            var warningFrom = today;
            var warningTo   = today.AddDays(30);
            var safeFrom    = today.AddDays(30);

            var query = baseQuery;
            if (!string.IsNullOrWhiteSpace(status))
            {
                if (status == "Expired")
                {
                    query = query.Where(c => c.SDSExpiryDate.HasValue && c.SDSExpiryDate.Value < today);
                }
                else if (status == "Warning")
                {
                    query = query.Where(c => c.SDSExpiryDate.HasValue &&
                        c.SDSExpiryDate.Value >= warningFrom &&
                        c.SDSExpiryDate.Value <= warningTo);
                }
                else if (status == "Safe")
                {
                    query = query.Where(c => c.SDSExpiryDate.HasValue && c.SDSExpiryDate.Value > safeFrom);
                }
            }

            ViewBag.Search = search;
            ViewBag.Status = status;

            var list = await query.OrderBy(c => c.SDSExpiryDate).ToListAsync();
            return View(list);
        }

        // GET: /ChemicalList/ExportExcel
        [HttpGet]
        public async Task<IActionResult> ExportExcel(string search, string status)
        {
            var query = _db.ChemicalLists.AsQueryable();
            var today = DateTime.Now.Date;

            // Áp dụng các bộ lọc tìm kiếm và trạng thái tương tự Index
            if (!string.IsNullOrWhiteSpace(search))
            {
                query = query.Where(c =>
                    c.ItemCode.Contains(search) ||
                    (c.NameVN != null && c.NameVN.Contains(search)) ||
                    (c.NameEN != null && c.NameEN.Contains(search)) ||
                    (c.NameCN != null && c.NameCN.Contains(search)));
            }

            var exportWarningFrom = today;
            var exportWarningTo   = today.AddDays(30);
            var exportSafeFrom    = today.AddDays(30);

            if (!string.IsNullOrWhiteSpace(status))
            {
                if (status == "Expired")
                {
                    query = query.Where(c => c.SDSExpiryDate.HasValue && c.SDSExpiryDate.Value < today);
                }
                else if (status == "Warning")
                {
                    query = query.Where(c => c.SDSExpiryDate.HasValue &&
                        c.SDSExpiryDate.Value >= exportWarningFrom &&
                        c.SDSExpiryDate.Value <= exportWarningTo);
                }
                else if (status == "Safe")
                {
                    query = query.Where(c => c.SDSExpiryDate.HasValue && c.SDSExpiryDate.Value > exportSafeFrom);
                }
            }

            var list = await query.OrderBy(c => c.SDSExpiryDate).ToListAsync();

            using (var workbook = new XLWorkbook())
            {
                var worksheet = workbook.Worksheets.Add("Danh sách Hóa chất");
                
                var headers = new string[]
                {
                    "Mã hàng", "Tên tiếng Việt", "Tên tiếng Anh", "Tên tiếng Hoa",
                    "Tính chất nguy hiểm", "Mục đích sử dụng", "Lượng dùng/tháng", "Đơn vị",
                    "Nơi dự trữ", "Ngày ban hành SDS", "Ngày hết hạn SDS", "Ngôn ngữ SDS",
                    "Số thứ tự SDS", "Tồn kho theo quy định", "Ghi chú", "PPE"
                };

                for (int i = 0; i < headers.Length; i++)
                {
                    var cell = worksheet.Cell(1, i + 1);
                    cell.Value = headers[i];
                    cell.Style.Font.Bold = true;
                    cell.Style.Fill.BackgroundColor = XLColor.FromHtml("#4F46E5");
                    cell.Style.Font.FontColor = XLColor.White;
                    cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                }

                int row = 2;
                foreach (var item in list)
                {
                    worksheet.Cell(row, 1).Value = item.ItemCode;
                    worksheet.Cell(row, 2).Value = item.NameVN ?? "";
                    worksheet.Cell(row, 3).Value = item.NameEN ?? "";
                    worksheet.Cell(row, 4).Value = item.NameCN ?? "";
                    worksheet.Cell(row, 5).Value = item.HazardProperty ?? "";
                    worksheet.Cell(row, 6).Value = item.Purpose ?? "";
                    
                    if (item.MonthlyUsage.HasValue)
                        worksheet.Cell(row, 7).Value = (double)item.MonthlyUsage.Value;
                    else
                        worksheet.Cell(row, 7).Value = "";

                    worksheet.Cell(row, 8).Value = item.Unit ?? "";
                    worksheet.Cell(row, 9).Value = item.StorageLocation ?? "";
                    
                    if (item.SDSIssueDate.HasValue)
                        worksheet.Cell(row, 10).Value = item.SDSIssueDate.Value.ToString("dd/MM/yyyy");
                    else
                        worksheet.Cell(row, 10).Value = "";

                    if (item.SDSExpiryDate.HasValue)
                        worksheet.Cell(row, 11).Value = item.SDSExpiryDate.Value.ToString("dd/MM/yyyy");
                    else
                        worksheet.Cell(row, 11).Value = "";

                    worksheet.Cell(row, 12).Value = item.SDSLanguage ?? "";
                    worksheet.Cell(row, 13).Value = item.SDSNumber ?? "";
                    worksheet.Cell(row, 14).Value = item.InventoryLimitNote ?? "";
                    worksheet.Cell(row, 15).Value = item.Notes ?? "";
                    worksheet.Cell(row, 16).Value = item.PPE ?? "";

                    row++;
                }

                worksheet.Columns().AdjustToContents();

                using (var stream = new MemoryStream())
                {
                    workbook.SaveAs(stream);
                    var content = stream.ToArray();
                    string fileName = $"DanhSachHoaChat_{DateTime.Now:yyyyMMdd_HHmmss}.xlsx";
                    return File(content, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", fileName);
                }
            }
        }

        // GET: /ChemicalList/DownloadTemplate
        [HttpGet]
        public IActionResult DownloadTemplate()
        {
            using (var workbook = new XLWorkbook())
            {
                var worksheet = workbook.Worksheets.Add("Template");
                
                var headers = new string[]
                {
                    "Mã hàng (Bắt buộc)", "Tên tiếng Việt", "Tên tiếng Anh", "Tên tiếng Hoa",
                    "Tính chất nguy hiểm", "Mục đích sử dụng", "Lượng dùng/tháng (Số)", "Đơn vị",
                    "Nơi dự trữ", "Ngày ban hành SDS (dd/MM/yyyy)", "Ngày hết hạn SDS (dd/MM/yyyy)", "Ngôn ngữ SDS",
                    "Số thứ tự SDS", "Tồn kho theo quy định", "Ghi chú", "PPE"
                };

                for (int i = 0; i < headers.Length; i++)
                {
                    var cell = worksheet.Cell(1, i + 1);
                    cell.Value = headers[i];
                    cell.Style.Font.Bold = true;
                    cell.Style.Fill.BackgroundColor = XLColor.FromHtml("#4F46E5");
                    cell.Style.Font.FontColor = XLColor.White;
                    cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                }

                // Dữ liệu mẫu
                worksheet.Cell(2, 1).Value = "CHEM-001";
                worksheet.Cell(2, 2).Value = "Cồn công nghiệp Ethanol";
                worksheet.Cell(2, 3).Value = "Ethanol Industrial Alcohol";
                worksheet.Cell(2, 4).Value = "乙醇";
                worksheet.Cell(2, 5).Value = "Chất lỏng dễ cháy, kích ứng mắt";
                worksheet.Cell(2, 6).Value = "Dung môi tẩy rửa linh kiện";
                worksheet.Cell(2, 7).Value = 150.50;
                worksheet.Cell(2, 8).Value = "Lít";
                worksheet.Cell(2, 9).Value = "Kho hóa chất A";
                worksheet.Cell(2, 10).Value = "15/01/2026";
                worksheet.Cell(2, 11).Value = "15/01/2029";
                worksheet.Cell(2, 12).Value = "VN/EN";
                worksheet.Cell(2, 13).Value = "SDS-ETH-01";
                worksheet.Cell(2, 14).Value = "Quy định tối đa 500L";
                worksheet.Cell(2, 15).Value = "Bảo quản tránh xa nguồn nhiệt";
                worksheet.Cell(2, 16).Value = "Kính bảo hộ";

                worksheet.Columns().AdjustToContents();

                using (var stream = new MemoryStream())
                {
                    workbook.SaveAs(stream);
                    var content = stream.ToArray();
                    return File(content, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "Template_Nhap_Hoa_Chat.xlsx");
                }
            }
        }

        // POST: /ChemicalList/ImportExcel
        [HttpPost]
        [ValidateAntiForgeryToken]
        public async Task<IActionResult> ImportExcel(IFormFile excelFile)
        {
            if (excelFile == null || excelFile.Length == 0)
            {
                TempData["Error"] = "Vui lòng chọn tệp Excel để nhập.";
                return RedirectToAction(nameof(Index));
            }

            try
            {
                var list = new List<ChemicalList>();
                using (var stream = excelFile.OpenReadStream())
                {
                    using (var workbook = new XLWorkbook(stream))
                    {
                        var worksheet = workbook.Worksheet(1);
                        var range = worksheet.RangeUsed();
                        if (range == null)
                        {
                            TempData["Error"] = "Tệp Excel không chứa dữ liệu.";
                            return RedirectToAction(nameof(Index));
                        }
                        var rows = range.RowsUsed().Skip(1); // Bỏ qua dòng tiêu đề

                        foreach (var row in rows)
                        {
                            var itemCode = row.Cell(1).Value.ToString().Trim();

                            if (string.IsNullOrEmpty(itemCode))
                            {
                                continue; // Bỏ qua nếu cột mã hàng trống
                            }

                            var item = new ChemicalList
                            {
                                ItemCode = itemCode,
                                NameVN = GetStringCell(row.Cell(2)),
                                NameEN = GetStringCell(row.Cell(3)),
                                NameCN = GetStringCell(row.Cell(4)),
                                HazardProperty = GetStringCell(row.Cell(5)),
                                Purpose = GetStringCell(row.Cell(6)),
                                MonthlyUsage = GetDecimalCell(row.Cell(7)),
                                Unit = GetStringCell(row.Cell(8)),
                                StorageLocation = GetStringCell(row.Cell(9)),
                                SDSIssueDate = GetDateCell(row.Cell(10)),
                                SDSExpiryDate = GetDateCell(row.Cell(11)),
                                SDSLanguage = GetStringCell(row.Cell(12)),
                                SDSNumber = GetStringCell(row.Cell(13)),
                                InventoryLimitNote = GetStringCell(row.Cell(14)),
                                Notes = GetStringCell(row.Cell(15)),
                                PPE = GetStringCell(row.Cell(16)),
                                CreatedDate = DateTime.Now
                            };

                            list.Add(item);
                        }
                    }
                }

                if (list.Any())
                {
                    _db.ChemicalLists.AddRange(list);
                    await _db.SaveChangesAsync();
                    TempData["Success"] = $"Đã nhập khẩu thành công {list.Count} hóa chất mới từ file Excel.";
                }
                else
                {
                    TempData["Error"] = "Không tìm thấy dữ liệu hóa chất hợp lệ trong tệp Excel.";
                }
            }
            catch (Exception ex)
            {
                TempData["Error"] = $"Có lỗi xảy ra khi nhập dữ liệu: {ex.Message}";
            }

            return RedirectToAction(nameof(Index));
        }

        private string? GetStringCell(IXLCell cell)
        {
            if (cell.IsEmpty()) return null;
            var val = cell.Value.ToString().Trim();
            return string.IsNullOrEmpty(val) ? null : val;
        }

        private decimal? GetDecimalCell(IXLCell cell)
        {
            if (cell.IsEmpty()) return null;
            if (cell.DataType == XLDataType.Number)
            {
                return (decimal)cell.GetDouble();
            }
            if (decimal.TryParse(cell.Value.ToString(), out var value))
            {
                return value;
            }
            return null;
        }

        private DateTime? GetDateCell(IXLCell cell)
        {
            if (cell.IsEmpty()) return null;
            if (cell.DataType == XLDataType.DateTime)
            {
                return cell.GetDateTime();
            }
            
            var valStr = cell.Value.ToString().Trim();
            if (DateTime.TryParseExact(valStr, new[] { "dd/MM/yyyy", "d/M/yyyy", "yyyy-MM-dd", "MM/dd/yyyy" }, 
                System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.None, out var date))
            {
                return date;
            }
            
            if (DateTime.TryParse(valStr, out var standardDate))
            {
                return standardDate;
            }

            return null;
        }

        // GET: /ChemicalList/Details/5
        public async Task<IActionResult> Details(int id)
        {
            var item = await _db.ChemicalLists.FindAsync(id);
            if (item == null) return NotFound();
            return View(item);
        }

        // GET: /ChemicalList/Create
        public IActionResult Create() => View(new ChemicalList());

        // POST: /ChemicalList/Create
        [HttpPost]
        [ValidateAntiForgeryToken]
        public async Task<IActionResult> Create(ChemicalList model, IFormFile? sdsFile)
        {
            if (!ModelState.IsValid) return View(model);

            if (sdsFile != null && sdsFile.Length > 0)
            {
                var uploadsFolder = Path.Combine(Directory.GetCurrentDirectory(), "wwwroot", "uploads");
                if (!Directory.Exists(uploadsFolder))
                {
                    Directory.CreateDirectory(uploadsFolder);
                }
                var fileName = Guid.NewGuid().ToString() + Path.GetExtension(sdsFile.FileName);
                var filePath = Path.Combine(uploadsFolder, fileName);
                using (var fileStream = new FileStream(filePath, FileMode.Create))
                {
                    await sdsFile.CopyToAsync(fileStream);
                }
                model.SDSAttachment = "/uploads/" + fileName;
            }

            model.CreatedDate = DateTime.Now;
            _db.ChemicalLists.Add(model);
            await _db.SaveChangesAsync();

            TempData["Success"] = "Đã thêm hóa chất mới thành công.";
            return RedirectToAction(nameof(Index));
        }

        // GET: /ChemicalList/Edit/5
        public async Task<IActionResult> Edit(int id)
        {
            var item = await _db.ChemicalLists.FindAsync(id);
            if (item == null) return NotFound();
            return View(item);
        }

        // POST: /ChemicalList/Edit/5
        [HttpPost]
        [ValidateAntiForgeryToken]
        public async Task<IActionResult> Edit(int id, ChemicalList model, IFormFile? sdsFile)
        {
            if (id != model.ChemicalID) return NotFound();
            if (!ModelState.IsValid) return View(model);

            var existing = await _db.ChemicalLists.FindAsync(id);
            if (existing == null) return NotFound();

            if (sdsFile != null && sdsFile.Length > 0)
            {
                // Xóa file cũ nếu có
                if (!string.IsNullOrEmpty(existing.SDSAttachment))
                {
                    var oldPath = Path.Combine(Directory.GetCurrentDirectory(), "wwwroot", existing.SDSAttachment.TrimStart('/'));
                    if (System.IO.File.Exists(oldPath))
                    {
                        System.IO.File.Delete(oldPath);
                    }
                }

                var uploadsFolder = Path.Combine(Directory.GetCurrentDirectory(), "wwwroot", "uploads");
                if (!Directory.Exists(uploadsFolder))
                {
                    Directory.CreateDirectory(uploadsFolder);
                }
                var fileName = Guid.NewGuid().ToString() + Path.GetExtension(sdsFile.FileName);
                var filePath = Path.Combine(uploadsFolder, fileName);
                using (var fileStream = new FileStream(filePath, FileMode.Create))
                {
                    await sdsFile.CopyToAsync(fileStream);
                }
                existing.SDSAttachment = "/uploads/" + fileName;
            }

            // cập nhật từng field, giữ nguyên CreatedDate gốc
            existing.ItemCode = model.ItemCode;
            existing.NameCN = model.NameCN;
            existing.NameVN = model.NameVN;
            existing.NameEN = model.NameEN;
            existing.HazardProperty = model.HazardProperty;
            existing.Purpose = model.Purpose;
            existing.MonthlyUsage = model.MonthlyUsage;
            existing.Unit = model.Unit;
            existing.StorageLocation = model.StorageLocation;
            existing.Notes = model.Notes;
            existing.SDSIssueDate = model.SDSIssueDate;
            existing.SDSExpiryDate = model.SDSExpiryDate;
            existing.InventoryLimitNote = model.InventoryLimitNote;
            existing.SDSLanguage = model.SDSLanguage;
            existing.SDSNumber = model.SDSNumber;
            existing.PPE = model.PPE;
            existing.UpdatedDate = DateTime.Now;

            await _db.SaveChangesAsync();
            TempData["Success"] = "Đã cập nhật thành công.";
            return RedirectToAction(nameof(Index));
        }

        // GET: /ChemicalList/Delete/5
        public async Task<IActionResult> Delete(int id)
        {
            var item = await _db.ChemicalLists.FindAsync(id);
            if (item == null) return NotFound();
            return View(item);
        }

        // POST: /ChemicalList/Delete/5
        [HttpPost, ActionName("Delete")]
        [ValidateAntiForgeryToken]
        public async Task<IActionResult> DeleteConfirmed(int id)
        {
            var item = await _db.ChemicalLists.FindAsync(id);
            if (item != null)
            {
                _db.ChemicalLists.Remove(item);
                await _db.SaveChangesAsync();
            }
            TempData["Success"] = "Đã xóa thành công.";
            return RedirectToAction(nameof(Index));
        }

        // ====================== GỬI EMAIL CẢNH BÁO SDS HẾT HẠN ======================

        // Action gửi thủ công qua Nút bấm trên giao diện
        [HttpPost]
        [ValidateAntiForgeryToken]
        public IActionResult SendExpirationAlerts()
        {
            var result = SendExpirationAlertsInternal();
            if (result.success)
            {
                TempData["Success"] = result.message;
            }
            else
            {
                TempData["Error"] = result.message;
            }
            return RedirectToAction(nameof(Index));
        }

        // Action dùng cho Task Scheduler / CronJob gọi tự động (HTTP GET)
        [HttpGet]
        [AllowAnonymous]
        public IActionResult SendExpirationAlertsAuto()
        {
            var result = SendExpirationAlertsInternal();

            string message = $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] " + (result.success
                ? $"Gửi email thành công: {result.message}"
                : $"Lỗi: {result.message}");

            var appDataDir = Path.Combine(Directory.GetCurrentDirectory(), "App_Data");
            if (!Directory.Exists(appDataDir))
            {
                Directory.CreateDirectory(appDataDir);
            }
            string logPath = Path.Combine(appDataDir, "auto_email.log");
            System.IO.File.AppendAllText(logPath, message + Environment.NewLine);

            return Content(message, "text/plain; charset=utf-8");
        }

        // Logic chính xử lý gửi email cảnh báo SDS
        private (bool success, string message) SendExpirationAlertsInternal()
        {
            var now = DateTime.Now.Date;
            const int daysThreshold = 30;
            var targetDate = now.AddDays(daysThreshold);

            // Lấy danh sách hóa chất sắp hết hạn SDS (1 - 30 ngày)
            var chemicals = _db.ChemicalLists
                .Where(c => c.SDSExpiryDate.HasValue &&
                            c.SDSExpiryDate.Value >= now &&
                            c.SDSExpiryDate.Value <= targetDate)
                .OrderBy(c => c.SDSExpiryDate)
                .ToList();

            if (!chemicals.Any())
                return (true, "Không có hóa chất nào sắp hết hạn SDS (trong vòng 30 ngày).");

            var appDataDir = Path.Combine(Directory.GetCurrentDirectory(), "App_Data");
            if (!Directory.Exists(appDataDir))
            {
                Directory.CreateDirectory(appDataDir);
            }
            string debugLogPath = Path.Combine(appDataDir, "email_debug.log");

            string smtpHost = _config["AlertEmailSettings:SmtpHost"] ?? "twsmtpsrv01.adgroup.com.tw";
            int smtpPort = int.TryParse(_config["AlertEmailSettings:SmtpPort"], out var p) ? p : 25;
            string fromEmail = _config["AlertEmailSettings:FromEmail"] ?? "service.app@adgroup.com.tw";

            using (var smtpClient = new SmtpClient(smtpHost, smtpPort))
            {
                smtpClient.EnableSsl = false;
                smtpClient.UseDefaultCredentials = true;

                // Tạo bảng chi tiết danh sách hóa chất trong email
                var tableBuilder = new StringBuilder();
                tableBuilder.Append("<table border='1' cellpadding='8' style='border-collapse: collapse; width:100%; font-family: Arial, sans-serif; font-size: 13px;'>");
                tableBuilder.Append("<tr style='background:#4F46E5; color:white;'>")
                            .Append("<th style='width:40px;'>STT</th>")
                            .Append("<th>Mã hàng</th>")
                            .Append("<th>Tên tiếng Việt</th>")
                            .Append("<th>Tên tiếng Anh</th>")
                            .Append("<th>Nơi dự trữ</th>")
                            .Append("<th>Ngày hết hạn SDS</th>")
                            .Append("<th>Thời gian còn lại</th>")
                            .Append("</tr>");

                int index = 1;
                foreach (var chem in chemicals)
                {
                    int daysLeft = (chem.SDSExpiryDate!.Value.Date - now).Days;
                    string daysText = daysLeft == 0 ? "Hết hạn hôm nay" : $"Còn {daysLeft} ngày";

                    tableBuilder.Append("<tr>")
                                .Append($"<td style='text-align:center;'>{index++}</td>")
                                .Append($"<td style='font-weight:bold;'>{chem.ItemCode}</td>")
                                .Append($"<td>{chem.NameVN ?? "-"}</td>")
                                .Append($"<td>{chem.NameEN ?? "-"}</td>")
                                .Append($"<td>{chem.StorageLocation ?? "-"}</td>")
                                .Append($"<td style='text-align:center;'>{chem.SDSExpiryDate.Value:dd/MM/yyyy}</td>")
                                .Append($"<td style='color:#D97706; font-weight:bold; text-align:center;'>{daysText}</td>")
                                .Append("</tr>");
                }
                tableBuilder.Append("</table>");

                var body = $@"
                    <div style='font-family: Arial, sans-serif; max-width: 850px; margin: 0 auto; color: #1F2937;'>
                        <h2 style='color: #4F46E5; margin-bottom: 5px;'>Thông Báo: SDS Hóa Chất Sắp Hết Hạn</h2>
                        <p style='color: #4B5563; font-size: 14px;'>Kính gửi Bộ phận CSR,</p>
                        <p style='font-size: 14px;'>Hệ thống ghi nhận có <strong style='color:#DC2626;'>{chemicals.Count}</strong> SDS hóa chất sắp hết hạn. Vui lòng kiểm tra và cập nhật tài liệu mới:</p>
                        {tableBuilder}
                        <br/>
                        <p style='color: #6B7280; font-size: 12px;'>Thời gian kiểm tra hệ thống: {DateTime.Now:dd/MM/yyyy HH:mm:ss}</p>
                        <hr style='border: none; border-top: 1px solid #E5E7EB;' />
                        <p style='color: #4B5563; font-size: 13px;'>Trân trọng,<br/><strong>Hệ thống Quản lý SDS Hóa chất (Chemical SDS Manager)</strong></p>
                    </div>";

                var mailMessage = new MailMessage
                {
                    From = new MailAddress(fromEmail),
                    Subject = $"[THÔNG BÁO SDS] Có {chemicals.Count} hóa chất sắp hết hạn SDS (trong {daysThreshold} ngày)",
                    IsBodyHtml = true,
                    Body = body,
                    BodyEncoding = Encoding.UTF8,
                    SubjectEncoding = Encoding.UTF8
                };

                mailMessage.To.Add("VNCSR@adgroup.com.tw");
                mailMessage.CC.Add("tung.bui@adgroup.com.tw");

                try
                {
                    smtpClient.Send(mailMessage);

                    string logEntry = $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] Gửi email thành công - {chemicals.Count} hóa chất sắp hết hạn.\n";
                    System.IO.File.AppendAllText(debugLogPath, logEntry);

                    return (true, $"Đã gửi email thông báo thành công!");
                }
                catch (Exception ex)
                {
                    string errEntry = $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] LỖI gửi email: {ex.Message}\n";
                    System.IO.File.AppendAllText(debugLogPath, errEntry);

                    return (false, "Có lỗi xảy ra khi gửi email: " + ex.Message);
                }
            }
        }
    }
}