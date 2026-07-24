using ChemicalSDSManager.Data;
using ChemicalSDSManager.Models;
using Microsoft.AspNetCore.Mvc;
using Microsoft.EntityFrameworkCore;
using ClosedXML.Excel;
using System.IO;

namespace ChemicalSDSManager.Controllers
{
    public class ChemicalListController : Controller
    {
        private readonly ChemicalDbContext _db;
        public ChemicalListController(ChemicalDbContext db) => _db = db;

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
                    "Số thứ tự SDS", "Tồn kho theo quy định", "Ghi chú"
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
                    "Số thứ tự SDS", "Tồn kho theo quy định", "Ghi chú"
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
    }
}