using System.ComponentModel.DataAnnotations;

namespace ChemicalSDSManager.Models
{
    public class ChemicalList
    {
        public int ChemicalID { get; set; }

        [Required(ErrorMessage = "Vui lòng nhập Mã hàng")]
        public string ItemCode { get; set; } = null!;

        public string? NameCN { get; set; }
        public string? NameVN { get; set; }
        public string? NameEN { get; set; }
        public string? HazardProperty { get; set; }
        public string? Purpose { get; set; }
        public decimal? MonthlyUsage { get; set; }
        public string? Unit { get; set; }
        public string? StorageLocation { get; set; }
        public string? SDSAttachment { get; set; }
        public string? Notes { get; set; }
        public DateTime? SDSIssueDate { get; set; }
        public DateTime? SDSExpiryDate { get; set; }   // <-- dùng để tính cảnh báo
        public string? InventoryLimitNote { get; set; }
        public string? SDSLanguage { get; set; }
        public string? SDSNumber { get; set; }
        public string? PPE { get; set; }   // Trang bị bảo hộ cá nhân
        public DateTime CreatedDate { get; set; } = DateTime.Now;
        public DateTime? UpdatedDate { get; set; }
    }
}
