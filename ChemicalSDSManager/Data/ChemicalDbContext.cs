using ChemicalSDSManager.Models;
using Microsoft.EntityFrameworkCore;

namespace ChemicalSDSManager.Data
{
    public class ChemicalDbContext : DbContext
    {
        public ChemicalDbContext(DbContextOptions<ChemicalDbContext> options) : base(options) { }

        public DbSet<ChemicalList> ChemicalLists { get; set; }

        protected override void OnModelCreating(ModelBuilder modelBuilder)
        {
            modelBuilder.Entity<ChemicalList>(entity =>
            {
                entity.ToTable("SDS_ChemicalList");   // map đúng tên bảng đã tạo trong VNDashboard
                entity.HasKey(e => e.ChemicalID);
                entity.Property(e => e.MonthlyUsage).HasColumnType("decimal(18,2)");
            });
        }
    }
}
