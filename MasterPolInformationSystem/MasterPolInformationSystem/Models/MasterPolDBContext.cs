using System.Data.Entity;

namespace MasterPolInformationSystem.Models
{
    public class MasterPolDBContext : DbContext
    {
        public MasterPolDBContext() : base("name=MasterPolDBContext")
        {
            // Отключаем ленивую загрузку и инициализатор
            this.Configuration.LazyLoadingEnabled = false;
            Database.SetInitializer<MasterPolDBContext>(null);
        }

        public DbSet<Employee> Employees { get; set; }
        public DbSet<Partner> Partners { get; set; }
        public DbSet<Product> Products { get; set; }
        public DbSet<Material> Materials { get; set; }
        public DbSet<Supplier> Suppliers { get; set; }
        public DbSet<ProductionOrder> ProductionOrders { get; set; }
        public DbSet<SaleHistory> SalesHistory { get; set; }
        public DbSet<ProductMaterial> ProductMaterials { get; set; }
    }
}