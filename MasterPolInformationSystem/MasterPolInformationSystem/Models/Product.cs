using System;
using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace MasterPolInformationSystem.Models
{
    [Table("products")]
    public class Product
    {
        [Key]
        [DatabaseGenerated(DatabaseGeneratedOption.Identity)]
        public int product_id { get; set; }

        [Required]
        [StringLength(100)]
        public string article { get; set; }

        [Required]
        [StringLength(100)]
        public string product_type { get; set; }

        [Required]
        [StringLength(255)]
        public string name { get; set; }

        public string description { get; set; }

        [Required]
        [Column(TypeName = "decimal(10, 2)")]
        public decimal price { get; set; }

        [StringLength(100)]
        public string package_size { get; set; }

        [Column(TypeName = "decimal(8, 3)")]
        public decimal? weight_without_package { get; set; }

        [Column(TypeName = "decimal(8, 3)")]
        public decimal? weight_with_package { get; set; }

        [StringLength(50)]
        public string standard_number { get; set; }

        public int? production_time { get; set; }

        [Column(TypeName = "decimal(10, 2)")]
        public decimal? cost_price { get; set; }

        public int? workshop_number { get; set; }

        public int? workers_count { get; set; }

        public DateTime created_at { get; set; } = DateTime.Now;
    }
}