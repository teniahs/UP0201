using System;
using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace MasterPolInformationSystem.Models
{
    [Table("materials")]
    public class Material
    {
        [Key]
        [DatabaseGenerated(DatabaseGeneratedOption.Identity)]
        public int material_id { get; set; }

        [Required]
        [StringLength(100)]
        public string material_type { get; set; }

        [Required]
        [StringLength(255)]
        public string name { get; set; }

        public int supplier_id { get; set; }

        public int package_quantity { get; set; }

        [Required]
        [StringLength(50)]
        public string unit { get; set; }

        public string description { get; set; }

        [Required]
        [Column(TypeName = "decimal(10, 2)")]
        public decimal price { get; set; }

        public int stock_quantity { get; set; } = 0;

        public int min_quantity { get; set; } = 0;

        public DateTime created_at { get; set; } = DateTime.Now;

        [ForeignKey("supplier_id")]
        public virtual Supplier Supplier { get; set; }
    }
}