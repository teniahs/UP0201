using System;
using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace MasterPolInformationSystem.Models
{
    [Table("product_materials")]
    public class ProductMaterial
    {
        [Key]
        [DatabaseGenerated(DatabaseGeneratedOption.Identity)]
        public int id { get; set; }

        public int product_id { get; set; }

        public int material_id { get; set; }

        public int material_quantity { get; set; }

        public DateTime created_at { get; set; } = DateTime.Now;

        [ForeignKey("product_id")]
        public virtual Product Product { get; set; }

        [ForeignKey("material_id")]
        public virtual Material Material { get; set; }
    }
}