using System;
using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace MasterPolInformationSystem.Models
{
    [Table("production_orders")]
    public class ProductionOrder
    {
        [Key]
        [DatabaseGenerated(DatabaseGeneratedOption.Identity)]
        public int order_id { get; set; }

        public int partner_id { get; set; }

        public int product_id { get; set; }

        public int employee_id { get; set; }

        [Required]
        [Column(TypeName = "date")]
        public DateTime order_date { get; set; }

        [Column(TypeName = "date")]
        public DateTime? production_date { get; set; }

        public int quantity { get; set; }

        [StringLength(50)]
        public string status { get; set; } = "new";

        [StringLength(50)]
        public string priority { get; set; } = "normal";

        public DateTime created_at { get; set; } = DateTime.Now;

        [ForeignKey("partner_id")]
        public virtual Partner Partner { get; set; }

        [ForeignKey("product_id")]
        public virtual Product Product { get; set; }

        [ForeignKey("employee_id")]
        public virtual Employee Employee { get; set; }
    }
}