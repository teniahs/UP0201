using System;
using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace MasterPolInformationSystem.Models
{
    [Table("sales_history")]
    public class SaleHistory
    {
        [Key]
        [DatabaseGenerated(DatabaseGeneratedOption.Identity)]
        public int sale_id { get; set; }

        public int partner_id { get; set; }

        public int product_id { get; set; }

        public int employee_id { get; set; }

        [Required]
        [Column(TypeName = "date")]
        public DateTime sale_date { get; set; }

        public int quantity { get; set; }

        [Column(TypeName = "decimal(15, 2)")]
        public decimal amount { get; set; }

        public int discount_percent { get; set; } = 0;

        public DateTime created_at { get; set; } = DateTime.Now;

        [ForeignKey("partner_id")]
        public virtual Partner Partner { get; set; }

        [ForeignKey("product_id")]
        public virtual Product Product { get; set; }

        [ForeignKey("employee_id")]
        public virtual Employee Employee { get; set; }
    }
}