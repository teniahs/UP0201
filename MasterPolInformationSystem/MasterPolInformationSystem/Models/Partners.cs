using System;
using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace MasterPolInformationSystem.Models
{
    [Table("partners")]
    public class Partner
    {
        [Key]
        [DatabaseGenerated(DatabaseGeneratedOption.Identity)]
        public int partner_id { get; set; }

        [Required]
        [StringLength(255)]
        public string company_name { get; set; }

        [Required]
        [StringLength(20)]
        public string inn { get; set; }

        [Required]
        [StringLength(500)]
        public string legal_address { get; set; }

        [Required]
        [StringLength(500)]
        public string contact_info { get; set; }

        [Required]
        [StringLength(255)]
        public string director_name { get; set; }

        public int rating { get; set; } = 0;

        [Column(TypeName = "decimal(15, 2)")]
        public decimal total_sales_volume { get; set; } = 0.00m;

        public DateTime created_at { get; set; } = DateTime.Now;
    }
}