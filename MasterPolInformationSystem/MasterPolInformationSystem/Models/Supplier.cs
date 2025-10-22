using System;
using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace MasterPolInformationSystem.Models
{
    [Table("suppliers")]
    public class Supplier
    {
        [Key]
        [DatabaseGenerated(DatabaseGeneratedOption.Identity)]
        public int supplier_id { get; set; }

        [Required]
        [StringLength(255)]
        public string company_name { get; set; }

        [Required]
        [StringLength(20)]
        public string inn { get; set; }

        [Required]
        [StringLength(255)]
        public string contact_info { get; set; }

        public DateTime created_at { get; set; } = DateTime.Now;
    }
}