using System;
using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace MasterPolInformationSystem.Models
{
    [Table("employees")]
    public class Employee
    {
        [Key]
        [DatabaseGenerated(DatabaseGeneratedOption.Identity)]
        public int employee_id { get; set; }

        [Required]
        [StringLength(255)]
        public string full_name { get; set; }

        [Required]
        [Column(TypeName = "date")]
        public DateTime birth_date { get; set; }

        [Required]
        [StringLength(255)]
        public string passport_data { get; set; }

        [Required]
        [StringLength(255)]
        public string bank_details { get; set; }

        public bool has_family { get; set; } = false;

        [StringLength(100)]
        public string health_status { get; set; }

        [StringLength(50)]
        public string access_level { get; set; } = "employee";

        [Required]
        [StringLength(100)]
        public string login { get; set; }

        [Required]
        [StringLength(255)]
        public string password_hash { get; set; }

        public DateTime created_at { get; set; } = DateTime.Now;
    }
}