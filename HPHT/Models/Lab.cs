using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace HPHT.Models
{
    [Table("Labs")]
    public class Lab
    {
        [Key]
        public int Id { get; set; }

        [Required]
        [StringLength(50)]
        public string LabCode { get; set; } = string.Empty;

        [Required]
        [StringLength(150)]
        public string LabName { get; set; } = string.Empty;

        public bool IsActive { get; set; } = true;
    }
}