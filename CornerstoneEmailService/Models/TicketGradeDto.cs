using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace CornerstoneEmailService.Models
{
    public class TicketGradeDto
    {
        public decimal? scale_ticket_id { get; set; }
        public string intended_location_short_name { get; set; }
        public string origin_id { get; set; }
        public string origin_full_name { get; set; }
        public string ship_from_id { get; set; }
        public string Ship_From_full_name { get; set; }
        public string Ship_From_short_name { get; set; }
        public string destination_id { get; set; }
        public string destination_short_name { get; set; }
        public string commodity_id { get; set; }
        public string ticket_type { get; set; }
        public decimal? unapplied_quantity { get; set; }
        public decimal? applied_quantity { get; set; }
        public string grade { get; set; }
        public DateTime? add_date { get; set; }
        public string add_by { get; set; }
        public string email { get; set; }
        public string email_all { get; set; }
        public int? hours { get; set; }
        public decimal? scale_ticket_gross_weight { get; set; }
    }
}
