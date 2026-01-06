using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace CornerstoneEmailService.Models
{
    public class MissingGpsPriorityDto
    {
        public string contract_id { get; set; }
        public string pricing_type_code { get; set; }
        public DateTime? contract_date { get; set; }
        public string commodity_id { get; set; }
        public string pricing_status_code { get; set; }
        public string vendor_customer_id { get; set; }
        public string vendor_customer_name { get; set; }
        public decimal? quantity { get; set; }
        public DateTime? sched_ship_end_date { get; set; }
        public string printed_flag { get; set; }
        public DateTime? last_print_date { get; set; }
        public string email { get; set; }
        public string email_all { get; set; }
    }
}
