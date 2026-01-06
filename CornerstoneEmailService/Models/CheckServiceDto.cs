using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace CornerstoneEmailService.Models
{
    public class CheckServiceDto
    {
        public string vendor_customer_id { get; set; }
        public string vendor_customer_name { get; set; }
        public int? contract_no { get; set; }
        public DateTime? end_date { get; set; }
        public string location { get; set; }
        public string commodity_id { get; set; }
        public decimal? balance { get; set; }
        public string shipment_period { get; set; }
        public DateTime? review_date { get; set; }
        public string email { get; set; }
        public string email_all { get; set; }
    }
}
