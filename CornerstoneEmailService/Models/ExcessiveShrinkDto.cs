using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace CornerstoneEmailService.Models
{
    public class ExcessiveShrinkDto
    {
        //check_service_get_negative_storage
        public string intended_location_short_name { get; set; }
        public decimal? scale_ticket_id { get; set; }
        public string moisture { get; set; }
        public string DK_CCFM { get; set; }
        public string pricing_type_description { get; set; }
        public DateTime? ticket_date { get; set; }
        public DateTime? end_date { get; set; }
        public string vend_customer_no { get; set; }
        public string vendor_full_name { get; set; }
        public string commodity_id { get; set; }
        public decimal? applied_quantity { get; set; }
        public decimal? split_quantity { get; set; }
        public decimal? shrink_quantity { get; set; }
        public decimal? settlement_amount { get; set; }
        public string email { get; set; }
        public string email_all { get; set; }
    }
}
