using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace CornerstoneEmailService.Models
{
    public class NegativeStorageDto
    {
        //check_service_get_negative_storage
        public string location { get; set; }
        public string purchase_sales_other { get; set; }
        public string type { get; set; }
        public int? contract_no { get; set; }
        public DateTime? contract_date { get; set; }
        public DateTime? end_date { get; set; }
        public string vendor_customer_id { get; set; }
        public string vendor_customer_name { get; set; }
        public string commodity_id { get; set; }
        public decimal? quantity { get; set; }
        public string email { get; set; }
        public string email_all { get; set; }
    }
}
