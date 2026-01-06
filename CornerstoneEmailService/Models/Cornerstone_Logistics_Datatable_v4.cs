using OfficeOpenXml.FormulaParsing.ExpressionGraph;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace CornerstoneEmailService.Models
{
    public class Cornerstone_Logistics_Datatable_v4
    {
        public string logistics_id { get; set; }
        public string ship_week { get; set; }
        public DateTime? ship_date { get; set; }
        public string ship_day { get; set; }
        public string time { get; set; }
        public string unload_no { get; set; }
        public string destination { get; set; }
        public string ship_to { get; set; }
        public string branch { get; set; }
        public string commodity { get; set; }
        public string customer_id { get; set; }

        public string full_name { get; set; }
        public string freight_carrier_name { get; set; }
        public string freight_carrier_id { get; set; }
        public string origin_full_name { get; set; }
        public string iscc_customer { get; set; }
        public string CarrierFullName { get; set; }
        public string vehicle_id { get; set; }
        public string origin_reference_code { get; set; }
        public decimal? ticket_no { get; set; }
        public decimal? ticket_percentage_split { get; set; }
        public double? unload_sell_quantity { get; set; }
        public DateTime? unload_date { get; set; }
        public string qe_status_description { get; set; }
        public string ticket_origin { get; set; }
        public string shipment_status { get; set; }
        public string comments { get; set; }
        public string added_by { get; set; }
        public DateTime? date_added { get; set; }
        public string modified_by { get; set; }
        public DateTime? date_modified { get; set; }
        public string rate { get; set; }
        public string cost_category_code { get; set; }
        public string destination_full_name { get; set; }
        public string ship_to_full_name { get; set; }
        public string to_emails { get; set; }
        public string check1 { get; set; }
        public string check2 { get; set; }
        public int? duplicate { get; set; }
    }
}
