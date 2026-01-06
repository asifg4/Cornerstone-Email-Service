using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace CornerstoneEmailService.Models
{
    public class CustomerShippingToGreenfieldNotSignedUpForISCCDTO
    {
        public string location_id { get; set; }
        public string location { get; set; }
        public string origin_id { get; set; }
        public string origin_full_name { get; set; }
        public double? del_gf_this_month { get; set; }
        public double? del_gf_py { get; set; }
        public double? del_gf_py1 { get; set; }
        public string note { get; set; }
        public string iscc_customer { get; set; }
        public string interested_in_iscc { get; set; }
        public string interested_iscc_reason { get; set; }
        public string iscc_declaration_assigned_to { get; set; }
        public string issc_tracking_status { get; set; }
        public string iscc_last_action_by { get; set; }
        public int? total_notes { get; set; }
        public int? total_days_ago { get; set; }
        public string last_iscc_note { get; set; }
        public DateTime? last_iscc_note_date_added { get; set; }
        public string email { get; set; }
        public string email_all { get; set; }
    }
}
