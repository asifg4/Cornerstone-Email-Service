using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace CornerstoneEmailService.Models
{
    public class ISCCDeclarationExpiredElevatorDto
    {
        public string id { get; set; }
        public string full_name { get; set; }
        public DateTime? last_sign_date { get; set; }
        public string added_by { get; set; }
        public int? DaysPastExpirey { get; set; }
        public int? del_elev_bu_py { get; set; }
        public int? del_elev_bu_cy { get; set; }
        public string dtn_contract_plc_id { get; set; }
        public string contract_location { get; set; }
        public string email { get; set; }
        public string email_all { get; set; }
    }
}
