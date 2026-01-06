using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace CornerstoneEmailService.Models
{
    public class Iscc_Cert_Customer_With_No_Attachment_Dto
    {
            public int Id { get; set; }
            public string iscc_cert_id { get; set; }
            public string name_and_address_id { get; set; }
            public string full_name { get; set; }
            public DateTime? cert_date { get; set; }
            public DateTime? sign_date { get; set; }
            public DateTime? first_ticket_date { get; set; }
            public DateTime? date_added { get; set; }
            public string added_by { get; set; }
            public string signed_by { get; set; }
            public string description { get; set; }
            public int? crop_year { get; set; }
            public string iscc_premium_paid { get; set; }
            public DateTime? payment_date { get; set; }
            public string payment_flag { get; set; }
            public int? bushels { get; set; }
            public string notes { get; set; }
            public string crop_inputs_entered { get; set; }
            public int? document_id { get; set; }
            public string original_file_name { get; set; }
            public string file_title { get; set; }
            public string iscc_payment { get; set; }
            public int? expiry_flag { get; set; }
            public int? hide_delete { get; set; }
            public string contract_location { get; set; }
            public string email { get; set; }
            public string display_name { get; set; }
    }
}
