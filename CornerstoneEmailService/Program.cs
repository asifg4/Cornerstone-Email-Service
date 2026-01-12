using Dapper;
using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.IO;
using System.Linq;
using System.Text;
using System.Configuration;
using CornerstoneEmailService.Models;
using System.Net.Mail;
using OfficeOpenXml.FormulaParsing.Excel.Functions.Text;
using System.Reflection;
using OfficeOpenXml;
using System.ComponentModel;
using System.Globalization;
using OfficeOpenXml.FormulaParsing.Excel.Functions.DateTime;
using System.Drawing;

namespace CornerstoneEmailService
{
    internal class Program
    {
        public static StringBuilder sb = new StringBuilder();
        static void Main(string[] args)
        {
            var connectionString = ConfigurationManager.AppSettings["connectionString"]; // .ConfigurationManager.AppSettings["IP"];
            sb = new StringBuilder();
            OnLogging("Start Service");

            var _serviceType = ConfigurationManager.AppSettings["ServiceType"];

            //RunIsccCustomerWithNoAttachments(connectionString);

            if (_serviceType == "1")
                RunService(connectionString);


            if (_serviceType == "2")
                RunCheckOverdueContractService(connectionString);

            if (_serviceType == "3")
            {
                RunMissingGPSCustomerPriority1(connectionString);
                RunMissingGPSCustomerPriority2(connectionString);
            }

            if (_serviceType == "4")
                RunIsccCustomerWithNoAttachments(connectionString);

            if (_serviceType == "5")
                RunCurrentWeekLogisticsWithAttachments(connectionString);

            if (_serviceType == "6")
                RunDailyLogisticsWithAttachments(connectionString);

            OnLogging("End Service");

            var logToEmails = ConfigurationManager.AppSettings["SendEmailServiceFinalLogToEmails"];
            if (!string.IsNullOrWhiteSpace(logToEmails))
            {
                var subject = "Email Ticket Service Log";
                var body = sb.ToString();
                SendLogEmail(logToEmails, subject, body);
            }
            SaveLog(sb.ToString());
        }

        private static void RunService(string connectionString)
        {
            //RunMissingGradeTicketService(connectionString we're not using this service anymore); 
            //OnLogging("------------------------------------------------------------------");

            RunUnAppliedDirectTicketService(connectionString);
            OnLogging("------------------------------------------------------------------");
            RunUnAppliedInTicketService(connectionString);
            OnLogging("------------------------------------------------------------------");
            Run1049AND1063UnAppliedTicketService(connectionString);
            OnLogging("------------------------------------------------------------------");
            RunRejectedTicketService(connectionString);
            OnLogging("------------------------------------------------------------------");
            RunAgedUnappliedOutTicketService(connectionString);
            OnLogging("------------------------------------------------------------------");
            RunLogisticsMasterScheduleService(connectionString);
            OnLogging("------------------------------------------------------------------");
            RunLogisticsMasterScheduleDuplicateService(connectionString);
            OnLogging("------------------------------------------------------------------");
            RunTopupTicketService(connectionString);
            //OnLogging("------------------------------------------------------------------");
            //RunUnAppliedOutTicketService(connectionString);
            OnLogging("------------------------------------------------------------------");
            RunUnAppliedInTicketGradeService(connectionString);
            OnLogging("------------------------------------------------------------------");
            RunNegativeStorageService(connectionString);
            OnLogging("------------------------------------------------------------------");
            RunExessiveShrinkService(connectionString);

            if (DateTime.Now.Hour == 8)
            {
                OnLogging("------------------------------------------------------------------");
                RunUnAppliedOutTicketService(connectionString);
                //   RunCheckOverdueContractService(connectionString);
            }

            if (DateTime.Now.DayOfWeek == DayOfWeek.Tuesday && DateTime.Now.Hour == 8) // this service will run on every Tuesday at 8 am
            {
                OnLogging("------------------------------------------------------------------");
                RunISCCDeclarationExpiredDeliveredElevator(connectionString);
                OnLogging("------------------------------------------------------------------");
                RunCustomerShippingToGreenfieldNotSignedUpForISCC(connectionString);
            }

        }


        #region Services

        private static void RunMissingGradeTicketService(string conn)
        {
            // we're not using this service anymore,
            OnLogging("Start RunMissingGradeTicketService");
            try
            {
                var query = "EXEC check_service_get_missing_grade_tickets";
                OnLogging("Start Pulling data from DB using below query");
                OnLogging(query);
                var rawData = getData(conn);
                OnLogging("End Pulling data from DB - " + rawData.Count + " rows");
                var groupedData = rawData.GroupBy(g => g.email).Select(s => new
                {
                    Email = s.Key,
                    TicketList = s.ToList(),
                    Tickets = string.Join(",", s.Select(ss => ss.scale_ticket_id).ToList())
                }).ToList().Where(w => !string.IsNullOrWhiteSpace(w.Email)).ToList();
                OnLogging("Information: pulls " + rawData.Count + " rows but after group by email total rows are " + groupedData.Count);

                var emailSubject = ConfigurationManager.AppSettings["EmailSubject"];
                var goLive = ConfigurationManager.AppSettings["GoLive"];
                var toEmails = ConfigurationManager.AppSettings["toEmails"];
                OnLogging("start Sending Emails");

                foreach (var item in groupedData)
                {
                    var emailTo = goLive == "0" ? toEmails : item.Email;
                    OnLogging("sending email to: " + emailTo);
                    var emailBody = ConfigurationManager.AppSettings["EmailBody"];

                    //emailBody = "<div>" + emailBody.Replace("##Tickets##", item.Tickets).Replace("###Location#", "").Replace("##newLine##", Environment.NewLine) + "</div>";
                    emailBody = "<div>" + emailBody + "</div>";

                    var ticketString = @"<br /><table style='width:50%;border: 1px solid black; border-collapse: collapse;text-align:center'>
                                      <tr>
  	                                    <th style='border: 1px solid black; border-collapse: collapse'>Ticket</th>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Location</th> 
                                        <th style='border: 1px solid black; border-collapse: collapse'>Commodity</th> 
                                        <th style='border: 1px solid black; border-collapse: collapse'>Add Date</th> 
                                      </tr>";
                    foreach (var tl in item.TicketList)
                        ticketString += "<tr>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.scale_ticket_id + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.intended_location_short_name + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.commodity_id + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + (tl.add_date.HasValue ? tl.add_date.Value.ToString("yyyy-MM-dd") : "") + "</td>" +
                            "</tr>";
                    ticketString += "</table>";

                    emailBody = emailBody + Environment.NewLine + ticketString;

                    var emResponse = SendEmail(emailTo, emailSubject, emailBody);
                    if (emResponse)
                        OnLogging("Email sent successfully");
                    else
                        OnLogging("Email not sent");
                }
                OnLogging("End Sending Email");
            }
            catch (Exception ex)
            {
                OnLogging("EXCEPTION: ERROR MESSAGE: " + ex.Message + " STACK TRACE: " + ex.StackTrace);
            }

            OnLogging("End RunMissingGradeTicketService");
        }

        private static void RunUnAppliedDirectTicketService(string conn)
        {
            OnLogging("Start RunUnAppliedDirectTicketService");
            try
            {
                var query = "EXEC check_service_get_unapplied_direct_tickets ";
                OnLogging("Start Pulling data from DB using below query");
                OnLogging(query);
                var rawData = getUnappliedDirectTickets(conn);
                OnLogging("End Pulling data from DB - " + rawData.Count + " rows");

                var groupedData = rawData.GroupBy(g => g.email).Select(s => new
                {
                    Email = s.Key,
                    TicketList = s.ToList(),
                    Tickets = string.Join(",", s.Select(ss => ss.scale_ticket_id).ToList())
                }).ToList().Where(w => !string.IsNullOrWhiteSpace(w.Email)).ToList();

                var groupedDataAllTickets = rawData.GroupBy(g => g.email_all).Select(s => new
                {
                    Email = s.Key,
                    TicketList = s.ToList(),
                    Tickets = string.Join(",", s.Select(ss => ss.scale_ticket_id).ToList())
                }).ToList().Where(w => !string.IsNullOrWhiteSpace(w.Email)).ToList();

                var finalList = groupedData.Concat(groupedDataAllTickets);

                OnLogging("Information: pulls " + rawData.Count + " rows but after group by email total rows are Branch Wise: " + groupedData.Count + ", Grouped Data (GLG) rows: " + groupedDataAllTickets.Count);

                var emailSubject = ConfigurationManager.AppSettings["UnappliedDirectTicketSubject"];

                OnLogging("start Sending Emails");

                foreach (var item in finalList)
                {
                    var emailTo = item.Email;
                    OnLogging("Total Tickets: " + item.TicketList.Count + ", Sending to: " + emailTo);
                    var emailBody = ConfigurationManager.AppSettings["UnappliedDirectTicketBody"];
                    //emailBody = "<div>" + emailBody.Replace("##Tickets##", item.Tickets).Replace("###Location#", "").Replace("##newLine##", Environment.NewLine) + "</div>";
                    emailBody = "<div>" + emailBody + "</div>";

                    var ticketString = @"<br /><table style='width:60%;border: 1px solid black; border-collapse: collapse;text-align:center'>
                                      <tr>
  	                                    <th style='border: 1px solid black; border-collapse: collapse'>Ticket</th>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Location</th> 
                                        <th style='border: 1px solid black; border-collapse: collapse'>Commodity</th> 
                                        <th style='border: 1px solid black; border-collapse: collapse'>Unapplied Qty</th> 
                                        <th style='border: 1px solid black; border-collapse: collapse'>Destination Id</th>   
                                        <th style='border: 1px solid black; border-collapse: collapse'>Destination</th>   
                                        <th style='border: 1px solid black; border-collapse: collapse'>Add Date</th> 
                                      </tr>";
                    foreach (var tl in item.TicketList)
                        ticketString += "<tr>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.scale_ticket_id + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.intended_location_short_name + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.commodity_id + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.unapplied_quantity + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.destination_id + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.destination_short_name + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + (tl.add_date.HasValue ? tl.add_date.Value.ToString("yyyy-MM-dd") : "") + "</td>" +
                            "</tr>";
                    ticketString += "</table>" +
                        "<br /><br /><br />The purpose of the <strong>‘Unapplied Direct Tickets’</strong> email is: <br /><strong>For Branches:</strong><ul><li>Quickly identify any missed unapplied producer relationships or partial balances that need to be applied to contracts.<li>Ensure all grain is either applied, paid out, or sold at the time of application.</li></li></ul><strong>For Head Office:</strong><ul><li>Achieve the same objectives as the branches.</li><li>Additionally, receive notifications if a branch has outturn information on a load, allowing head office to follow up and apply the outturn in a timely manner if applicable.</li></ul>";

                    emailBody = emailBody + Environment.NewLine + ticketString;

                    var emResponse = SendEmail(emailTo, emailSubject, emailBody);
                    if (emResponse)
                        OnLogging("Email sent successfully");
                    else
                        OnLogging("Email not sent");
                }
                OnLogging("End Sending Email");
            }
            catch (Exception ex)
            {
                OnLogging("EXCEPTION: ERROR MESSAGE: " + ex.Message + " STACK TRACE: " + ex.StackTrace);
            }

            OnLogging("End RunUnAppliedDirectTicketService");
        }

        private static void RunUnAppliedInTicketService(string conn)
        {
            OnLogging("Start RunUnAppliedInTicketService");
            try
            {
                var query = "EXEC check_service_get_unapplied_in_tickets";
                OnLogging("Start Pulling data from DB using below query");
                OnLogging(query);
                var rawData = getUnappliedInTickets(conn);
                OnLogging("End Pulling data from DB - " + rawData.Count + " rows");

                var groupedData = rawData.GroupBy(g => g.email).Select(s => new
                {
                    Email = s.Key,
                    TicketList = s.ToList(),
                    Tickets = string.Join(",", s.Select(ss => ss.scale_ticket_id).ToList())
                }).ToList().Where(w => !string.IsNullOrWhiteSpace(w.Email)).ToList();

                var groupedDataAllTickets = rawData.GroupBy(g => g.email_all).Select(s => new
                {
                    Email = s.Key,
                    TicketList = s.ToList(),
                    Tickets = string.Join(",", s.Select(ss => ss.scale_ticket_id).ToList())
                }).ToList().Where(w => !string.IsNullOrWhiteSpace(w.Email)).ToList();

                var finalList = groupedData.Concat(groupedDataAllTickets);

                OnLogging("Information: pulls " + rawData.Count + " rows but after group by email total rows are Branch Wise: " + groupedData.Count + ", Grouped Data (GLG) rows: " + groupedDataAllTickets.Count);

                var emailSubject = ConfigurationManager.AppSettings["UnappliedInTicketSubject"];

                OnLogging("start Sending Emails");

                foreach (var item in finalList)
                {
                    var emailTo = item.Email;
                    OnLogging("Total Tickets: " + item.TicketList.Count + ", Sending to: " + emailTo);
                    var emailBody = ConfigurationManager.AppSettings["UnappliedInTicketBody"];
                    //emailBody = "<div>" + emailBody.Replace("##Tickets##", item.Tickets).Replace("###Location#", "").Replace("##newLine##", Environment.NewLine) + "</div>";
                    emailBody = "<div>" + emailBody + "</div>";

                    var ticketString = @"<br /><table style='width:50%;border: 1px solid black; border-collapse: collapse;text-align:center'>
                                      <tr>
  	                                    <th style='border: 1px solid black; border-collapse: collapse'>Ticket</th>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Location</th> 
                                        <th style='border: 1px solid black; border-collapse: collapse'>Unapplied Quantity</th>  
                                        <th style='border: 1px solid black; border-collapse: collapse'>Commodity</th>  
                                        <th style='border: 1px solid black; border-collapse: collapse'>Add Date</th>  
                                      </tr>";
                    foreach (var tl in item.TicketList)
                        ticketString += "<tr>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.scale_ticket_id + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.intended_location_short_name + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.unapplied_quantity + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.commodity_id + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + (tl.add_date.HasValue ? tl.add_date.Value.ToString("yyyy-MM-dd") : "") + "</td>" +
                            "</tr>";
                    ticketString += "</table>" +
                        "<br /><br />The purpose of the <strong>‘Unapplied Elevator Tickets’ </strong>email is:<br /><strong>For Branches:</strong><ul><li>Quickly identify</li></ul><ul><ul><li>any missed unapplied producer relationships or partial balances that need to be applied to a contract.</li><li>any missing weights, numerical grades or grading factor that need to be completed to allow the ticket to be applied.</li><li>any new accounts or relationships that need to be followed up (either completed by head office or ticket updated with new account information).</li><li>any ‘glitches’ with Agtech.</li></ul></ul>";

                    emailBody = emailBody + Environment.NewLine + ticketString;

                    var emResponse = SendEmail(emailTo, emailSubject, emailBody);
                    if (emResponse)
                        OnLogging("Email sent successfully");
                    else
                        OnLogging("Email not sent");
                }
                OnLogging("End Sending Email");
            }
            catch (Exception ex)
            {
                OnLogging("EXCEPTION: ERROR MESSAGE: " + ex.Message + " STACK TRACE: " + ex.StackTrace);
            }

            OnLogging("End RunUnAppliedInTicketService");
        }

        private static void Run1049AND1063UnAppliedTicketService(string conn)
        {
            OnLogging("Start Run1049AND1063UnAppliedTicketService");
            try
            {
                var query = "EXEC check_service_get_tickets_agris_gmk";
                OnLogging("Start Pulling data from DB using below query");
                OnLogging(query);
                var rawData = get1049AND1063UnappliedTickets(conn);
                OnLogging("End Pulling data from DB -  " + rawData.Count + " rows");

                var groupedData = rawData.GroupBy(g => g.email).Select(s => new
                {
                    Email = s.Key,
                    TicketList = s.ToList(),
                    Tickets = string.Join(",", s.Select(ss => ss.scale_ticket_id).ToList())
                }).ToList().Where(w => !string.IsNullOrWhiteSpace(w.Email)).ToList();

                var groupedDataAllTickets = rawData.GroupBy(g => g.email_all).Select(s => new
                {
                    Email = s.Key,
                    TicketList = s.ToList(),
                    Tickets = string.Join(",", s.Select(ss => ss.scale_ticket_id).ToList())
                }).ToList().Where(w => !string.IsNullOrWhiteSpace(w.Email)).ToList();

                var finalList = groupedData.Concat(groupedDataAllTickets);

                OnLogging("Information: pulls " + rawData.Count + " rows but after group by email total rows are Branch Wise: " + groupedData.Count + ", Grouped Data (GLG) rows: " + groupedDataAllTickets.Count);

                var emailSubject = ConfigurationManager.AppSettings["1049AND1063UnappliedTicketSubject"];

                OnLogging("start Sending Emails");

                foreach (var item in finalList)
                {
                    var emailTo = item.Email;
                    OnLogging("Total Tickets: " + item.TicketList.Count + ", Sending to: " + emailTo);
                    var emailBody = ConfigurationManager.AppSettings["1049AND1063UnappliedTicketBody"];
                    //emailBody = "<div>" + emailBody.Replace("##Tickets##", item.Tickets).Replace("###Location#", "").Replace("##newLine##", Environment.NewLine) + "</div>";
                    emailBody = "<div>" + emailBody + "</div>";

                    var ticketString = @"<br /><table style='width:30%;border: 1px solid black; border-collapse: collapse;text-align:center'>
                                      <tr>
  	                                    <th style='border: 1px solid black; border-collapse: collapse'>Ticket</th>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Location</th> 
                                        <th style='border: 1px solid black; border-collapse: collapse'>Commodity</th> 
                                        <th style='border: 1px solid black; border-collapse: collapse'>Add Date</th> 
                                      </tr>";
                    foreach (var tl in item.TicketList)
                        ticketString += "<tr>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.scale_ticket_id + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.intended_location_short_name + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.commodity_id + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + (tl.add_date.HasValue ? tl.add_date.Value.ToString("yyyy-MM-dd") : "") + "</td>" +
                            "</tr>";
                    ticketString += "</table>";

                    emailBody = emailBody + Environment.NewLine + ticketString;

                    var emResponse = SendEmail(emailTo, emailSubject, emailBody);
                    if (emResponse)
                        OnLogging("Email sent successfully");
                    else
                        OnLogging("Email not sent");
                }
                OnLogging("End Sending Email");
            }
            catch (Exception ex)
            {
                OnLogging("EXCEPTION: ERROR MESSAGE: " + ex.Message + " STACK TRACE: " + ex.StackTrace);
            }

            OnLogging("End Run1049AND1063UnAppliedTicketService");
        }

        private static void RunRejectedTicketService(string conn)
        {
            OnLogging("Start RunRejectedTicketService");
            try
            {
                var query = "EXEC check_service_get_rejected_tickets";
                OnLogging("Start Pulling data from DB using below query");
                OnLogging(query);
                var rawData = getRejectedTickets(conn);
                OnLogging("End Pulling data from DB - " + rawData.Count + " rows");

                var groupedData = rawData.GroupBy(g => g.email).Select(s => new
                {
                    Email = s.Key,
                    TicketList = s.ToList(),
                    Tickets = string.Join(",", s.Select(ss => ss.scale_ticket_id).ToList())
                }).ToList().Where(w => !string.IsNullOrWhiteSpace(w.Email)).ToList();

                var groupedDataAllTickets = rawData.GroupBy(g => g.email_all).Select(s => new
                {
                    Email = s.Key,
                    TicketList = s.ToList(),
                    Tickets = string.Join(",", s.Select(ss => ss.scale_ticket_id).ToList())
                }).ToList().Where(w => !string.IsNullOrWhiteSpace(w.Email)).ToList();

                var finalList = groupedData.Concat(groupedDataAllTickets);

                OnLogging("Information: pulls " + rawData.Count + " rows but after group by email total rows are Branch Wise: " + groupedData.Count + ", Grouped Data (GLG) rows: " + groupedDataAllTickets.Count);

                var emailSubject = ConfigurationManager.AppSettings["RejectedTicketSubject"];

                OnLogging("start Sending Emails");

                foreach (var item in finalList)
                {
                    var emailTo = item.Email;
                    OnLogging("Total Tickets: " + item.TicketList.Count + ", Sending to: " + emailTo);
                    var emailBody = ConfigurationManager.AppSettings["RejectedTicketBody"];
                    //emailBody = "<div>" + emailBody.Replace("##Tickets##", item.Tickets).Replace("###Location#", "").Replace("##newLine##", Environment.NewLine) + "</div>";
                    emailBody = "<div>" + emailBody + "</div>";

                    var ticketString = @"<br /><table style='width:30%;border: 1px solid black; border-collapse: collapse;text-align:center'>
                                      <tr>
  	                                    <th style='border: 1px solid black; border-collapse: collapse'>Ticket</th>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Location</th>   
                                        <th style='border: 1px solid black; border-collapse: collapse'>Commodity</th>   
                                        <th style='border: 1px solid black; border-collapse: collapse'>Add Date</th>   
                                      </tr>";
                    foreach (var tl in item.TicketList)
                        ticketString += "<tr>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.scale_ticket_id + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.intended_location_short_name + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.commodity_id + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + (tl.add_date.HasValue ? tl.add_date.Value.ToString("yyyy-MM-dd") : "") + "</td>" +
                            "</tr>";
                    ticketString += "</table>";

                    emailBody = emailBody + Environment.NewLine + ticketString;

                    var emResponse = SendEmail(emailTo, emailSubject, emailBody);
                    if (emResponse)
                        OnLogging("Email sent successfully");
                    else
                        OnLogging("Email not sent");
                }
                OnLogging("End Sending Email");
            }
            catch (Exception ex)
            {
                OnLogging("EXCEPTION: ERROR MESSAGE: " + ex.Message + " STACK TRACE: " + ex.StackTrace);
            }

            OnLogging("End RunRejectedTicketService");
        }

        private static void RunAgedUnappliedOutTicketService(string conn)
        {
            OnLogging("Start RunAgedUnappliedOutTicketService");
            try
            {
                var query = "EXEC check_service_get_aged_unapplied_out_tickets";
                OnLogging("Start Pulling data from DB using below query");
                OnLogging(query);
                var rawData = getAgedUnappliedOutContracts(conn);
                OnLogging("End Pulling data from DB - " + rawData.Count + " rows");


                var groupedData = rawData.GroupBy(g => g.email).Select(s => new
                {
                    Email = s.Key,
                    TicketList = s.ToList(),
                    Tickets = string.Join(",", s.Select(ss => ss.scale_ticket_id).ToList())
                }).ToList().Where(w => !string.IsNullOrWhiteSpace(w.Email)).ToList();

                var groupedDataAllTickets = rawData.GroupBy(g => g.email_all).Select(s => new
                {
                    Email = s.Key,
                    TicketList = s.ToList(),
                    Tickets = string.Join(",", s.Select(ss => ss.scale_ticket_id).ToList())
                }).ToList().Where(w => !string.IsNullOrWhiteSpace(w.Email)).ToList();

                var finalList = groupedData.Concat(groupedDataAllTickets);

                OnLogging("Information: pulls " + rawData.Count + " rows but after group by email total rows are Branch Wise: " + groupedData.Count + ", Grouped Data (GLG) rows: " + groupedDataAllTickets.Count);


                var emailSubject = ConfigurationManager.AppSettings["AgedUnappliedOutTicketSubject"];

                OnLogging("start Sending Emails");

                foreach (var item in finalList)
                {
                    var emailTo = item.Email;
                    OnLogging("Total Tickets: " + item.TicketList.Count + ", Sending to: " + emailTo);
                    var emailBody = ConfigurationManager.AppSettings["AgedUnappliedOutTicketBody"];
                    //emailBody = "<div>" + emailBody.Replace("##Tickets##", item.Tickets).Replace("###Location#", "").Replace("##newLine##", Environment.NewLine) + "</div>";
                    emailBody = "<div>" + emailBody + "</div>";

                    var ticketString = @"<br /><table style='width:100%;border: 1px solid black; border-collapse: collapse;text-align:center'>
                                      <tr>
  	                                    <th style='border: 1px solid black; border-collapse: collapse'>Ticket</th>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Location</th>   
                                        <th style='border: 1px solid black; border-collapse: collapse'>Commodity Id</th>   
                                        <th style='border: 1px solid black; border-collapse: collapse'>Unapplied Qty</th>   
                                        <th style='border: 1px solid black; border-collapse: collapse'>Destination Id</th>   
                                        <th style='border: 1px solid black; border-collapse: collapse'>Destination</th>   
                                        <th style='border: 1px solid black; border-collapse: collapse'>Add Date</th>   
                                      </tr>";
                    foreach (var tl in item.TicketList)
                        ticketString += "<tr>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.scale_ticket_id + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.Ship_From_short_name + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.commodity_id + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.unapplied_quantity + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.destination_id + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.destination_short_name + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + (tl.add_date.HasValue ? tl.add_date.Value.ToString("yyyy-MM-dd") : "") + "</td>" +
                            "</tr>";
                    ticketString += "</table>";

                    emailBody = emailBody + Environment.NewLine + ticketString;

                    var emResponse = SendEmail(emailTo, emailSubject, emailBody);
                    if (emResponse)
                        OnLogging("Email sent successfully");
                    else
                        OnLogging("Email not sent");
                }
                OnLogging("End Sending Email");
            }
            catch (Exception ex)
            {
                OnLogging("EXCEPTION: ERROR MESSAGE: " + ex.Message + " STACK TRACE: " + ex.StackTrace);
            }

            OnLogging("End RunAgedUnappliedOutTicketService");
        }

        private static void RunCheckOverdueContractService(string conn)
        {
            OnLogging("Start RunCheckOverdueContractService");
            try
            {
                var query = "EXEC check_service_overdue_contracts";
                OnLogging("Start Pulling data from DB using below query");
                OnLogging(query);
                var rawData = getCheckServiceOverdueContracts(conn);
                OnLogging("End Pulling data from DB - " + rawData.Count + " rows");


                var groupedData = rawData.GroupBy(g => g.email).Select(s => new
                {
                    Email = s.Key,
                    TicketList = s.ToList(),
                }).ToList().Where(w => !string.IsNullOrWhiteSpace(w.Email)).ToList();

                var groupedDataAllTickets = rawData.GroupBy(g => g.email_all).Select(s => new
                {
                    Email = s.Key,
                    TicketList = s.ToList(),
                }).ToList().Where(w => !string.IsNullOrWhiteSpace(w.Email)).ToList();

                var finalList = groupedData.Concat(groupedDataAllTickets);

                OnLogging("Information: pulls " + rawData.Count + " rows but after group by email total rows are Branch Wise: " + groupedData.Count + ", Grouped Data (GLG) rows: " + groupedDataAllTickets.Count);

                var emailSubject = ConfigurationManager.AppSettings["CheckOverdueContractSubject"];

                OnLogging("start Sending Emails");

                foreach (var item in finalList)
                {
                    var emailTo = item.Email;
                    OnLogging("Total Tickets: " + item.TicketList.Count + ", Sending to: " + emailTo);
                    var emailBody = ConfigurationManager.AppSettings["CheckOverdueContractBody"];
                    //emailBody = "<div>" + emailBody.Replace("##Tickets##", item.Tickets).Replace("###Location#", "").Replace("##newLine##", Environment.NewLine) + "</div>";
                    emailBody = "<div>" + emailBody + "</div>";

                    var ticketString = @"<br /><table style='width:100%;border: 1px solid black; border-collapse: collapse;text-align:center'>
                                      <tr>
  	                                    <th style='border: 1px solid black; border-collapse: collapse'>Customer Id</th>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Customer Name</th>   
                                        <th style='border: 1px solid black; border-collapse: collapse'>Contract #</th>   
                                        <th style='border: 1px solid black; border-collapse: collapse'>End Date</th>   
                                        <th style='border: 1px solid black; border-collapse: collapse'>Location</th>   
                                        <th style='border: 1px solid black; border-collapse: collapse'>Commodity Id</th>   
                                        <th style='border: 1px solid black; border-collapse: collapse'>Balance</th>   
                                        <th style='border: 1px solid black; border-collapse: collapse'>Shipment Period</th>   
                                        <th style='border: 1px solid black; border-collapse: collapse'>Review Date</th>   
                                      </tr>";
                    foreach (var tl in item.TicketList)
                        ticketString += @"<tr>
                        <td style='border: 1px solid black; border-collapse: collapse'>" + tl.vendor_customer_id + "</td>" +
                        "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.vendor_customer_name + "</td>" +
                        "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.contract_no + "</td>" +
                        "<td style='border: 1px solid black; border-collapse: collapse'>" + (tl.end_date.HasValue ? tl.end_date.Value.ToString("yyyy-MM-dd") : "") + "</td>" +
                        "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.location + "</td>" +
                        "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.commodity_id + "</td>" +
                        "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.balance + "</td>" +
                        "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.shipment_period + "</td>" +
                        "<td style='border: 1px solid black; border-collapse: collapse'>" + (tl.review_date.HasValue ? tl.review_date.Value.ToString("yyyy-MM-dd") : "") + "</td>" +
                        "</tr>";
                    ticketString += "</table>";

                    emailBody = emailBody + Environment.NewLine + ticketString;

                    var emResponse = SendEmail(emailTo, emailSubject, emailBody);
                    if (emResponse)
                        OnLogging("Email sent successfully");
                    else
                        OnLogging("Email not sent");
                }
                OnLogging("End Sending Email");
            }
            catch (Exception ex)
            {
                OnLogging("EXCEPTION: ERROR MESSAGE: " + ex.Message + " STACK TRACE: " + ex.StackTrace);
            }

            OnLogging("End RunCheckOverdueContractService");
        }

        private static void RunLogisticsMasterScheduleService(string conn)
        {
            OnLogging("Start RunLogisticsMasterScheduleService");
            try
            {
                var query = "EXEC check_service_get_logistics_datatable";
                OnLogging("Start Pulling data from DB using below query");
                OnLogging(query);
                var rawData = getLogisticsMasterScheduleCheckFalseTickets(conn);
                OnLogging("End Pulling data from DB - " + rawData.Count + " rows");
                var groupedData = rawData.GroupBy(g => g.email).Select(s => new
                {
                    Email = s.Key,
                    TicketList = s.ToList(),
                }).ToList().Where(w => !string.IsNullOrWhiteSpace(w.Email)).ToList();

                var groupedDataAll = rawData.GroupBy(g => g.email_all).Select(s => new
                {
                    Email = s.Key,
                    TicketList = s.ToList(),
                }).ToList().Where(w => !string.IsNullOrWhiteSpace(w.Email)).ToList();

                var finalList = groupedData.Concat(groupedDataAll).ToList();

                OnLogging("Information: pulls " + rawData.Count + " rows but after group by email total rows are Branch Wise: " + groupedData.Count + ", Grouped Data (GLG) rows: " + groupedDataAll.Count);

                var emailSubject = ConfigurationManager.AppSettings["LogisticsMasterScheduleInputSubject"];

                OnLogging("start Sending Emails");

                foreach (var item in finalList)
                {
                    var emailTo = item.Email;
                    OnLogging("Total Tickets: " + item.TicketList.Count + ", Sending to: " + emailTo);
                    var emailBody = ConfigurationManager.AppSettings["LogisticsMasterScheduleInputBody"];
                    //emailBody = "<div>" + emailBody.Replace("##Tickets##", item.Tickets).Replace("###Location#", "").Replace("##newLine##", Environment.NewLine) + "</div>";
                    emailBody = "<div>" + emailBody + "</div>";

                    var ticketString = @"<br /><table style='width:100%;border: 1px solid black; border-collapse: collapse;text-align:center'>
                                      <tr>
  	                                    <th style='border: 1px solid black; border-collapse: collapse'>Ship Week</th>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Ship Date</th>   
                                        <th style='border: 1px solid black; border-collapse: collapse'>Unload #</th>   
                                        <th style='border: 1px solid black; border-collapse: collapse'>Destination</th>   
                                        <th style='border: 1px solid black; border-collapse: collapse'>Ship To</th>   
                                        <th style='border: 1px solid black; border-collapse: collapse'>Branch</th>                                           
                                        <th style='border: 1px solid black; border-collapse: collapse'>Commodity Id</th>                                           
                                        <th style='border: 1px solid black; border-collapse: collapse'>Ticket #</th>   
                                        <th style='border: 1px solid black; border-collapse: collapse'>Check 1</th>   
                                        <th style='border: 1px solid black; border-collapse: collapse'>Check 2</th>   
                                      </tr>";
                    foreach (var tl in item.TicketList)
                        ticketString += @"<tr>
                                 <td style='border: 1px solid black; border-collapse: collapse'>" + tl.ship_week + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + (tl.ship_date.HasValue ? tl.ship_date.Value.ToString("yyyy-MM-dd hh:mm:ss tt") : "") + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.unload_no + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.destination + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.ship_to + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.branch + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.commodity + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.ticket_no + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.check1 + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.check2 + "</td>" +
                            "</tr>";

                    ticketString += "</table>";

                    emailBody = emailBody + Environment.NewLine + ticketString;

                    var emResponse = SendEmail(emailTo, emailSubject, emailBody);
                    if (emResponse)
                        OnLogging("Email sent successfully");
                    else
                        OnLogging("Email not sent");
                }
                OnLogging("End Sending Email");
            }
            catch (Exception ex)
            {
                OnLogging("EXCEPTION: ERROR MESSAGE: " + ex.Message + " STACK TRACE: " + ex.StackTrace);
            }

            OnLogging("End RunLogisticsMasterScheduleService");
        }

        private static void RunLogisticsMasterScheduleDuplicateService(string conn)
        {
            OnLogging("Start RunLogisticsMasterScheduleDuplicateService");
            try
            {
                var query = "EXEC check_service_get_logistics_datatable_duplicate";
                OnLogging("Start Pulling data from DB using below query");
                OnLogging(query);
                var rawData = getLogisticsMasterScheduleDuplicateTickets(conn);
                OnLogging("End Pulling data from DB - " + rawData.Count + " rows");
                var groupedData = rawData.GroupBy(g => g.email).Select(s => new
                {
                    Email = s.Key,
                    TicketList = s.ToList(),
                }).ToList().Where(w => !string.IsNullOrWhiteSpace(w.Email)).ToList();

                var groupedDataAll =
                    rawData.GroupBy(g => g.email_all).Select(s => new
                    {
                        Email = s.Key,
                        TicketList = s.ToList(),
                    }).ToList().Where(w => !string.IsNullOrWhiteSpace(w.Email)).ToList();

                var finalList = groupedData.Concat(groupedDataAll).ToList();

                OnLogging("Information: pulls " + rawData.Count + " rows but after group by email total rows are Branch Wise: " + groupedData.Count + ", Grouped Data (GLG) rows: " + groupedDataAll.Count);

                var emailSubject = ConfigurationManager.AppSettings["LogisticsMasterScheduleDuplicateSubject"];

                OnLogging("start Sending Emails");

                foreach (var item in finalList)
                {
                    var emailTo = item.Email;
                    OnLogging("Total Tickets: " + item.TicketList.Count + ", Sending to: " + emailTo);
                    var emailBody = ConfigurationManager.AppSettings["LogisticsMasterScheduleDuplicateBody"];
                    //emailBody = "<div>" + emailBody.Replace("##Tickets##", item.Tickets).Replace("###Location#", "").Replace("##newLine##", Environment.NewLine) + "</div>";
                    emailBody = "<div>" + emailBody + "</div>";

                    var ticketString = @"<br /><table style='width:100%;border: 1px solid black; border-collapse: collapse;text-align:center'>
                                      <tr>
  	                                    <th style='border: 1px solid black; border-collapse: collapse'>Ship Week</th>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Ship Date</th>   
                                        <th style='border: 1px solid black; border-collapse: collapse'>Unload #</th>   
                                        <th style='border: 1px solid black; border-collapse: collapse'>Destination</th>   
                                        <th style='border: 1px solid black; border-collapse: collapse'>Ship To</th>   
                                        <th style='border: 1px solid black; border-collapse: collapse'>Branch</th>                                           
                                        <th style='border: 1px solid black; border-collapse: collapse'>Commodity Id</th>                                           
                                        <th style='border: 1px solid black; border-collapse: collapse'>Ticket #</th>   
                                        <th style='border: 1px solid black; border-collapse: collapse'>Check 1</th>   
                                        <th style='border: 1px solid black; border-collapse: collapse'>Check 2</th>   
                                        <th style='border: 1px solid black; border-collapse: collapse'>Duplicate</th>   
                                      </tr>";
                    foreach (var tl in item.TicketList)
                        ticketString += @"<tr style='color: red !important'>
                                <td style='border: 1px solid black; border-collapse: collapse'>" + tl.ship_week + "</td>" +
                        "<td style='border: 1px solid black; border-collapse: collapse'>" + (tl.ship_date.HasValue ? tl.ship_date.Value.ToString("yyyy-MM-dd hh:mm:ss tt") : "") + "</td>" +
                        "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.unload_no + "</td>" +
                        "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.destination + "</td>" +
                        "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.ship_to + "</td>" +
                        "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.branch + "</td>" +
                        "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.commodity + "</td>" +
                        "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.ticket_no + "</td>" +
                        "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.check1 + "</td>" +
                        "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.check2 + "</td>" +
                        "<td style='border: 1px solid black; border-collapse: collapse'>YES</td>" +
                        "</tr>";

                    ticketString += "</table>";

                    emailBody = emailBody + Environment.NewLine + ticketString;

                    var emResponse = SendEmail(emailTo, emailSubject, emailBody);
                    if (emResponse)
                        OnLogging("Email sent successfully");
                    else
                        OnLogging("Email not sent");
                }
                OnLogging("End Sending Email");
            }
            catch (Exception ex)
            {
                OnLogging("EXCEPTION: ERROR MESSAGE: " + ex.Message + " STACK TRACE: " + ex.StackTrace);
            }

            OnLogging("End RunLogisticsMasterScheduleDuplicateService");
        }

        private static void RunTopupTicketService(string conn)
        {
            OnLogging("Start RunTopupTicketService");
            try
            {
                var query = "EXEC check_service_get_topup_tickets";
                OnLogging("Start Pulling data from DB using below query");
                OnLogging(query);
                var rawData = getTopupTickets(conn);
                OnLogging("End Pulling data from DB - " + rawData.Count + " rows");

                //OnLogging("Information: pulls " + rawData.Count + " rows before empty email filter");
                //rawData = rawData.Where(x => !string.IsNullOrWhiteSpace(x.email)).ToList();
                //OnLogging("Information: pulls " + rawData.Count + " rows after empty email filter");

                var groupedData = rawData.GroupBy(g => g.email).Select(s => new
                {
                    Email = s.Key,
                    TicketList = s.ToList()
                }).ToList().Where(w => !string.IsNullOrWhiteSpace(w.Email)).ToList();

                var groupedDataAll =
                    rawData.GroupBy(g => g.email_all).Select(s => new
                    {
                        Email = s.Key,
                        TicketList = s.ToList(),
                    }).ToList().Where(w => !string.IsNullOrWhiteSpace(w.Email)).ToList();

                var finalList = groupedData.Concat(groupedDataAll).ToList();

                OnLogging("Information: pulls " + rawData.Count + " rows but after group by email total rows are Branch Wise: " + groupedData.Count + ", Grouped Data (GLG) rows: " + groupedDataAll.Count);

                var emailSubject = ConfigurationManager.AppSettings["TopupTicketSubject"];

                OnLogging("start Sending Emails");

                foreach (var item in finalList)
                {
                    var emailTo = item.Email;
                    OnLogging("Total Tickets: " + item.TicketList.Count + ", Sending to: " + emailTo);
                    var emailBody = ConfigurationManager.AppSettings["TopupTicketBody"];
                    //emailBody = "<div>" + emailBody.Replace("##Tickets##", item.Tickets).Replace("###Location#", "").Replace("##newLine##", Environment.NewLine) + "</div>";
                    emailBody = "<div>" + emailBody + "</div>";

                    var ticketString = @"<br /><table style='width:70%;border: 1px solid black; border-collapse: collapse;text-align:center'>
                                      <tr>
  	                                    <th style='border: 1px solid black; border-collapse: collapse'>Ticket</th>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Location</th>   
                                        <th style='border: 1px solid black; border-collapse: collapse'>Commodity</th>   
                                        <th style='border: 1px solid black; border-collapse: collapse'>Ticket Type</th>   
                                        <th style='border: 1px solid black; border-collapse: collapse'>Unapplied Qty</th>   
                                        <th style='border: 1px solid black; border-collapse: collapse'>Added By</th>   
                                      </tr>";
                    foreach (var tl in item.TicketList)
                        ticketString += "<tr>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.scale_ticket_id + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.intended_location_short_name + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.commodity_id + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.ticket_type + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.unapplied_quantity + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.add_by + "</td>" +
                            "</tr>";
                    ticketString += "</table>";

                    emailBody = emailBody + Environment.NewLine + ticketString;

                    var emResponse = SendEmail(emailTo, emailSubject, emailBody);
                    if (emResponse)
                        OnLogging("Email sent successfully");
                    else
                        OnLogging("Email not sent");
                }
                OnLogging("End Sending Email");
            }
            catch (Exception ex)
            {
                OnLogging("EXCEPTION: ERROR MESSAGE: " + ex.Message + " STACK TRACE: " + ex.StackTrace);
            }

            OnLogging("End RunTopupTicketService");
        }

        private static void RunUnAppliedOutTicketService(string conn)
        {
            OnLogging("Start RunUnAppliedOutTicketService");
            try
            {
                //var query = "EXEC check_service_get_unapplied_out_tickets";
                var query = "EXEC check_service_get_unapplied_out_tickets_grade_or_gross"; // replaced this proc by matthew on 2024-09-27
                OnLogging("Start Pulling data from DB using below query");
                OnLogging(query);
                var rawData = getUnappliedOutTickets(conn);
                OnLogging("End Pulling data from DB - " + rawData.Count + " rows");

                var groupedData = rawData.GroupBy(g => g.email).Select(s => new
                {
                    Email = s.Key,
                    TicketList = s.ToList(),
                    Tickets = string.Join(",", s.Select(ss => ss.scale_ticket_id).ToList())
                }).ToList().Where(w => !string.IsNullOrWhiteSpace(w.Email)).ToList();

                var groupedDataAllTickets = rawData.GroupBy(g => g.email_all).Select(s => new
                {
                    Email = s.Key,
                    TicketList = s.ToList(),
                    Tickets = string.Join(",", s.Select(ss => ss.scale_ticket_id).ToList())
                }).ToList().Where(w => !string.IsNullOrWhiteSpace(w.Email)).ToList();

                var finalList = groupedData.Concat(groupedDataAllTickets);

                OnLogging("Information: pulls " + rawData.Count + " rows but after group by email total rows are Branch Wise: " + groupedData.Count + ", Grouped Data (GLG) rows: " + groupedDataAllTickets.Count);

                var emailSubject = ConfigurationManager.AppSettings["UnappliedOutTicketSubject"];

                OnLogging("start Sending Emails");

                foreach (var item in finalList)
                {
                    var emailTo = item.Email;
                    OnLogging("Total Tickets: " + item.TicketList.Count + ", Sending to: " + emailTo);
                    var emailBody = ConfigurationManager.AppSettings["UnappliedOutTicketBody"];
                    //emailBody = "<div>" + emailBody.Replace("##Tickets##", item.Tickets).Replace("###Location#", "").Replace("##newLine##", Environment.NewLine) + "</div>";
                    emailBody = "<div>" + emailBody + "</div>";

                    var ticketString = @"<br /><table style='width:100%;border: 1px solid black; border-collapse: collapse;text-align:center'>
                                      <tr>
  	                                    <th style='border: 1px solid black; border-collapse: collapse'>Ticket</th>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Location</th>  
                                        <th style='border: 1px solid black; border-collapse: collapse'>Commodity</th>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Unapplied Quantity</th> 
                                        <th style='border: 1px solid black; border-collapse: collapse'>Destination Id</th> 
                                        <th style='border: 1px solid black; border-collapse: collapse'>Destination Name</th> 
                                        <th style='border: 1px solid black; border-collapse: collapse'>Gross Weight</th>  
                                        <th style='border: 1px solid black; border-collapse: collapse'>Grade</th>  
                                      </tr>";
                    foreach (var tl in item.TicketList)
                        ticketString += "<tr>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.scale_ticket_id + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.intended_location_short_name + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.commodity_id + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.unapplied_quantity + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.destination_id + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.destination_short_name + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.scale_ticket_gross_weight + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.grade + "</td>" +
                            "</tr>";
                    ticketString += "</table>";

                    emailBody = emailBody + Environment.NewLine + ticketString;

                    var emResponse = SendEmail(emailTo, emailSubject, emailBody);
                    if (emResponse)
                        OnLogging("Email sent successfully");
                    else
                        OnLogging("Email not sent");
                }
                OnLogging("End Sending Email");
            }
            catch (Exception ex)
            {
                OnLogging("EXCEPTION: ERROR MESSAGE: " + ex.Message + " STACK TRACE: " + ex.StackTrace);
            }

            OnLogging("End RunUnAppliedInTicketService");
        }

        private static void RunUnAppliedInTicketGradeService(string conn)
        {
            OnLogging("Start RunUnAppliedInTicketGradeService");
            try
            {
                //var query = "EXEC check_service_get_unapplied_in_tickets_grade";
                var query = "EXEC check_service_get_unapplied_in_tickets_grade_or_gross"; // replaced this proc by matthew on 2024-09-27
                OnLogging("Start Pulling data from DB using below query");
                OnLogging(query);
                var rawData = getUnappliedInicketsGrade(conn);
                OnLogging("End Pulling data from DB - " + rawData.Count + " rows");

                OnLogging("Information: pulls " + rawData.Count + " rows found.");

                var groupedData = rawData.GroupBy(g => g.email).Select(s => new
                {
                    Email = s.Key,
                    TicketList = s.ToList(),
                    Tickets = string.Join(",", s.Select(ss => ss.scale_ticket_id).ToList())
                }).ToList().Where(w => !string.IsNullOrWhiteSpace(w.Email)).ToList();

                var groupedDataAllTickets = rawData.GroupBy(g => g.email_all).Select(s => new
                {
                    Email = s.Key,
                    TicketList = s.ToList(),
                    Tickets = string.Join(",", s.Select(ss => ss.scale_ticket_id).ToList())
                }).ToList().Where(w => !string.IsNullOrWhiteSpace(w.Email)).ToList();

                var finalList = groupedData.Concat(groupedDataAllTickets);

                OnLogging("Information: pulls " + rawData.Count + " rows but after group by email total rows are Branch Wise: " + groupedData.Count + ", Grouped Data (GLG) rows: " + groupedDataAllTickets.Count);

                var emailSubject = ConfigurationManager.AppSettings["UnappliedInTicketGradeSubject"];

                OnLogging("start Sending Emails");

                foreach (var item in finalList)
                {
                    var emailTo = item.Email;
                    OnLogging("Total Tickets: " + item.TicketList.Count + ", Sending to: " + emailTo);
                    var emailBody = ConfigurationManager.AppSettings["UnappliedInTicketGradeBody"];
                    //emailBody = "<div>" + emailBody.Replace("##Tickets##", item.Tickets).Replace("###Location#", "").Replace("##newLine##", Environment.NewLine) + "</div>";
                    emailBody = "<div>" + emailBody + "</div>";

                    var ticketString = @"<br /><table style='width:100%;border: 1px solid black; border-collapse: collapse;text-align:center'>
                                      <tr>
  	                                    <th style='border: 1px solid black; border-collapse: collapse'>Ticket</th>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Location</th>  
                                        <th style='border: 1px solid black; border-collapse: collapse'>Commodity</th>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Unapplied Quantity</th> 
                                        <th style='border: 1px solid black; border-collapse: collapse'>Destination Id</th> 
                                        <th style='border: 1px solid black; border-collapse: collapse'>Destination Name</th> 
                                        <th style='border: 1px solid black; border-collapse: collapse'>Grade</th>  
                                      </tr>";
                    foreach (var tl in item.TicketList)
                        ticketString += "<tr>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.scale_ticket_id + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.intended_location_short_name + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.commodity_id + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.unapplied_quantity + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.destination_id + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.destination_short_name + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.grade + "</td>" +
                            "</tr>";
                    ticketString += "</table>";

                    emailBody = emailBody + Environment.NewLine + ticketString;

                    var emResponse = SendEmail(emailTo, emailSubject, emailBody);
                    if (emResponse)
                        OnLogging("Email sent successfully");
                    else
                        OnLogging("Email not sent");
                }
                OnLogging("End Sending Email");
            }
            catch (Exception ex)
            {
                OnLogging("EXCEPTION: ERROR MESSAGE: " + ex.Message + " STACK TRACE: " + ex.StackTrace);
            }

            OnLogging("End RunUnAppliedInTicketGradeService");
        }

        private static void RunNegativeStorageService(string conn)
        {
            OnLogging("Start RunNegativeStorageService");
            try
            {
                var query = "EXEC check_service_get_negative_storage";
                OnLogging("Start Pulling data from DB using below query");
                OnLogging(query);
                var rawData = getNegativeStorageTickets(conn);
                OnLogging("End Pulling data from DB - " + rawData.Count + " rows");

                var groupedData = rawData.GroupBy(g => g.email).Select(s => new
                {
                    Email = s.Key,
                    TicketList = s.ToList(),
                }).ToList().Where(w => !string.IsNullOrWhiteSpace(w.Email)).ToList();

                var groupedDataAllTickets = rawData.GroupBy(g => g.email_all).Select(s => new
                {
                    Email = s.Key,
                    TicketList = s.ToList(),
                }).ToList().Where(w => !string.IsNullOrWhiteSpace(w.Email)).ToList();

                var finalList = groupedData.Concat(groupedDataAllTickets);

                OnLogging("Information: pulls " + rawData.Count + " rows but after group by email total rows are Branch Wise: " + groupedData.Count + ", Grouped Data (GLG) rows: " + groupedDataAllTickets.Count);

                var emailSubject = ConfigurationManager.AppSettings["NegativeStorageSubject"];

                OnLogging("start Sending Emails");

                foreach (var item in finalList)
                {
                    var emailTo = item.Email;
                    OnLogging("Total Tickets: " + item.TicketList.Count + ", Sending to: " + emailTo);
                    var emailBody = ConfigurationManager.AppSettings["NegativeStorageBody"];
                    //emailBody = "<div>" + emailBody.Replace("##Tickets##", item.Tickets).Replace("###Location#", "").Replace("##newLine##", Environment.NewLine) + "</div>";
                    emailBody = "<div>" + emailBody + "</div>";

                    var ticketString = @"<br /><table style='width:100%;border: 1px solid black; border-collapse: collapse;text-align:center'>
                                      <tr>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Location</th>  
                                        <th style='border: 1px solid black; border-collapse: collapse'>Purchase Sale Other</th>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Type</th>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Contract No</th> 
                                        <th style='border: 1px solid black; border-collapse: collapse'>Contract Date</th> 
                                        <th style='border: 1px solid black; border-collapse: collapse'>End Date</th> 
                                        <th style='border: 1px solid black; border-collapse: collapse'>Customer Id</th>  
                                        <th style='border: 1px solid black; border-collapse: collapse'>Customer Name</th>  
                                        <th style='border: 1px solid black; border-collapse: collapse'>Commodity</th>  
                                        <th style='border: 1px solid black; border-collapse: collapse'>Quantity</th>  
                                      </tr>";
                    foreach (var tl in item.TicketList)
                        ticketString += "<tr>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.location + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.purchase_sales_other + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.type + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.contract_no + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + (tl.contract_date.HasValue ? tl.contract_date.Value.ToString("yyyy-MM-dd") : "") + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + (tl.end_date.HasValue ? tl.end_date.Value.ToString("yyyy-MM-dd") : "") + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.vendor_customer_id + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.vendor_customer_name + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.commodity_id + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.quantity + "</td>" +
                            "</tr>";
                    ticketString += "</table>";

                    emailBody = emailBody + Environment.NewLine + ticketString;

                    var emResponse = SendEmail(emailTo, emailSubject, emailBody);
                    if (emResponse)
                        OnLogging("Email sent successfully");
                    else
                        OnLogging("Email not sent");
                }
                OnLogging("End Sending Email");
            }
            catch (Exception ex)
            {
                OnLogging("EXCEPTION: ERROR MESSAGE: " + ex.Message + " STACK TRACE: " + ex.StackTrace);
            }

            OnLogging("End RunNegativeStorageService");
        }

        private static void RunExessiveShrinkService(string conn)
        {
            OnLogging("Start RunExessiveShrinkService");
            try
            {
                var query = "EXEC check_service_get_excessive_shrink";
                OnLogging("Start Pulling data from DB using below query");
                OnLogging(query);
                var rawData = getExessiveShrinkTickets(conn);
                OnLogging("End Pulling data from DB - " + rawData.Count + " rows");

                var groupedData = rawData.GroupBy(g => g.email).Select(s => new
                {
                    Email = s.Key,
                    TicketList = s.ToList(),
                    Tickets = string.Join(",", s.Select(ss => ss.scale_ticket_id).ToList())
                }).ToList().Where(w => !string.IsNullOrWhiteSpace(w.Email)).ToList();

                var groupedDataAllTickets = rawData.GroupBy(g => g.email_all).Select(s => new
                {
                    Email = s.Key,
                    TicketList = s.ToList(),
                    Tickets = string.Join(",", s.Select(ss => ss.scale_ticket_id).ToList())
                }).ToList().Where(w => !string.IsNullOrWhiteSpace(w.Email)).ToList();

                var finalList = groupedData.Concat(groupedDataAllTickets);

                OnLogging("Information: pulls " + rawData.Count + " rows but after group by email total rows are Branch Wise: " + groupedData.Count + ", Grouped Data (GLG) rows: " + groupedDataAllTickets.Count);

                var emailSubject = ConfigurationManager.AppSettings["ExessiveShrinkSubject"];

                OnLogging("start Sending Emails");

                foreach (var item in finalList)
                {
                    var emailTo = item.Email;
                    OnLogging("Total Tickets: " + item.TicketList.Count + ", Sending to: " + emailTo);
                    var emailBody = ConfigurationManager.AppSettings["ExessiveShrinkBody"];
                    //emailBody = "<div>" + emailBody.Replace("##Tickets##", item.Tickets).Replace("###Location#", "").Replace("##newLine##", Environment.NewLine) + "</div>";
                    emailBody = "<div>" + emailBody + "</div>";

                    var ticketString = @"<br /><table style='width:100%;border: 1px solid black; border-collapse: collapse;text-align:center'>
                                      <tr>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Location</th>  
                                        <th style='border: 1px solid black; border-collapse: collapse'>Ticket</th>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Ticket Date</th>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Customer Id</th>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Customer Name</th>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Commodity</th>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Applied Quantity</th> 
                                        <th style='border: 1px solid black; border-collapse: collapse'>Split Quantity</th> 
                                        <th style='border: 1px solid black; border-collapse: collapse'>Shrink Quantity</th> 
                                        <th style='border: 1px solid black; border-collapse: collapse'>Moisture</th> 
                                        <th style='border: 1px solid black; border-collapse: collapse'>DK CCFM</th> 
                                        <th style='border: 1px solid black; border-collapse: collapse'>Pricing Type</th>  
                                        <th style='border: 1px solid black; border-collapse: collapse'>Settlement Amount</th>  
                                      </tr>";
                    foreach (var tl in item.TicketList)
                        ticketString += "<tr>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.intended_location_short_name + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.scale_ticket_id + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + (tl.ticket_date.HasValue ? tl.ticket_date.Value.ToString("yyyy-MM-dd") : "") + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.vend_customer_no + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.vendor_full_name + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.commodity_id + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.applied_quantity + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.split_quantity + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.shrink_quantity + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.moisture + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.DK_CCFM + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.pricing_type_description + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.settlement_amount + "</td>" +
                            "</tr>";
                    ticketString += "</table>";

                    emailBody = emailBody + Environment.NewLine + ticketString;

                    var emResponse = SendEmail(emailTo, emailSubject, emailBody);
                    if (emResponse)
                        OnLogging("Email sent successfully");
                    else
                        OnLogging("Email not sent");
                }
                OnLogging("End Sending Email");
            }
            catch (Exception ex)
            {
                OnLogging("EXCEPTION: ERROR MESSAGE: " + ex.Message + " STACK TRACE: " + ex.StackTrace);
            }

            OnLogging("End RunExessiveShrinkService");
        }

        private static void RunISCCDeclarationExpiredDeliveredElevator(string conn)
        {
            OnLogging("Start RunISCCDeclarationExpiredDeliveredElevator");
            try
            {
                var query = "EXEC check_service_iscc_declaration_expired_delivered_elevator";
                OnLogging("Start Pulling data from DB using below query");
                OnLogging(query);
                var rawData = getISCCDeclarationExpiredDeliveredElevator(conn);
                OnLogging("End Pulling data from DB - " + rawData.Count + " rows");

                var groupedData = rawData.GroupBy(g => g.email).Select(s => new
                {
                    Email = s.Key,
                    TicketList = s.ToList(),
                }).ToList().Where(w => !string.IsNullOrWhiteSpace(w.Email)).ToList();

                var groupedDataAllTickets = rawData.GroupBy(g => g.email_all).Select(s => new
                {
                    Email = s.Key,
                    TicketList = s.ToList(),
                }).ToList().Where(w => !string.IsNullOrWhiteSpace(w.Email)).ToList();

                var finalList = groupedData.Concat(groupedDataAllTickets);

                OnLogging("Information: pulls " + rawData.Count + " rows but after group by email total rows are Branch Wise: " + groupedData.Count + ", Grouped Data (GLG) rows: " + groupedDataAllTickets.Count);

                var emailSubject = ConfigurationManager.AppSettings["ISCCDeclarationSubject"];

                OnLogging("start Sending Emails");

                foreach (var item in finalList)
                {
                    var emailTo = item.Email;
                    OnLogging("Total Tickets: " + item.TicketList.Count + ", Sending to: " + emailTo);
                    var emailBody = ConfigurationManager.AppSettings["ISCCDeclarationBody"];
                    //emailBody = "<div>" + emailBody.Replace("##Tickets##", item.Tickets).Replace("###Location#", "").Replace("##newLine##", Environment.NewLine) + "</div>";
                    emailBody = "<div>" + emailBody + "</div>";

                    var ticketString = $@"<br /><table style='width:100%;border: 1px solid black; border-collapse: collapse;text-align:center'>
                                      <tr>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Customer Id</th>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Customer Name</th>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Last Sign Date</th>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Added By</th>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Days Past Expiry</th> 
                                        <th style='border: 1px solid black; border-collapse: collapse'>Del Elev Bu Crop Year {(DateTime.Now.Year - 1)}</th> 
                                        <th style='border: 1px solid black; border-collapse: collapse'>Del Elev Bu Crop Year {(DateTime.Now.Year)}</th> 
                                        <th style='border: 1px solid black; border-collapse: collapse'>Location</th> 
                                      </tr>";
                    foreach (var tl in item.TicketList)
                        ticketString += "<tr>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.id + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.full_name + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + (tl.last_sign_date.HasValue ? tl.last_sign_date.Value.ToString("yyyy-MM-dd") : "") + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.added_by + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.DaysPastExpirey + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + (tl.del_elev_bu_py.HasValue ? tl.del_elev_bu_py.Value.ToString("#,##0") : "") + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + (tl.del_elev_bu_cy.HasValue ? tl.del_elev_bu_cy.Value.ToString("#,##0") : "") + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.contract_location + "</td>" +
                            "</tr>";
                    ticketString += "</table>";

                    emailBody = emailBody + Environment.NewLine + ticketString;

                    var emResponse = SendEmail(emailTo, emailSubject, emailBody);
                    if (emResponse)
                        OnLogging("Email sent successfully");
                    else
                        OnLogging("Email not sent");
                }
                OnLogging("End Sending Email");
            }
            catch (Exception ex)
            {
                OnLogging("EXCEPTION: ERROR MESSAGE: " + ex.Message + " STACK TRACE: " + ex.StackTrace);
            }

            OnLogging("End RunISCCDeclarationExpiredDeliveredElevator");
        }

        private static void RunCustomerShippingToGreenfieldNotSignedUpForISCC(string conn)
        {
            OnLogging("Start RunCustomerShippingToGreenfieldNotSignedUpForISCC");
            try
            {
                var query = "EXEC check_service_get_greenfield_shipping_non_iscc";
                OnLogging("Start Pulling data from DB using below query");
                OnLogging(query);
                var rawData = getCustomerShippingToGreenfieldNotSignedUpForISCC(conn);
                OnLogging("End Pulling data from DB");

                OnLogging("Information: pulls " + rawData.Count + " rows found.");

                var groupedData = rawData.GroupBy(g => g.email).Select(s => new
                {
                    Email = s.Key,
                    TicketList = s.ToList(),
                }).ToList().Where(w => !string.IsNullOrWhiteSpace(w.Email)).ToList();

                var groupedDataAllTickets = rawData.GroupBy(g => g.email_all).Select(s => new
                {
                    Email = s.Key,
                    TicketList = s.ToList(),
                }).ToList().Where(w => !string.IsNullOrWhiteSpace(w.Email)).ToList();

                var finalList = groupedData.Concat(groupedDataAllTickets);

                OnLogging("Information: pulls " + rawData.Count + " rows but after group by email total rows are Branch Wise: " + groupedData.Count + ", Grouped Data (GLG) rows: " + groupedDataAllTickets.Count);

                var emailSubject = ConfigurationManager.AppSettings["CustomerShippingToGreenfieldSubject"];

                OnLogging("start Sending Emails");

                foreach (var item in finalList)
                {
                    var emailTo = item.Email;
                    OnLogging("Total Tickets: " + item.TicketList.Count + ", Sending to: " + emailTo);
                    var emailBody = ConfigurationManager.AppSettings["CustomerShippingToGreenfieldBody"];
                    //emailBody = "<div>" + emailBody.Replace("##Tickets##", item.Tickets).Replace("###Location#", "").Replace("##newLine##", Environment.NewLine) + "</div>";
                    emailBody = "<div>" + emailBody + "<br /> <a href='http://srv-cs2/Reports/GreenfieldShippingNonISCCV1'>http://srv-cs2/Reports/GreenfieldShippingNonISCCV1</a>" + "</div>";

                    var ticketString = $@"<br /><table style='width:100%;border: 1px solid black; border-collapse: collapse;text-align:center'>
                                      <tr>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Location Id</th>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Location Name</th>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Origin Id</th>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Origin Full Name</th>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Del GF This Month</th>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Del GF CY{(DateTime.Now.AddYears(-2)).ToString("yy")}</th>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Del GF CY{(DateTime.Now.AddYears(-3)).ToString("yy")}</th> 
                                        <th style='border: 1px solid black; border-collapse: collapse'>Signed ISCC Previously</th> 
                                        <th style='border: 1px solid black; border-collapse: collapse'>Assigned To</th> 
                                        <th style='border: 1px solid black; border-collapse: collapse'>ISCC Tracking Notes</th> 
                                        <th style='border: 1px solid black; border-collapse: collapse'>ISCC Last Note Date</th> 
                                        <th style='border: 1px solid black; border-collapse: collapse'>ISCC Last Note </th> 
                                      </tr>";
                    foreach (var tl in item.TicketList)
                        ticketString += "<tr>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.location_id + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.location + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.origin_id + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.origin_full_name + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + (tl.del_gf_this_month.HasValue ? tl.del_gf_this_month.Value.ToString("#,##0.0000") : "") + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + (tl.del_gf_py.HasValue ? tl.del_gf_py.Value.ToString("#,##0.0000") : "") + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + (tl.del_gf_py1.HasValue ? tl.del_gf_py1.Value.ToString("#,##0.0000") : "") + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.iscc_customer + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.iscc_declaration_assigned_to + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.issc_tracking_status + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + (tl.last_iscc_note_date_added.HasValue ? tl.last_iscc_note_date_added.Value.ToString("yyyy-MM-dd") : "") + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.last_iscc_note + "</td>" +
                            "</tr>";
                    ticketString += "</table>";

                    emailBody = emailBody + Environment.NewLine + ticketString;

                    var emResponse = SendEmail(emailTo, emailSubject, emailBody);
                    if (emResponse)
                        OnLogging("Email sent successfully");
                    else
                        OnLogging("Email not sent");
                }
                OnLogging("End Sending Email");
            }
            catch (Exception ex)
            {
                OnLogging("EXCEPTION: ERROR MESSAGE: " + ex.Message + " STACK TRACE: " + ex.StackTrace);
            }

            OnLogging("End RunCustomerShippingToGreenfieldNotSignedUpForISCC");
        }


        private static void RunMissingGPSCustomerPriority1(string conn)
        {
            OnLogging("Start RunMissingGPSCustomerPriority1");
            try
            {
                var query = "EXEC check_service_get_missing_gps_priority_1";
                OnLogging("Start Pulling data from DB using below query");
                OnLogging(query);
                var rawData = getMissingGPSPriority1(conn);
                OnLogging("End Pulling data from DB");

                OnLogging("Information: pulls " + rawData.Count + " rows found.");

                var groupedData = rawData.GroupBy(g => g.email).Select(s => new
                {
                    Email = s.Key,
                    TicketList = s.ToList(),
                }).ToList().Where(w => !string.IsNullOrWhiteSpace(w.Email)).ToList();

                var groupedDataAllTickets = rawData.GroupBy(g => g.email_all).Select(s => new
                {
                    Email = s.Key,
                    TicketList = s.ToList(),
                }).ToList().Where(w => !string.IsNullOrWhiteSpace(w.Email)).ToList();

                var finalList = groupedData.Concat(groupedDataAllTickets);

                var uniqueCustomers = rawData.GroupBy(g => g.vendor_customer_id).Count();

                OnLogging("Information: pulls " + rawData.Count + " rows but after group by email total rows are Branch Wise: " + groupedData.Count + ", Grouped Data (GLG) rows: " + groupedDataAllTickets.Count);
                OnLogging("Unique Customers: " + uniqueCustomers);

                var emailSubject = ConfigurationManager.AppSettings["MissingGPSCustomerPriority1Subject"];

                OnLogging("start Sending Emails");

                foreach (var item in finalList)
                {
                    var emailTo = item.Email;
                    OnLogging("Total Tickets: " + item.TicketList.Count + ", Sending to: " + emailTo);
                    var emailBody = ConfigurationManager.AppSettings["MissingGPSCustomerPriority1Body"];

                    var ticketString = $@"<br /><table style='width:400px;border: 1px solid black; border-collapse: collapse;text-align:center'>
                                      <tr>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Customer Id</th>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Customer Name</th> 
                                      </tr>";

                    var newcustList = item.TicketList.GroupBy(g => new { g.vendor_customer_id, g.vendor_customer_name }).Select(s => new
                    {
                        s.Key.vendor_customer_id,
                        s.Key.vendor_customer_name
                    }).ToList();

                    foreach (var tl in newcustList)
                        ticketString += "<tr>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.vendor_customer_id + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.vendor_customer_name + "</td>" +
                            "</tr>";
                    ticketString += "</table>";

                    emailBody = emailBody + Environment.NewLine + ticketString;

                    var emResponse = SendEmail(emailTo, emailSubject, emailBody);
                    if (emResponse)
                        OnLogging("Email sent successfully");
                    else
                        OnLogging("Email not sent");
                }
                OnLogging("End Sending Email");
            }
            catch (Exception ex)
            {
                OnLogging("EXCEPTION: ERROR MESSAGE: " + ex.Message + " STACK TRACE: " + ex.StackTrace);
            }

            OnLogging("End RunMissingGPSCustomerPriority1");
        }

        private static void RunMissingGPSCustomerPriority2(string conn)
        {
            OnLogging("Start RunMissingGPSCustomerPriority2");
            try
            {
                var query = "EXEC check_service_get_missing_gps_priority_2";
                OnLogging("Start Pulling data from DB using below query");
                OnLogging(query);
                var rawData = getMissingGPSPriority2(conn);
                OnLogging("End Pulling data from DB");

                OnLogging("Information: pulls " + rawData.Count + " rows found.");

                var groupedData = rawData.GroupBy(g => g.email).Select(s => new
                {
                    Email = s.Key,
                    TicketList = s.ToList(),
                }).ToList().Where(w => !string.IsNullOrWhiteSpace(w.Email)).ToList();

                var groupedDataAllTickets = rawData.GroupBy(g => g.email_all).Select(s => new
                {
                    Email = s.Key,
                    TicketList = s.ToList(),
                }).ToList().Where(w => !string.IsNullOrWhiteSpace(w.Email)).ToList();

                var finalList = groupedData.Concat(groupedDataAllTickets);

                var uniqueCustomers = rawData.GroupBy(g => g.vendor_customer_id).Count();

                OnLogging("Information: pulls " + rawData.Count + " rows but after group by email total rows are Branch Wise: " + groupedData.Count + ", Grouped Data (GLG) rows: " + groupedDataAllTickets.Count);
                OnLogging("Unique Customers: " + uniqueCustomers);

                var emailSubject = ConfigurationManager.AppSettings["MissingGPSCustomerPriority2Subject"];

                OnLogging("start Sending Emails");

                foreach (var item in finalList)
                {
                    var emailTo = item.Email;
                    OnLogging("Total Tickets: " + item.TicketList.Count + ", Sending to: " + emailTo);
                    var emailBody = ConfigurationManager.AppSettings["MissingGPSCustomerPriority2Body"];

                    var ticketString = $@"<br /><table style='width:400px;border: 1px solid black; border-collapse: collapse;text-align:center'>
                                      <tr>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Customer Id</th>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Customer Name</th> 
                                      </tr>";

                    var newcustList = item.TicketList.GroupBy(g => new { g.vendor_customer_id, g.vendor_customer_name }).Select(s => new
                    {
                        s.Key.vendor_customer_id,
                        s.Key.vendor_customer_name
                    }).ToList();

                    foreach (var tl in newcustList)
                        ticketString += "<tr>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.vendor_customer_id + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.vendor_customer_name + "</td>" +
                            "</tr>";
                    ticketString += "</table>";

                    emailBody = emailBody + Environment.NewLine + ticketString;

                    var emResponse = SendEmail(emailTo, emailSubject, emailBody);
                    if (emResponse)
                        OnLogging("Email sent successfully");
                    else
                        OnLogging("Email not sent");
                }
                OnLogging("End Sending Email");
            }
            catch (Exception ex)
            {
                OnLogging("EXCEPTION: ERROR MESSAGE: " + ex.Message + " STACK TRACE: " + ex.StackTrace);
            }

            OnLogging("End RunMissingGPSCustomerPriority2");
        }

        private static void RunIsccCustomerWithNoAttachments(string conn)
        {
            OnLogging("Start RunIsccCustomerWithNoAttachments");
            try
            {
                var query = "EXEC check_service_get_iscc_customers_with_no_attachment";
                OnLogging("Start Pulling data from DB using below query");
                OnLogging(query);
                var rawData = getIsccCertCustomerWithNoAttachment(conn);
                OnLogging("End Pulling data from DB");

                OnLogging("Information: pulls " + rawData.Count + " rows found.");

                var groupedData = rawData.GroupBy(g => g.email).Select(s => new
                {
                    Email = s.Key,
                    TicketList = s.ToList(),
                }).ToList().Where(w => !string.IsNullOrWhiteSpace(w.Email)).ToList();

                OnLogging("Information: pulls " + rawData.Count + " rows but after group by email total rows are Branch Wise: " + groupedData.Count + ", Grouped Data (By Emails) rows: " + groupedData.Count);

                var emailSubject = ConfigurationManager.AppSettings["ISCCMissingAttachmentSubject"];

                OnLogging("start Sending Emails");

                foreach (var item in groupedData)
                {
                    var emailTo = item.Email;
                    OnLogging("Total Records: " + item.TicketList.Count + ", Sending to: " + emailTo);
                    var emailBody = ConfigurationManager.AppSettings["ISCCMissingAttachmentBody"];

                    var ticketString = $@"<br /><br /><table style='width:900px;border: 1px solid black; border-collapse: collapse;text-align:center'>
                                      <tr>
                                        <th style='border: 1px solid black; border-collapse: collapse'>ID</th>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Customer</th>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Contract Location</th>
                                        <th style='border: 1px solid black; border-collapse: collapse'>Year</th> 
                                        <th style='border: 1px solid black; border-collapse: collapse'>Signed By</th> 
                                        <th style='border: 1px solid black; border-collapse: collapse'>Sign Date</th> 
                                        <th style='border: 1px solid black; border-collapse: collapse'>Date Added</th> 
                                      </tr>";

                    foreach (var tl in item.TicketList)
                        ticketString += "<tr>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.Id + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.name_and_address_id + " - " + tl.full_name + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.contract_location + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.crop_year + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + tl.signed_by + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + (tl.sign_date.HasValue ? tl.sign_date.Value.ToString("yyyy-MM-dd") : "") + "</td>" +
                            "<td style='border: 1px solid black; border-collapse: collapse'>" + (tl.date_added.HasValue ? tl.date_added.Value.ToString("yyyy-MM-dd") : "") + "</td>" +
                            "</tr>";
                    ticketString += "</table>";

                    emailBody = emailBody + Environment.NewLine + ticketString;

                    var emResponse = SendEmail(emailTo, emailSubject, emailBody);
                    if (emResponse)
                        OnLogging("Email sent successfully");
                    else
                        OnLogging("Email not sent");
                }
                OnLogging("End Sending Email");
            }
            catch (Exception ex)
            {
                OnLogging("EXCEPTION: ERROR MESSAGE: " + ex.Message + " STACK TRACE: " + ex.StackTrace);
            }

            OnLogging("End RunIsccCustomerWithNoAttachments");
        }

        private static void RunCurrentWeekLogisticsWithAttachments(string conn)
        {
            OnLogging("Start RunCurrentWeekLogisticsWithAttachments");
            try
            {
                var query = "EXEC check_service_get_logistics_prev_week";
                OnLogging("Start Pulling data from DB using below query");
                OnLogging(query);
                var rawData = getCurrentWeekLogisticsWithAttachments(conn);
                OnLogging("End Pulling data from DB");

                OnLogging("Information: pulls " + rawData.Count + " rows found.");

                var toList = rawData.FirstOrDefault(s => !string.IsNullOrWhiteSpace(s.to_emails))?.to_emails;

                OnLogging("Information: email will sent to " + toList);

                if (!string.IsNullOrWhiteSpace(toList) && rawData.Any())
                {

                    var emailSubject = ConfigurationManager.AppSettings["LogisticsCurrentWeekSubject"];
                    var emailBody = ConfigurationManager.AppSettings["LogisticsCurrentWeekBody"];


                    var filePath = GenerateExelLogisticsWithAttachments(rawData);
                    //var toList = "asif_personal_ad@outlook.com";

                    emailBody = emailBody.Replace("##Date", DateTime.Now.ToString("dddd MMMM dd, yyyy"));

                    OnLogging("Start sending email.");
                    var emResponse = SendEmail(toList, emailSubject, emailBody, filePath);
                    OnLogging("End sending email. Response status: " + emResponse);

                    if (File.Exists(filePath))
                        File.Delete(filePath);

                    if (emResponse)
                        OnLogging("Email sent successfully");
                    else
                        OnLogging("Email not sent");

                    OnLogging("End Sending Email");
                }
                else
                    OnLogging("Information: No email find to send.");
            }
            catch (Exception ex)
            {
                OnLogging("EXCEPTION: ERROR MESSAGE: " + ex.Message + " STACK TRACE: " + ex.StackTrace);
            }

            OnLogging("End RunCurrentWeekLogisticsWithAttachments");
        }

        private static void RunDailyLogisticsWithAttachments(string conn)
        {
            OnLogging("Start RunDailyLogisticsWithAttachments");
            try
            {
                var query = "EXEC check_service_get_logistics_daily";
                OnLogging("Start Pulling data from DB using below query");
                OnLogging(query);
                var rawData = getDailyLogisticsWithAttachments(conn);
                OnLogging("End Pulling data from DB");

                OnLogging("Information: pulls " + rawData.Count + " rows found.");

               var toList = rawData.FirstOrDefault(s => !string.IsNullOrWhiteSpace(s.to_emails))?.to_emails;

                OnLogging("Information: email will sent to " + toList);

                if (!string.IsNullOrWhiteSpace(toList) && rawData.Any())
                {

                    var emailSubject = ConfigurationManager.AppSettings["LogisticsDailySubject"];
                    var emailBody = ConfigurationManager.AppSettings["LogisticsDailyWeekBody"];


                    var filePath = GenerateExelLogisticsWithAttachments(rawData);
                    //var toList = "asif_personal_ad@outlook.com";

                    emailBody = emailBody.Replace("##Date", DateTime.Now.ToString("dddd MMMM dd, yyyy"));

                    OnLogging("Start sending email.");
                    var emResponse = SendEmail(toList, emailSubject, emailBody, filePath);
                    OnLogging("End sending email. Response status: " + emResponse);

                    if (File.Exists(filePath))
                        File.Delete(filePath);

                    if (emResponse)
                        OnLogging("Email sent successfully");
                    else
                        OnLogging("Email not sent");

                    OnLogging("End Sending Email");
                }
                else
                    OnLogging("Information: No email find to send.");
            }
            catch (Exception ex)
            {
                OnLogging("EXCEPTION: ERROR MESSAGE: " + ex.Message + " STACK TRACE: " + ex.StackTrace);
            }

            OnLogging("End RunDailyLogisticsWithAttachments");
        }

        #endregion


        #region Calling database

        private static List<TicketGradeDto> getData(string conn)
        {
            var list = new List<TicketGradeDto>();
            var query = "EXEC check_service_get_missing_grade_tickets";
            using (var _context = new SqlConnection(conn))
                list = _context.Query<TicketGradeDto>(query, commandTimeout: 3600).ToList();

            return list;
        }
        private static List<TicketGradeDto> getUnappliedDirectTickets(string conn)
        {
            var list = new List<TicketGradeDto>();
            var query = "EXEC check_service_get_unapplied_direct_tickets";
            using (var _context = new SqlConnection(conn))
                list = _context.Query<TicketGradeDto>(query, commandTimeout: 3600).ToList();

            return list;
        }
        private static List<TicketGradeDto> getUnappliedInTickets(string conn)
        {
            var list = new List<TicketGradeDto>();
            var query = "EXEC check_service_get_unapplied_in_tickets";
            using (var _context = new SqlConnection(conn))
                list = _context.Query<TicketGradeDto>(query, commandTimeout: 3600).ToList();

            return list;
        }
        private static List<TicketGradeDto> get1049AND1063UnappliedTickets(string conn)
        {
            var list = new List<TicketGradeDto>();
            var query = "EXEC check_service_get_tickets_agris_gmk";
            using (var _context = new SqlConnection(conn))
                list = _context.Query<TicketGradeDto>(query, commandTimeout: 3600).ToList();

            return list;
        }
        private static List<TicketGradeDto> getRejectedTickets(string conn)
        {
            var list = new List<TicketGradeDto>();
            var query = "EXEC check_service_get_rejected_tickets";
            using (var _context = new SqlConnection(conn))
                list = _context.Query<TicketGradeDto>(query, commandTimeout: 3600).ToList();

            return list;
        }
        private static List<CheckServiceDto> getCheckServiceOverdueContracts(string conn)
        {
            var list = new List<CheckServiceDto>();
            var query = "EXEC check_service_overdue_contracts";
            using (var _context = new SqlConnection(conn))
                list = _context.Query<CheckServiceDto>(query, commandTimeout: 3600).ToList();
            return list;
        }
        private static List<TicketGradeDto> getAgedUnappliedOutContracts(string conn)
        {
            var list = new List<TicketGradeDto>();
            var query = "EXEC check_service_get_aged_unapplied_out_tickets";
            using (var _context = new SqlConnection(conn))
                list = _context.Query<TicketGradeDto>(query, commandTimeout: 3600).ToList();

            return list;
        }
        private static List<LogisticsMasterScheduleDto> getLogisticsMasterScheduleCheckFalseTickets(string conn)
        {
            var list = new List<LogisticsMasterScheduleDto>();
            var query = "EXEC check_service_get_logistics_datatable";
            using (var _context = new SqlConnection(conn))
                list = _context.Query<LogisticsMasterScheduleDto>(query, commandTimeout: 3600).ToList();

            return list;
        }
        private static List<LogisticsMasterScheduleDto> getLogisticsMasterScheduleDuplicateTickets(string conn)
        {
            var list = new List<LogisticsMasterScheduleDto>();
            var query = "EXEC check_service_get_logistics_datatable_duplicate";
            using (var _context = new SqlConnection(conn))
                list = _context.Query<LogisticsMasterScheduleDto>(query, commandTimeout: 3600).ToList();

            return list;
        }
        private static List<TicketGradeDto> getTopupTickets(string conn)
        {
            var list = new List<TicketGradeDto>();
            var query = "EXEC check_service_get_topup_tickets";
            using (var _context = new SqlConnection(conn))
                list = _context.Query<TicketGradeDto>(query, commandTimeout: 3600).ToList();

            return list;
        }
        private static List<TicketGradeDto> getUnappliedOutTickets(string conn)
        {
            var list = new List<TicketGradeDto>();
            var query = "EXEC check_service_get_unapplied_out_tickets_grade_or_gross";
            using (var _context = new SqlConnection(conn))
                list = _context.Query<TicketGradeDto>(query, commandTimeout: 3600).ToList();

            return list;
        }
        private static List<TicketGradeDto> getUnappliedInicketsGrade(string conn)
        {
            var list = new List<TicketGradeDto>();
            var query = "EXEC check_service_get_unapplied_in_tickets_grade_or_gross";
            using (var _context = new SqlConnection(conn))
                list = _context.Query<TicketGradeDto>(query, commandTimeout: 3600).ToList();

            return list;
        }

        private static List<NegativeStorageDto> getNegativeStorageTickets(string conn)
        {
            var list = new List<NegativeStorageDto>();
            var query = "EXEC check_service_get_negative_storage";
            using (var _context = new SqlConnection(conn))
                list = _context.Query<NegativeStorageDto>(query, commandTimeout: 3600).ToList();

            return list;
        }

        private static List<ExcessiveShrinkDto> getExessiveShrinkTickets(string conn)
        {
            var list = new List<ExcessiveShrinkDto>();
            var query = "EXEC check_service_get_excessive_shrink";
            using (var _context = new SqlConnection(conn))
                list = _context.Query<ExcessiveShrinkDto>(query, commandTimeout: 3600).ToList();

            return list;
        }

        private static List<ISCCDeclarationExpiredElevatorDto> getISCCDeclarationExpiredDeliveredElevator(string conn)
        {
            var list = new List<ISCCDeclarationExpiredElevatorDto>();
            var query = "EXEC check_service_iscc_declaration_expired_delivered_elevator";
            using (var _context = new SqlConnection(conn))
                list = _context.Query<ISCCDeclarationExpiredElevatorDto>(query, commandTimeout: 3600).ToList();

            return list;
        }

        private static List<CustomerShippingToGreenfieldNotSignedUpForISCCDTO> getCustomerShippingToGreenfieldNotSignedUpForISCC(string conn)
        {
            var list = new List<CustomerShippingToGreenfieldNotSignedUpForISCCDTO>();
            var query = "EXEC check_service_get_greenfield_shipping_non_iscc";
            using (var _context = new SqlConnection(conn))
                list = _context.Query<CustomerShippingToGreenfieldNotSignedUpForISCCDTO>(query, commandTimeout: 3600).ToList();

            return list;
        }

        private static List<MissingGpsPriorityDto> getMissingGPSPriority1(string conn)
        {
            var list = new List<MissingGpsPriorityDto>();
            var query = $"EXEC check_service_get_missing_gps_priority_1 {ConfigurationManager.AppSettings["Priority1Days"]}";
            using (var _context = new SqlConnection(conn))
                list = _context.Query<MissingGpsPriorityDto>(query, commandTimeout: 3600).ToList();

            return list;
        }

        private static List<MissingGpsPriorityDto> getMissingGPSPriority2(string conn)
        {
            var list = new List<MissingGpsPriorityDto>();
            var query = $"EXEC check_service_get_missing_gps_priority_2 {ConfigurationManager.AppSettings["Priority2Days"]}";
            using (var _context = new SqlConnection(conn))
                list = _context.Query<MissingGpsPriorityDto>(query, commandTimeout: 3600).ToList();

            return list;
        }

        private static List<Iscc_Cert_Customer_With_No_Attachment_Dto> getIsccCertCustomerWithNoAttachment(string conn)
        {
            var list = new List<Iscc_Cert_Customer_With_No_Attachment_Dto>();
            var query = $"EXEC check_service_get_iscc_customers_with_no_attachment";
            using (var _context = new SqlConnection(conn))
                list = _context.Query<Iscc_Cert_Customer_With_No_Attachment_Dto>(query, commandTimeout: 3600).ToList();

            return list;
        }

        private static List<Cornerstone_Logistics_Datatable_v4> getCurrentWeekLogisticsWithAttachments(string conn)
        {
            var list = new List<Cornerstone_Logistics_Datatable_v4>();
            var query = $"EXEC check_service_get_logistics_prev_week";
            using (var _context = new SqlConnection(conn))
                list = _context.Query<Cornerstone_Logistics_Datatable_v4>(query, commandTimeout: 3600).ToList();

            return list;
        }

        private static List<Cornerstone_Logistics_Datatable_v4> getDailyLogisticsWithAttachments(string conn)
        {
            var list = new List<Cornerstone_Logistics_Datatable_v4>();
            var query = $"EXEC check_service_get_logistics_daily";
            using (var _context = new SqlConnection(conn))
                list = _context.Query<Cornerstone_Logistics_Datatable_v4>(query, commandTimeout: 3600).ToList();

            return list;
        }

        public static string GenerateExelLogisticsWithAttachments(List<Cornerstone_Logistics_Datatable_v4> list)
        {
            string fileDir = Path.Combine(AppContext.BaseDirectory, "attachments");
            string filePath = "Logistics Master Schedule - Cornerstone.xlsx"; //$"wk{CultureInfo.InvariantCulture.Calendar.GetWeekOfYear(DateTime.Today, CalendarWeekRule.FirstDay, DayOfWeek.Sunday):00}.xlsx";
            filePath = Path.Combine(fileDir, filePath);

            try
            {
                // Create DataTable
                DataTable dt = new DataTable();

                dt.Columns.Add("ship_week", typeof(string));
                dt.Columns.Add("ship_date", typeof(DateTime));
                dt.Columns.Add("ship_day", typeof(string));
                dt.Columns.Add("destination", typeof(string));
                dt.Columns.Add("ship_to", typeof(string));
                dt.Columns.Add("commodity", typeof(string));
                dt.Columns.Add("unload_no", typeof(string));
                dt.Columns.Add("time", typeof(string));
                dt.Columns.Add("branch", typeof(string));
                dt.Columns.Add("iscc_customer", typeof(string));
                dt.Columns.Add("ticket_origin", typeof(string));
                dt.Columns.Add("vehicle_id", typeof(string));
                dt.Columns.Add("origin_reference_code", typeof(string));
                dt.Columns.Add("ticket_no", typeof(decimal));
                dt.Columns.Add("unload_sell_quantity", typeof(double));
                dt.Columns.Add("ticket_percentage_split", typeof(double));
                dt.Columns.Add("unload_date", typeof(DateTime));

                // Fill DataTable
                foreach (var item in list)
                {
                    dt.Rows.Add(
                            item.ship_week,
                            item.ship_date.HasValue ? (object)item.ship_date.Value : DBNull.Value,
                            item.ship_day,
                            item.destination,
                            item.ship_to,
                            item.commodity,
                            item.unload_no,
                            item.time,
                            item.branch,
                            string.IsNullOrEmpty(item.iscc_customer) || item.iscc_customer.Equals("No-No", StringComparison.OrdinalIgnoreCase) ? "No" : item.iscc_customer,
                            item.ticket_origin,
                            item.vehicle_id,
                            item.origin_reference_code,
                            item.ticket_no,
                            item.unload_sell_quantity.HasValue ? (object)Math.Round(item.unload_sell_quantity.Value, 5) : DBNull.Value,
                            item.ticket_percentage_split.HasValue ? (object)Math.Round(item.ticket_percentage_split.Value, 5) : DBNull.Value,
                            item.unload_date.HasValue ? (object)item.unload_date.Value : DBNull.Value
                        );
                }

                // Column headers mapping
                var headers = new Dictionary<string, string>
        {
            { "ship_week", "Ship Week" },
            { "ship_date", "Ship Date Time" },
            { "ship_day", "Ship Day" },
            { "destination", "Destination Name" },
            { "ship_to", "Ship To" },
            { "commodity", "Comm" },
            { "unload_no", "Unload No" },
            { "time", "Time" },
            { "branch", "Branch" },
            { "iscc_customer", "ISCC" },
            { "ticket_origin", "Origin Type" },
            { "vehicle_id", "Vehicle ID" },
            { "origin_reference_code", "Ref" },
            { "ticket_no", "Ticket No" },
            { "unload_sell_quantity", "Quantity" },
            { "ticket_percentage_split", "Split %" },
            { "unload_date", "Unload Date" }
        };

                using (var pck = new OfficeOpenXml.ExcelPackage())
                {
                    var ws = pck.Workbook.Worksheets.Add("Sheet");

                    // Write headers
                    int col = 1;
                    foreach (var kv in headers)
                    {
                        ws.Cells[1, col].Value = kv.Value;
                        ws.Cells[1, col].Style.Font.Bold = true; // Make header bold
                        col++;
                    }

                    // Write data
                    int row = 2;
                    foreach (DataRow dr in dt.Rows)
                    {
                        col = 1;
                        foreach (var kv in headers)
                        {
                            ws.Cells[row, col].Value = dr[kv.Key];
                            col++;
                        }

                        if (dr["ticket_percentage_split"] != DBNull.Value)
                        {
                            double qty = Convert.ToDouble(dr["ticket_percentage_split"]);

                            if (qty < 100)
                            {
                                using (var range = ws.Cells[row, 1, row, headers.Count])
                                {
                                    range.Style.Fill.PatternType = OfficeOpenXml.Style.ExcelFillStyle.Solid;
                                    range.Style.Fill.BackgroundColor.SetColor(Color.Yellow);
                                }
                            }
                        }

                        row++;
                    }

                    // Format DateTime columns
                    foreach (var key in headers.Keys)
                    {
                        int colIndex = headers.Keys.ToList().IndexOf(key) + 1;

                        if (dt.Columns[key].DataType == typeof(DateTime))
                        {
                            if (key == "unload_date")
                            {
                                // Show only date
                                ws.Column(colIndex).Style.Numberformat.Format = "yyyy-mm-dd";
                            }
                            else
                            {
                                // Show full datetime for other columns
                                ws.Column(colIndex).Style.Numberformat.Format = "yyyy-mm-dd hh:mm AM/PM";
                            }
                        }
                    }

                    // Auto-fit columns
                    ws.Cells[ws.Dimension.Address].AutoFitColumns();

                    // Ensure directory exists
                    if (!Directory.Exists(fileDir))
                    {
                        Directory.CreateDirectory(fileDir);
                    }

                    // Delete existing file
                    if (File.Exists(filePath))
                        File.Delete(filePath);

                    // Save Excel file
                    pck.SaveAs(new FileInfo(filePath));
                }
            }
            catch (Exception ex)
            {
                filePath = string.Empty;
                throw ex;
            }

            return filePath;
        }
        #endregion


        #region Utilities
        private static bool SendEmail(string to, string subject, string body, string attachments = "")
        {
            try
            {
                using (var message = new MailMessage())
                using (var smtpClient = new SmtpClient())
                {
                    message.From = new MailAddress(ConfigurationManager.AppSettings["SmtpFrom"]);

                    foreach (var t in to.Split(','))
                    {
                        var trimmed = t.Trim();
                        if (!string.IsNullOrEmpty(trimmed))
                            message.To.Add(trimmed);
                    }

                    if (!string.IsNullOrWhiteSpace(attachments))
                    {
                        foreach (var att in attachments.Split(','))
                        {
                            var filePath = att.Trim();
                            if (!string.IsNullOrEmpty(filePath) && File.Exists(filePath))
                            {
                                // This does NOT keep the file locked once MailMessage is disposed
                                message.Attachments.Add(new Attachment(filePath));
                            }
                        }
                    }

                    message.Subject = subject;
                    message.IsBodyHtml = true;
                    message.Body = body;

                    smtpClient.UseDefaultCredentials = true;
                    smtpClient.Host = ConfigurationManager.AppSettings["SmtpHost"];
                    smtpClient.Port = Convert.ToInt32(ConfigurationManager.AppSettings["SmtpPort"]);
                    smtpClient.EnableSsl = Boolean.Parse(ConfigurationManager.AppSettings["SmtpSSL"]);
                    smtpClient.Credentials = new System.Net.NetworkCredential(
                        ConfigurationManager.AppSettings["SmtpUser"],
                        ConfigurationManager.AppSettings["SmtpPassword"]
                    );

                    smtpClient.Send(message);
                    return true;
                }
            }
            catch (Exception ex)
            {
                if (ex.Message.Contains("Unable to relay recipient in non-accepted domain"))
                    OnLogging("<b style=\"color: orange;\">Out of organization email(s) found — may go to Spam/Junk.</b>");
                else
                    OnLogging("<b style=\"color: orange;\">Email not sent to: " + to + " ERROR: " + ex.Message + "</b>");
            }

            return false;
        }

        private static bool SendLogEmail(string to, string subject, string body)
        {
            var hasSentEmail = false;
            try
            {
                MailMessage message = new MailMessage();
                message.From = new MailAddress("matthewvansinterndick@greatlakesgrain.com");
                var toArray = to.Split(',');
                for (int i = 0; i < toArray.Length; i++)
                    message.To.Add(toArray[i]);

                message.Subject = subject;
                message.IsBodyHtml = true;
                message.Body = body;

                SmtpClient smtpClient = new SmtpClient();
                smtpClient.UseDefaultCredentials = true;

                smtpClient.Host = "mail.agris.coop";
                smtpClient.Port = 25;
                smtpClient.EnableSsl = false;
                smtpClient.Credentials = new System.Net.NetworkCredential("MatthewvanSinternDic", "Amazon81");
                smtpClient.Send(message);
                hasSentEmail = true;
            }
            catch (Exception ex)
            {
                OnLogging("Email not sent to this user: " + to + ". ERROR MESSAGE: " + ex.Message + " STACK TRACE: " + ex.StackTrace);
            }
            return hasSentEmail;
        }

        private static void OnLogging(string text)
        {
            var strAppend = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + " " + text;
            Console.WriteLine(strAppend);
            sb.Append(strAppend);
            sb.Append("<br />");
            sb.AppendLine();
        }
        private static void SaveLog(string text)
        {
            try
            {
                // Console.WriteLine(text);
                FileStream fileStream = null;
                StreamWriter streamWriter = null;
                try
                {
                    var logFilePath = $"C:\\CornerstoneEmailService\\";

                    if (!Directory.Exists(logFilePath))
                    {
                        Directory.CreateDirectory(logFilePath);
                    }
                    var datetime = DateTime.Now;
                    logFilePath = $"{logFilePath}ServiceLog-{DateTime.Today:yyyyMMdd}.txt";
                    if (logFilePath.Equals("")) return;

                    DirectoryInfo logDirInfo = null;
                    var logFileInfo = new FileInfo(logFilePath);

                    logDirInfo = new DirectoryInfo(logFileInfo.DirectoryName);
                    if (!logDirInfo.Exists) logDirInfo.Create();

                    fileStream = !logFileInfo.Exists ? logFileInfo.Create() : new FileStream(logFilePath, FileMode.Append);
                    streamWriter = new StreamWriter(fileStream);
                    streamWriter.WriteLine($"Date {datetime.Date.ToString("yyyy-MMMM-dd")} Time {datetime.TimeOfDay}");
                    streamWriter.WriteLine(text);
                    streamWriter.WriteLine("----------------------------------------------");
                }
                catch (Exception ex)
                {
                    Console.WriteLine(ex);
                }
                finally
                {
                    streamWriter?.Close();
                    fileStream?.Close();
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("{0} - {1}", ex.Message, ex.StackTrace);
            }
        }

        #endregion


    }
}
