import type { UniqueWrapupItem, WrapupMapping } from '../types/schema';

/**
 * Standardized Wrap-up Description mapping loaded from user-provided wrapup_mapping CSV.
 * Contains only entries where the mapped output differs from the source value.
 */
export const DEFAULT_WRAPUP_MAPPING: WrapupMapping = {
  "Abandoned call back": "Abandoned Call Back",
  "Abandoned call back-Connected": "Abandoned Call Back-Connected",
  "Abandoned call back-Unreachabl": "Abandoned Call Back-Unreachable",
  "Abandoned call back-Unreachable": "Abandoned Call Back-Unreachable",
  "AC Basic Service_Comp": "AC Basic Service",
  "AC Basic Service_Qry": "AC Basic Service",
  "AC Basic Service_Req": "AC Basic Service",
  "AC Circuit Servicing_Qry": "AC Circuit Servicing",
  "AC Gas Charge_Comp": "AC Gas Charge",
  "AC Installation_Qry": "AC Installation",
  "Ac Installation and Unstallation": "AC Installation And Unstallation",
  "Ac Installation and Unstallation_Qry": "AC Installation And Unstallation",
  "AC Jet Wash_Comp": "AC Jet Wash",
  "AC Jet Wash_Qry": "AC Jet Wash",
  "AC Jet Wash_Req": "AC Jet Wash",
  "AC Leak Repair_Req": "AC Leak Repair",
  "AC Master Service_Comp": "AC Master Service",
  "AC Master Service_QRY": "AC Master Service",
  "AC other offer": "AC Other Offer",
  "AC other offer_QRY": "AC Other Offer",
  "AC other offer_Req": "AC Other Offer",
  "Ac Water Drop Solution": "AC Water Drop Solution",
  "After sales service": "After Sales Service",
  "All_Wallet Issue SP": "All Wallet Issue SP",
  "Ambulance Service_Comp": "Ambulance Service",
  "Auto Dial": "No Answer",
  "Auto Dialed": "No Answer",
  "Auto-Dial": "No Answer",
  "AutoDial": "No Answer",
  "Auto_Dial": "No Answer",
  "Bathroom Deep Cleaning_Comp": "Bathroom Deep Cleaning",
  "Bathroom Deep Cleaning_Qry": "Bathroom Deep Cleaning",
  "Bathroom Deep Cleaning_Req": "Bathroom Deep Cleaning",
  "Bill Pay Related-Query": "Bill Pay Related",
  "Bill Update by SP-Req": "Bill Update By SP",
  "Body Massage for Men": "Body Massage For Men",
  "Busy": "Busy Call Back Later",
  "Busy - Auto": "Busy Call Back Later",
  "Busy Auto": "Busy Call Back Later",
  "Busy Auto Dial": "Busy Call Back Later",
  "Busy AutoDial": "Busy Call Back Later",
  "Busy Call Back Later Auto": "Busy Call Back Later",
  "Busy-Auto": "Busy Call Back Later",
  "Busy_Auto": "Busy Call Back Later",
  "Busy Did not Talk": "Busy Did Not Talk",
  "Busy Did not Talk, Not Required Now": "Busy Did Not Talk",
  "Service_Busy Did not Talk": "Busy Did Not Talk",
  "Call Back Customer Request": "Call Back",
  "Call Back for customer": "Call Back",
  "Call Back for customer_Req": "Call Back",
  "Call Back for SP": "Call Back",
  "Call Back for SP_Req": "Call Back",
  "Call Back Later": "Call Back",
  "Call Back Later, Not Required Now": "Call Back",
  "Call Back SP Request": "Call Back",
  "Call Drop Between conversation": "Call Drop Between Conversation",
  "Call Transfer_sManager": "Call Transfer sManager",
  "Called Back against outgoing-Query": "Called Back Against Outgoing",
  "Car Painting & Decoration_Req": "Car Painting & Decoration",
  "Car Repair & Services_Req": "Car Repair & Services",
  "Car Wash & Polish_Comp": "Car Wash & Polish",
  "Carpentry Services_Qry": "Carpentry Services",
  "Carpentry Services_Req": "Carpentry Services",
  "Commercial Shifting_Qry": "Commercial Shifting",
  "Commercial Shifting_Req": "Commercial Shifting",
  "Complain related call back": "Complain Related Call Back",
  "Complaint_Tranfer to sManager": "Complaint Transfer To sManager",
  "Customer busy": "Customer Busy",
  "Customer": "Customer Call",
  "Disconnected Auto": "Disconnected Call",
  "Disconnected Auto Dial": "Disconnected Call",
  "Disconnected AutoDial": "Disconnected Call",
  "Disconnected Call Auto": "Disconnected Call",
  "Disconnected? Call": "Disconnected Call",
  "Disconnected? Call, Not Required Now": "Disconnected Call",
  "Disconnected? Call, Order Placed": "Disconnected Call",
  "Disconnected Number": "Disconnected Call",
  "Disconnected Number - Auto": "Disconnected Call",
  "Disconnected Number Auto": "Disconnected Call",
  "Disconnected Number Auto Dial": "Disconnected Call",
  "Disconnected Number AutoDial": "Disconnected Call",
  "Disconnected Number-Auto": "Disconnected Call",
  "Disconnected?all": "Disconnected Call",
  "Disconnected?Call": "Disconnected Call",
  "Service_Disconnected Call": "Disconnected Call",
  "Driver for Inside City": "Driver For Inside City",
  "Driver for Inside City_Qry": "Driver For Inside City",
  "Driver for Inside City_Req": "Driver For Inside City",
  "Driver for outside City_Req": "Driver For Outside City",
  "Service_Duplicate Number": "Duplicate Number",
  "Electric Geyser Servicing_Comp": "Electric Geyser Servicing",
  "Electric Geyser Servicing_Qry": "Electric Geyser Servicing",
  "Electric Geyser Servicing_Req": "Electric Geyser Servicing",
  "Electricians for Electrical Service": "Electricians For Electrical Service",
  "Electricians for Electrical Service_Qry": "Electricians For Electrical Service",
  "Electricians for Electrical Service_Req": "Electricians For Electrical Service",
  "Emergency Car Services_Req": "Emergency Car Services",
  "Feedback_Busy Call Back Later": "Feedback Busy Call Back Later",
  "Feedback_ Disconnect Call": "Feedback Disconnect Call",
  "Feedback_No Answer": "Feedback No Answer",
  "Feedback_Survey feedback call": "Feedback Survey Feedback Call",
  "Feedback_ Unrechable": "Feedback Unreachable",
  "Floor deep Cleaning": "Floor Deep Cleaning",
  "Floor deep Cleaning_Qry": "Floor Deep Cleaning",
  "Follow-up": "Follow-Up",
  "Furniture Cleaning_Qry": "Furniture Cleaning",
  "Gas Stove_Comp": "Gas Stove",
  "Gas Stove_Qry": "Gas Stove",
  "Generator Service _Req": "Generator Service",
  "HLT Order Follow up Customer-C": "HLT Order Follow Up",
  "HLT Order Follow up Customer-Connected": "HLT Order Follow Up",
  "HLT Order Follow up Customer-U": "HLT Order Follow Up",
  "HLT Order Follow up Customer-Unreachable": "HLT Order Follow Up",
  "HLT Order Follow up SP-Connect": "HLT Order Follow Up",
  "HLT Order Follow up SP-Connected": "HLT Order Follow Up",
  "HLT Order Follow up SP-Unreach": "HLT Order Follow Up",
  "HLT Order Follow up SP-Unreachable": "HLT Order Follow Up",
  "SP_HLT Order Follow up SP Connected": "HLT Order Follow Up",
  "Home Deep Clean_Comp": "Home Deep Clean",
  "Home Deep Clean_Qry": "Home Deep Clean",
  "Home Deep Clean_Req": "Home Deep Clean",
  "House Shifting_Comp": "House Shifting",
  "House Shifting_Qry": "House Shifting",
  "House Shifting_Req": "House Shifting",
  "Introduction call": "Introduction Call",
  "IPS Repair Servicing_Comp": "IPS Repair Servicing",
  "Kitchen Deep Cleaning_Comp": "Kitchen Deep Cleaning",
  "Kitchen Deep Cleaning_Req": "Kitchen Deep Cleaning",
  "Laptop Servicing_Comp": "Laptop Servicing",
  "Laptop Servicing_Req": "Laptop Servicing",
  "Makeover for Women_Qry": "Makeover For Women",
  "Manager Cancel SP-Connected": "Manager Cancel Followup",
  "Manager Cancel-Customer Connec": "Manager Cancel Followup",
  "Manager Cancel-Customer Connected": "Manager Cancel Followup",
  "Manager Cancel-Customer Unreac": "Manager Cancel Followup",
  "Manager Cancel-Customer Unreachable": "Manager Cancel Followup",
  "Manager Cancel-SP": "Manager Cancel Followup",
  "Manager Cancle SP-Unreachable": "Manager Cancel Followup",
  "Microwave Oven Repair_Comp": "Microwave Oven Repair",
  "Microwave Oven Repair_Qry": "Microwave Oven Repair",
  "Microwave_Oven Repair": "Microwave Oven Repair",
  "MSME-sManager App-Query": "MSME-sManager App",
  "No Answer - Auto": "No Answer",
  "No Answer - Auto Dial": "No Answer",
  "No Answer - AutoDial": "No Answer",
  "No Answer Auto": "No Answer",
  "No Answer Auto Dial": "No Answer",
  "No Answer AutoDial": "No Answer",
  "No Answer-Auto": "No Answer",
  "No Answer_Auto": "No Answer",
  "No Answer, No Answer": "No Answer",
  "No Answer, Not Required Now": "No Answer",
  "No Answer, Order Placed": "No Answer",
  "Service_No Answer": "No Answer",
  "No Audio/Blank call": "No Audio/blank Call",
  "Service_Not Interested": "Not Interested",
  "Not interested in apps": "Not Interested In Apps",
  "Not Required Now, Call Back Later": "Not Required Now",
  "Not Required Now, No Answer": "Not Required Now",
  "Not Required Now, Not Required Now": "Not Required Now",
  "Not Required Now, Order Placed": "Not Required Now",
  "Service_Not Required Now": "Not Required Now",
  "Not Responded Customer-Connect": "Not Responded Followup",
  "Not Responded Customer-Connected": "Not Responded Followup",
  "Not Responded Customer-Unreach": "Not Responded Followup",
  "Not Responded Customer-Unreachable": "Not Responded Followup",
  "Not Responded SP-Connected": "Not Responded Followup",
  "Not Responded SP-Unreachable": "Not Responded Followup",
  "Not Responded-Customer": "Not Responded Followup",
  "Not targeted customer": "Not Targeted Customer",
  "Not TG": "Not Targeted Customer",
  "Order Cancel Cust": "Order Cancel Followup",
  "Order Cancel Cust_Req": "Order Cancel Followup",
  "Order Cancel SP_Req": "Order Cancel SP",
  "Order Confirmation - Customer": "Order Confirmation-Customer",
  "Order Confirmation - Customer Unreachable": "Order Confirmation-Customer Unreachable",
  "Order Confirmation - SP": "Order Confirmation-SP",
  "Order Confirmation - SPro": "Order Confirmation-SP",
  "Order Confirmation - SP Unreachable": "Order Confirmation-SP Unreachable",
  "Order Confirmation - SPro Unreachable": "Order Confirmation-SP Unreachable",
  "Order Follow up Customer-Qry": "Order Follow Up Customer",
  "Order Follow up SP-Qry": "Order Follow Up SP",
  "Order Place": "Order Placed",
  "Order Placed, Not Required Now": "Order Placed",
  "Order Placed, Order Placed": "Order Placed",
  "Other Cleaning service": "Other Cleaning Service",
  "Other Cleaning service_Req": "Other Cleaning Service",
  "Others Crank Call Unusal": "Others Crank Call Unusual",
  "Others-Crank Call-Unusal": "Others Crank Call Unusual",
  "Out Of Area, Out Of Area": "Out Of Area",
  "Outside City Car_Qry": "Outside City Car",
  "Outside City Car_Req": "Outside City Car",
  "Package communication": "Package Communication",
  "Package offer": "Package Offer",
  "Personal Beauty Care_Qry": "Personal Beauty Care",
  "Personal Beauty Care_Req": "Personal Beauty Care",
  "Plumbing & Sanitary Servicing_Qry": "Plumbing & Sanitary Servicing",
  "Prank/Crank Caller": "Prank/crank Caller",
  "Process Order Follow up Custom": "Process Order Follow Up",
  "Process Order Follow up Customer-Connected": "Process Order Follow Up",
  "Process Order Follow up Customer-Unreachable": "Process Order Follow Up",
  "Process Order Follow up SP Connected": "Process Order Follow Up",
  "Process Order Follow up SP-Con": "Process Order Follow Up",
  "Process Order Follow up SP-Connected": "Process Order Follow Up",
  "Process Order Follow up SP-Unr": "Process Order Follow Up",
  "Process Order Follow up SP-Unreachable": "Process Order Follow Up",
  "Service_Process Order Follow up SP Connected": "Process Order Follow Up",
  "Refrigerator Repair Services_Comp": "Refrigerator Repair Services",
  "Refrigerator Repair Services_Qry": "Refrigerator Repair Services",
  "Refrigerator_Repair Services": "Refrigerator Repair Services",
  "Renovation & Decor_Req": "Renovation & Decor",
  "Reschedule Order Follow up Cus": "Reschedule Order Follow Up",
  "Reschedule Order Follow up Customer-Connected": "Reschedule Order Follow Up",
  "Reschedule Order Follow up Customer-Unreachable": "Reschedule Order Follow Up",
  "Reschedule Order Follow up SP": "Reschedule Order Follow Up",
  "Reschedule Order Follow up SP-Connected": "Reschedule Order Follow Up",
  "Reschedule Order Follow up SP-Unreachable": "Reschedule Order Follow Up",
  "Sales done": "Sales Done",
  "Schedule change Cus_Req": "Schedule Change Followup",
  "Schedule change SP_Req": "Schedule Change SP",
  "Schedule Due Customer-Connecte": "Schedule Due Followup",
  "Schedule Due Customer-Connected": "Schedule Due Followup",
  "Schedule Due Customer-Unreacha": "Schedule Due Followup",
  "Schedule Due Customer-Unreachable": "Schedule Due Followup",
  "Schedule Due SP-Connected": "Schedule Due Followup",
  "Schedule Due SP-Unreachable": "Schedule Due Followup",
  "Schedule Order Follow up Custo": "Schedule Order Follow Up",
  "Schedule Order Follow up Customer-Connected": "Schedule Order Follow Up",
  "Schedule Order Follow up Customer-Unreachable": "Schedule Order Follow Up",
  "Schedule Order Follow up SP-Co": "Schedule Order Follow Up",
  "Schedule Order Follow up SP-Connected": "Schedule Order Follow Up",
  "Schedule Order Follow up SP-Un": "Schedule Order Follow Up",
  "Schedule Order Follow up SP-Unreachable": "Schedule Order Follow Up",
  "Serve Due Customer-Connected": "Serve Due Followup",
  "Serve Due Customer-Unreachable": "Serve Due Followup",
  "Serve Due SP-Connected": "Serve Due Followup",
  "Serve Due SP-Unreachable": "Serve Due Followup",
  "Sheba shop": "Sheba Shop",
  "sManager App-Complaint (Something Went Wrong)": "sManager",
  "Service Provider": "SP",
  "Service Provider, Not Required Now": "SP",
  "SP change SP": "SP Change SP",
  "SP change SP_Req": "SP Change SP",
  "SP Onboard_Req": "SP Onboard",
  "sPay Package-Query": "sPay Package",
  "Survey Call - Customer Connected": "Survey Call-Customer Connected",
  "Survey Call - Customer Unreachable": "Survey Call-Customer Unreachable",
  "Survey feedback call": "Survey Feedback Call",
  "Tank and Pipe Cleaning": "Tank And Pipe Cleaning",
  "Tank and Pipe Cleaning _Req": "Tank And Pipe Cleaning",
  "Targeted csutomer": "Targeted Csutomer",
  "Test call": "Test Call",
  "Test call_Qry": "Test Call",
  "Test_Test Disposition": "Test Disposition",
  "Test_Others Crank Call Unusal": "Test Others Crank Call Unusual",
  "Test_Sheba XYZ Transfer Call": "Test Sheba XYZ Transfer Call",
  "Thai Aluminium, Glass Work_Req": "Thai Aluminium, Glass Work",
  "This is a test disposition": "This Is A Test Disposition",
  "Transfar_Printer Service": "Transfer Printer Service",
  "Transfar_Tranfer to sManager": "Transfer To sManager",
  "Treadmill Repair_Req": "Treadmill Repair",
  "TV Repair Services_Comp": "TV Repair Services",
  "TV Repair Services_Req": "TV Repair Services",
  "Unavabilable Service Quary": "Unavailable Service",
  "Unavailable service": "Unavailable Service",
  "Unavailable service_Qry": "Unavailable Service",
  "Unrechable": "Unreachable",
  "Washing Machine Servicing_Comp": "Washing Machine Servicing",
  "Washing Machine Servicing_Qry": "Washing Machine Servicing",
  "Washing Machine Servicing_Req": "Washing Machine Servicing",
  "Washing Machine_Servicing": "Washing Machine Servicing",
  "Water Purifier Servicing_Req": "Water Purifier Servicing",
  "Wrap-up Missing": "Wrap-Up Missing",
};

/**
 * Complete reference dictionary (all unique rows including unchanged canonical labels)
 * used by Auto Map to keep exact capitalization and grouping consistent.
 */
export const DEFAULT_WRAPUP_CANONICAL_RULES: WrapupMapping = {
  "Abandoned call back": "Abandoned Call Back",
  "Abandoned call back-Connected": "Abandoned Call Back-Connected",
  "Abandoned call back-Unreachabl": "Abandoned Call Back-Unreachable",
  "Abandoned call back-Unreachable": "Abandoned Call Back-Unreachable",
  "About Sheba": "About Sheba",
  "AC Basic Service": "AC Basic Service",
  "AC Basic Service_Comp": "AC Basic Service",
  "AC Basic Service_Qry": "AC Basic Service",
  "AC Basic Service_Req": "AC Basic Service",
  "AC Circuit Servicing": "AC Circuit Servicing",
  "AC Circuit Servicing_Qry": "AC Circuit Servicing",
  "AC Gas Charge": "AC Gas Charge",
  "AC Gas Charge_Comp": "AC Gas Charge",
  "AC Installation": "AC Installation",
  "AC Installation_Qry": "AC Installation",
  "Ac Installation and Unstallation": "AC Installation And Unstallation",
  "Ac Installation and Unstallation_Qry": "AC Installation And Unstallation",
  "AC Jet Wash": "AC Jet Wash",
  "AC Jet Wash_Comp": "AC Jet Wash",
  "AC Jet Wash_Qry": "AC Jet Wash",
  "AC Jet Wash_Req": "AC Jet Wash",
  "AC Leak Repair": "AC Leak Repair",
  "AC Leak Repair_Req": "AC Leak Repair",
  "AC Master Service": "AC Master Service",
  "AC Master Service_Comp": "AC Master Service",
  "AC Master Service_QRY": "AC Master Service",
  "AC other offer": "AC Other Offer",
  "AC other offer_QRY": "AC Other Offer",
  "AC other offer_Req": "AC Other Offer",
  "AC Uninstallation": "AC Uninstallation",
  "Ac Water Drop Solution": "AC Water Drop Solution",
  "After sales service": "After Sales Service",
  "Agent No Answer": "Agent No Answer",
  "Agent Not Available": "Agent Not Available",
  "Airport Car Rental": "Airport Car Rental",
  "All_Wallet Issue SP": "All Wallet Issue SP",
  "Ambulance Service_Comp": "Ambulance Service",
  "Auto Close": "Auto Close",
  "Auto Dial": "No Answer",
  "Auto Dialed": "No Answer",
  "Auto-Dial": "No Answer",
  "AutoDial": "No Answer",
  "Auto_Dial": "No Answer",
  "Bathroom Deep Cleaning": "Bathroom Deep Cleaning",
  "Bathroom Deep Cleaning_Comp": "Bathroom Deep Cleaning",
  "Bathroom Deep Cleaning_Qry": "Bathroom Deep Cleaning",
  "Bathroom Deep Cleaning_Req": "Bathroom Deep Cleaning",
  "Beauty Campign": "Beauty Campign",
  "Biil Update-Customer": "Biil Update-Customer",
  "Bill Pay Related-Query": "Bill Pay Related",
  "Bill Update by SP-Req": "Bill Update By SP",
  "Body Massage for Men": "Body Massage For Men",
  "Busy": "Busy Call Back Later",
  "Busy - Auto": "Busy Call Back Later",
  "Busy Auto": "Busy Call Back Later",
  "Busy Auto Dial": "Busy Call Back Later",
  "Busy AutoDial": "Busy Call Back Later",
  "Busy Call Back Later": "Busy Call Back Later",
  "Busy Call Back Later Auto": "Busy Call Back Later",
  "Busy-Auto": "Busy Call Back Later",
  "Busy_Auto": "Busy Call Back Later",
  "Busy Did not Talk": "Busy Did Not Talk",
  "Busy Did not Talk, Not Required Now": "Busy Did Not Talk",
  "Service_Busy Did not Talk": "Busy Did Not Talk",
  "Call Back": "Call Back",
  "Call Back Customer Request": "Call Back",
  "Call Back for customer": "Call Back",
  "Call Back for customer_Req": "Call Back",
  "Call Back for SP": "Call Back",
  "Call Back for SP_Req": "Call Back",
  "Call Back Later": "Call Back",
  "Call Back Later, Not Required Now": "Call Back",
  "Call Back SP Request": "Call Back",
  "Call Disconnected": "Call Disconnected",
  "Call Drop Between conversation": "Call Drop Between Conversation",
  "Call Pitched": "Call Pitched",
  "Call Recieved": "Call Recieved",
  "Call Transfer_sManager": "Call Transfer sManager",
  "Call Transferred": "Call Transferred",
  "Called Back against outgoing-Query": "Called Back Against Outgoing",
  "Car Body Rental": "Car Body Rental",
  "Car Painting & Decoration_Req": "Car Painting & Decoration",
  "Car Repair & Services": "Car Repair & Services",
  "Car Repair & Services_Req": "Car Repair & Services",
  "Car Wash & Polish": "Car Wash & Polish",
  "Car Wash & Polish_Comp": "Car Wash & Polish",
  "Carpentry Services": "Carpentry Services",
  "Carpentry Services_Qry": "Carpentry Services",
  "Carpentry Services_Req": "Carpentry Services",
  "Commercial Shifting_Qry": "Commercial Shifting",
  "Commercial Shifting_Req": "Commercial Shifting",
  "Complain related call back": "Complain Related Call Back",
  "Complaint_Tranfer to sManager": "Complaint Transfer To sManager",
  "Connected": "Connected",
  "Customer busy": "Customer Busy",
  "Customer": "Customer Call",
  "Decline Customer-Connected": "Decline Customer-Connected",
  "Decline Customer-Unreachable": "Decline Customer-Unreachable",
  "Decline SP-Connected": "Decline SP-Connected",
  "Decline SP-Unreachable": "Decline SP-Unreachable",
  "Decline-Customer": "Decline-Customer",
  "Desktop Servicing": "Desktop Servicing",
  "Disconnected Auto": "Disconnected Call",
  "Disconnected Auto Dial": "Disconnected Call",
  "Disconnected AutoDial": "Disconnected Call",
  "Disconnected Call": "Disconnected Call",
  "Disconnected Call Auto": "Disconnected Call",
  "Disconnected? Call": "Disconnected Call",
  "Disconnected? Call, Not Required Now": "Disconnected Call",
  "Disconnected? Call, Order Placed": "Disconnected Call",
  "Disconnected Number": "Disconnected Call",
  "Disconnected Number - Auto": "Disconnected Call",
  "Disconnected Number Auto": "Disconnected Call",
  "Disconnected Number Auto Dial": "Disconnected Call",
  "Disconnected Number AutoDial": "Disconnected Call",
  "Disconnected Number-Auto": "Disconnected Call",
  "Disconnected?all": "Disconnected Call",
  "Disconnected?Call": "Disconnected Call",
  "Service_Disconnected Call": "Disconnected Call",
  "DO NOT CALL": "DO NOT CALL",
  "Driver for Inside City": "Driver For Inside City",
  "Driver for Inside City_Qry": "Driver For Inside City",
  "Driver for Inside City_Req": "Driver For Inside City",
  "Driver for outside City_Req": "Driver For Outside City",
  "Duplicate Number": "Duplicate Number",
  "Service_Duplicate Number": "Duplicate Number",
  "EKYC": "EKYC",
  "Electric Geyser Servicing": "Electric Geyser Servicing",
  "Electric Geyser Servicing_Comp": "Electric Geyser Servicing",
  "Electric Geyser Servicing_Qry": "Electric Geyser Servicing",
  "Electric Geyser Servicing_Req": "Electric Geyser Servicing",
  "Electricians for Electrical Service": "Electricians For Electrical Service",
  "Electricians for Electrical Service_Qry": "Electricians For Electrical Service",
  "Electricians for Electrical Service_Req": "Electricians For Electrical Service",
  "Emergency Car Services_Req": "Emergency Car Services",
  "Feedback_Busy Call Back Later": "Feedback Busy Call Back Later",
  "Feedback_ Disconnect Call": "Feedback Disconnect Call",
  "Feedback_No Answer": "Feedback No Answer",
  "Feedback_Survey feedback call": "Feedback Survey Feedback Call",
  "Feedback_ Unrechable": "Feedback Unreachable",
  "Floor deep Cleaning": "Floor Deep Cleaning",
  "Floor deep Cleaning_Qry": "Floor Deep Cleaning",
  "Follow-up": "Follow-Up",
  "Furniture Cleaning": "Furniture Cleaning",
  "Furniture Cleaning_Qry": "Furniture Cleaning",
  "Future Plan": "Future Plan",
  "Gas Stove_Comp": "Gas Stove",
  "Gas Stove_Qry": "Gas Stove",
  "Generator Service _Req": "Generator Service",
  "HLT Order Follow up Customer-C": "HLT Order Follow Up",
  "HLT Order Follow up Customer-Connected": "HLT Order Follow Up",
  "HLT Order Follow up Customer-U": "HLT Order Follow Up",
  "HLT Order Follow up Customer-Unreachable": "HLT Order Follow Up",
  "HLT Order Follow up SP-Connect": "HLT Order Follow Up",
  "HLT Order Follow up SP-Connected": "HLT Order Follow Up",
  "HLT Order Follow up SP-Unreach": "HLT Order Follow Up",
  "HLT Order Follow up SP-Unreachable": "HLT Order Follow Up",
  "SP_HLT Order Follow up SP Connected": "HLT Order Follow Up",
  "Home Deep Clean": "Home Deep Clean",
  "Home Deep Clean_Comp": "Home Deep Clean",
  "Home Deep Clean_Qry": "Home Deep Clean",
  "Home Deep Clean_Req": "Home Deep Clean",
  "House Shifting": "House Shifting",
  "House Shifting_Comp": "House Shifting",
  "House Shifting_Qry": "House Shifting",
  "House Shifting_Req": "House Shifting",
  "Incomplete Pitch": "Incomplete Pitch",
  "Info Call Customer-Connected": "Info Call Customer-Connected",
  "Info Call Customer-Unreachable": "Info Call Customer-Unreachable",
  "Info Call-OB": "Info Call-OB",
  "Introduction call": "Introduction Call",
  "IPS Repair Servicing": "IPS Repair Servicing",
  "IPS Repair Servicing_Comp": "IPS Repair Servicing",
  "Kitchen Deep Cleaning": "Kitchen Deep Cleaning",
  "Kitchen Deep Cleaning_Comp": "Kitchen Deep Cleaning",
  "Kitchen Deep Cleaning_Req": "Kitchen Deep Cleaning",
  "Kitchen Hood Servicing": "Kitchen Hood Servicing",
  "Laptop Servicing": "Laptop Servicing",
  "Laptop Servicing_Comp": "Laptop Servicing",
  "Laptop Servicing_Req": "Laptop Servicing",
  "Lead Being Called": "Lead Being Called",
  "Lead To Be Called": "Lead To Be Called",
  "Makeover for Women_Qry": "Makeover For Women",
  "Management": "Management",
  "Manager Cancel SP-Connected": "Manager Cancel Followup",
  "Manager Cancel-Customer Connec": "Manager Cancel Followup",
  "Manager Cancel-Customer Connected": "Manager Cancel Followup",
  "Manager Cancel-Customer Unreac": "Manager Cancel Followup",
  "Manager Cancel-Customer Unreachable": "Manager Cancel Followup",
  "Manager Cancel-SP": "Manager Cancel Followup",
  "Manager Cancle SP-Unreachable": "Manager Cancel Followup",
  "Microwave Oven Repair": "Microwave Oven Repair",
  "Microwave Oven Repair_Comp": "Microwave Oven Repair",
  "Microwave Oven Repair_Qry": "Microwave Oven Repair",
  "Microwave_Oven Repair": "Microwave Oven Repair",
  "MSME-sManager App-Query": "MSME-sManager App",
  "Never Call Again": "Never Call Again",
  "No Answer": "No Answer",
  "No Answer - Auto": "No Answer",
  "No Answer - Auto Dial": "No Answer",
  "No Answer - AutoDial": "No Answer",
  "No Answer Auto": "No Answer",
  "No Answer Auto Dial": "No Answer",
  "No Answer AutoDial": "No Answer",
  "No Answer-Auto": "No Answer",
  "No Answer_Auto": "No Answer",
  "No Answer, No Answer": "No Answer",
  "No Answer, Not Required Now": "No Answer",
  "No Answer, Order Placed": "No Answer",
  "Service_No Answer": "No Answer",
  "No Audio/Blank call": "No Audio/blank Call",
  "Not Interested": "Not Interested",
  "Service_Not Interested": "Not Interested",
  "Not interested in apps": "Not Interested In Apps",
  "Not Required Now": "Not Required Now",
  "Not Required Now, Call Back Later": "Not Required Now",
  "Not Required Now, No Answer": "Not Required Now",
  "Not Required Now, Not Required Now": "Not Required Now",
  "Not Required Now, Order Placed": "Not Required Now",
  "Service_Not Required Now": "Not Required Now",
  "Not Responded Customer-Connect": "Not Responded Followup",
  "Not Responded Customer-Connected": "Not Responded Followup",
  "Not Responded Customer-Unreach": "Not Responded Followup",
  "Not Responded Customer-Unreachable": "Not Responded Followup",
  "Not Responded SP-Connected": "Not Responded Followup",
  "Not Responded SP-Unreachable": "Not Responded Followup",
  "Not Responded-Customer": "Not Responded Followup",
  "Not targeted customer": "Not Targeted Customer",
  "Not TG": "Not Targeted Customer",
  "Order Cancel Cust": "Order Cancel Followup",
  "Order Cancel Cust_Req": "Order Cancel Followup",
  "Order Cancel SP_Req": "Order Cancel SP",
  "Order Confirmation - Customer": "Order Confirmation-Customer",
  "Order Confirmation - Customer Unreachable": "Order Confirmation-Customer Unreachable",
  "Order Confirmation - SP": "Order Confirmation-SP",
  "Order Confirmation - SPro": "Order Confirmation-SP",
  "Order Confirmation - SP Unreachable": "Order Confirmation-SP Unreachable",
  "Order Confirmation - SPro Unreachable": "Order Confirmation-SP Unreachable",
  "Order Follow up Customer-Qry": "Order Follow Up Customer",
  "Order Follow up SP-Qry": "Order Follow Up SP",
  "Order Place": "Order Placed",
  "Order Placed": "Order Placed",
  "Order Placed, Not Required Now": "Order Placed",
  "Order Placed, Order Placed": "Order Placed",
  "Other Cleaning service": "Other Cleaning Service",
  "Other Cleaning service_Req": "Other Cleaning Service",
  "Others Crank Call Unusal": "Others Crank Call Unusual",
  "Others-Crank Call-Unusal": "Others Crank Call Unusual",
  "Out Of Area": "Out Of Area",
  "Out Of Area, Out Of Area": "Out Of Area",
  "Outbound Local Channel Res Err": "Outbound Local Channel Res Err",
  "Outbound Pre-Routing Drop": "Outbound Pre-Routing Drop",
  "Outside City Car": "Outside City Car",
  "Outside City Car_Qry": "Outside City Car",
  "Outside City Car_Req": "Outside City Car",
  "Package communication": "Package Communication",
  "Package offer": "Package Offer",
  "Painting Services": "Painting Services",
  "Personal Beauty Care": "Personal Beauty Care",
  "Personal Beauty Care_Qry": "Personal Beauty Care",
  "Personal Beauty Care_Req": "Personal Beauty Care",
  "Pest Control Service": "Pest Control Service",
  "Plumbing & Sanitary Servicing": "Plumbing & Sanitary Servicing",
  "Plumbing & Sanitary Servicing_Qry": "Plumbing & Sanitary Servicing",
  "Prank/Crank Caller": "Prank/crank Caller",
  "Price Shock": "Price Shock",
  "Process Order Follow up Custom": "Process Order Follow Up",
  "Process Order Follow up Customer-Connected": "Process Order Follow Up",
  "Process Order Follow up Customer-Unreachable": "Process Order Follow Up",
  "Process Order Follow up SP Connected": "Process Order Follow Up",
  "Process Order Follow up SP-Con": "Process Order Follow Up",
  "Process Order Follow up SP-Connected": "Process Order Follow Up",
  "Process Order Follow up SP-Unr": "Process Order Follow Up",
  "Process Order Follow up SP-Unreachable": "Process Order Follow Up",
  "Service_Process Order Follow up SP Connected": "Process Order Follow Up",
  "Rating Update SP": "Rating Update SP",
  "Refrigerator Repair Services": "Refrigerator Repair Services",
  "Refrigerator Repair Services_Comp": "Refrigerator Repair Services",
  "Refrigerator Repair Services_Qry": "Refrigerator Repair Services",
  "Refrigerator_Repair Services": "Refrigerator Repair Services",
  "Renovation & Decor": "Renovation & Decor",
  "Renovation & Decor_Req": "Renovation & Decor",
  "Reschedule Order Follow up Cus": "Reschedule Order Follow Up",
  "Reschedule Order Follow up Customer-Connected": "Reschedule Order Follow Up",
  "Reschedule Order Follow up Customer-Unreachable": "Reschedule Order Follow Up",
  "Reschedule Order Follow up SP": "Reschedule Order Follow Up",
  "Reschedule Order Follow up SP-Connected": "Reschedule Order Follow Up",
  "Reschedule Order Follow up SP-Unreachable": "Reschedule Order Follow Up",
  "Sale Made": "Sale Made",
  "Sales done": "Sales Done",
  "SBU Call": "SBU Call",
  "Schedule change Cus_Req": "Schedule Change Followup",
  "Schedule change SP_Req": "Schedule Change SP",
  "Schedule Due Customer-Connecte": "Schedule Due Followup",
  "Schedule Due Customer-Connected": "Schedule Due Followup",
  "Schedule Due Customer-Unreacha": "Schedule Due Followup",
  "Schedule Due Customer-Unreachable": "Schedule Due Followup",
  "Schedule Due SP-Connected": "Schedule Due Followup",
  "Schedule Due SP-Unreachable": "Schedule Due Followup",
  "Schedule Order Follow up Custo": "Schedule Order Follow Up",
  "Schedule Order Follow up Customer-Connected": "Schedule Order Follow Up",
  "Schedule Order Follow up Customer-Unreachable": "Schedule Order Follow Up",
  "Schedule Order Follow up SP-Co": "Schedule Order Follow Up",
  "Schedule Order Follow up SP-Connected": "Schedule Order Follow Up",
  "Schedule Order Follow up SP-Un": "Schedule Order Follow Up",
  "Schedule Order Follow up SP-Unreachable": "Schedule Order Follow Up",
  "Serve Due Customer-Connected": "Serve Due Followup",
  "Serve Due Customer-Unreachable": "Serve Due Followup",
  "Serve Due SP-Connected": "Serve Due Followup",
  "Serve Due SP-Unreachable": "Serve Due Followup",
  "Sheba shop": "Sheba Shop",
  "Sheba XYZ Transfer Call": "Sheba XYZ Transfer Call",
  "sManager": "sManager",
  "sManager App-Complaint (Something Went Wrong)": "sManager",
  "Service Provider": "SP",
  "Service Provider, Not Required Now": "SP",
  "SP change SP": "SP Change SP",
  "SP change SP_Req": "SP Change SP",
  "SP Onboard": "SP Onboard",
  "SP Onboard_Req": "SP Onboard",
  "sPay Package-Query": "sPay Package",
  "Survey Call - Customer Connected": "Survey Call-Customer Connected",
  "Survey Call - Customer Unreachable": "Survey Call-Customer Unreachable",
  "Survey feedback call": "Survey Feedback Call",
  "Switch Off": "Switch Off",
  "Tank and Pipe Cleaning": "Tank And Pipe Cleaning",
  "Tank and Pipe Cleaning _Req": "Tank And Pipe Cleaning",
  "Targeted csutomer": "Targeted Csutomer",
  "Test call": "Test Call",
  "Test call_Qry": "Test Call",
  "Test Disposition": "Test Disposition",
  "Test_Test Disposition": "Test Disposition",
  "Test_Others Crank Call Unusal": "Test Others Crank Call Unusual",
  "Test_Sheba XYZ Transfer Call": "Test Sheba XYZ Transfer Call",
  "Thai Aluminium, Glass Work_Req": "Thai Aluminium, Glass Work",
  "This is a test disposition": "This Is A Test Disposition",
  "Tourist Bus Rental": "Tourist Bus Rental",
  "Transfar_Printer Service": "Transfer Printer Service",
  "Transfar_Tranfer to sManager": "Transfer To sManager",
  "Treadmill Repair_Req": "Treadmill Repair",
  "TV Repair Services": "TV Repair Services",
  "TV Repair Services_Comp": "TV Repair Services",
  "TV Repair Services_Req": "TV Repair Services",
  "Unavabilable Service Quary": "Unavailable Service",
  "Unavailable service": "Unavailable Service",
  "Unavailable service_Qry": "Unavailable Service",
  "Unrechable": "Unreachable",
  "Washing Machine Servicing": "Washing Machine Servicing",
  "Washing Machine Servicing_Comp": "Washing Machine Servicing",
  "Washing Machine Servicing_Qry": "Washing Machine Servicing",
  "Washing Machine Servicing_Req": "Washing Machine Servicing",
  "Washing Machine_Servicing": "Washing Machine Servicing",
  "Water Purifier Servicing": "Water Purifier Servicing",
  "Water Purifier Servicing_Req": "Water Purifier Servicing",
  "Wrap-up Missing": "Wrap-Up Missing",
};

function normalizeWrapupKey(raw: string): string {
  return raw.trim().replace(/\s+/g, ' ').toLowerCase();
}

function normalizeWrapupLooseKey(raw: string): string {
  return raw.trim().replace(/[\s_-]+/g, ' ').toLowerCase();
}

const DEFAULT_WRAPUP_NORMALIZED_MAP = new Map<string, string>();
const DEFAULT_WRAPUP_LOOSE_MAP = new Map<string, string>();
for (const [k, v] of Object.entries(DEFAULT_WRAPUP_CANONICAL_RULES)) {
  const nk = normalizeWrapupKey(k);
  if (nk && !DEFAULT_WRAPUP_NORMALIZED_MAP.has(nk)) {
    DEFAULT_WRAPUP_NORMALIZED_MAP.set(nk, v);
  }
  const lk = normalizeWrapupLooseKey(k);
  if (lk && !DEFAULT_WRAPUP_LOOSE_MAP.has(lk)) {
    DEFAULT_WRAPUP_LOOSE_MAP.set(lk, v);
  }
}

/**
 * Returns the canonical mapped Wrap-up label from the default mapping table
 * (exact match first, then case/whitespace-normalized match, then separator-normalized match),
 * or undefined if unknown.
 */
export function getDefaultWrapupTarget(raw: string): string | undefined {
  if (!raw) return undefined;
  if (Object.prototype.hasOwnProperty.call(DEFAULT_WRAPUP_CANONICAL_RULES, raw)) {
    return DEFAULT_WRAPUP_CANONICAL_RULES[raw];
  }
  const nk = normalizeWrapupKey(raw);
  if (!nk) return undefined;
  const direct = DEFAULT_WRAPUP_NORMALIZED_MAP.get(nk);
  if (direct !== undefined) return direct;
  return DEFAULT_WRAPUP_LOOSE_MAP.get(normalizeWrapupLooseKey(raw));
}

const CUSTOM_WRAPUP_NORM_CACHE = new WeakMap<WrapupMapping, Map<string, string>>();

function getCustomNormMap(customMap: WrapupMapping): Map<string, string> {
  let cached = CUSTOM_WRAPUP_NORM_CACHE.get(customMap);
  if (cached) return cached;
  cached = new Map<string, string>();
  for (const [k, v] of Object.entries(customMap)) {
    if (typeof v !== 'string') continue;
    const nk = normalizeWrapupKey(k);
    if (nk && !cached.has(nk)) cached.set(nk, v);
  }
  CUSTOM_WRAPUP_NORM_CACHE.set(customMap, cached);
  return cached;
}

/**
 * Resolves a raw Disposition / Wrap-Up value to its single unified canonical label,
 * honoring explicit customMap overrides first and falling back to default canonical
 * and Auto/Dial consolidation rules.
 */
export function resolveConsolidatedDisposition(
  raw: string | null | undefined,
  customMap?: WrapupMapping | null
): string {
  if (!raw) return '';
  const clean = raw.trim().replace(/\s+/g, ' ');
  if (!clean) return '';

  if (customMap) {
    if (Object.prototype.hasOwnProperty.call(customMap, raw)) {
      const v = customMap[raw];
      return typeof v === 'string' ? v.trim().replace(/\s+/g, ' ') : clean;
    }
    if (Object.prototype.hasOwnProperty.call(customMap, clean)) {
      const v = customMap[clean];
      return typeof v === 'string' ? v.trim().replace(/\s+/g, ' ') : clean;
    }
    const normHit = getCustomNormMap(customMap).get(normalizeWrapupKey(clean));
    if (normHit !== undefined) {
      return normHit.trim().replace(/\s+/g, ' ');
    }
  }

  const def = getDefaultWrapupTarget(clean);
  return def !== undefined ? def : clean;
}

const WRAPUP_MAP_STORAGE_KEY = 'telesales_wrapup_custom_map_v1';

export function loadSavedWrapupMapping(): WrapupMapping {
  try {
    if (typeof localStorage === 'undefined') return { ...DEFAULT_WRAPUP_MAPPING };
    const raw = localStorage.getItem(WRAPUP_MAP_STORAGE_KEY);
    if (raw === null) return { ...DEFAULT_WRAPUP_MAPPING };
    const parsed = JSON.parse(raw) as unknown;
    if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) {
      return { ...DEFAULT_WRAPUP_MAPPING };
    }
    const out: WrapupMapping = {};
    for (const [k, v] of Object.entries(parsed as Record<string, unknown>)) {
      if (typeof v === 'string' && v !== k) {
        out[k] = v;
      }
    }
    return out;
  } catch {
    return { ...DEFAULT_WRAPUP_MAPPING };
  }
}

export function saveWrapupMapping(map: WrapupMapping): void {
  try {
    if (typeof localStorage === 'undefined') return;
    localStorage.setItem(WRAPUP_MAP_STORAGE_KEY, JSON.stringify(map));
  } catch {
    // Ignore storage quota errors
  }
}

function toTitleCaseClean(input: string): string {
  return input
    .trim()
    .replace(/\s+/g, ' ')
    .split(' ')
    .map((word) => {
      if (!word) return word;
      if (word.includes('-')) {
        return word
          .split('-')
          .map((part) => (part ? part[0].toUpperCase() + part.slice(1).toLowerCase() : part))
          .join('-');
      }
      return word[0].toUpperCase() + word.slice(1).toLowerCase();
    })
    .join(' ');
}

/**
 * Automatically builds a Wrap-up Description standardization mapping from unique values.
 * Groups case/spacing/hyphen variants together and picks the cleanest canonical label.
 */
export function buildAutoWrapupMapping(items: UniqueWrapupItem[]): WrapupMapping {
  const nextMap: WrapupMapping = {};
  const groups = new Map<string, UniqueWrapupItem[]>();

  for (const item of items) {
    if (!item.value) continue;
    const defaultTarget = getDefaultWrapupTarget(item.value);
    if (defaultTarget !== undefined) {
      if (defaultTarget !== item.value) {
        nextMap[item.value] = defaultTarget;
      }
      continue;
    }
    if (item.value === 'Wrap-up Missing') continue;
    const key = item.value
      .trim()
      .replace(/[\s_-]+/g, ' ')
      .toLowerCase();
    if (!key) continue;
    const list = groups.get(key);
    if (list) list.push(item);
    else groups.set(key, [item]);
  }

  groups.forEach((variants) => {
    // Pick best representative label: prefer mixed/Title Case without extra spaces, then highest count
    let best = variants[0];
    let bestScore = -1;
    for (const v of variants) {
      const clean = v.value.trim().replace(/\s+/g, ' ');
      const hasUpper = /[A-Z]/.test(clean);
      const hasLower = /[a-z]/.test(clean);
      const isMixedCase = hasUpper && hasLower;
      const hasCleanSpacing = v.value === clean;
      const score =
        (isMixedCase ? 1_000_000 : 0) +
        (hasCleanSpacing ? 100_000 : 0) +
        v.count;
      if (score > bestScore) {
        bestScore = score;
        best = v;
      }
    }

    const cleanBest = best.value.trim().replace(/\s+/g, ' ');
    const isAllUpperOrLower =
      cleanBest === cleanBest.toUpperCase() || cleanBest === cleanBest.toLowerCase();
    const canonical = isAllUpperOrLower ? toTitleCaseClean(cleanBest) : cleanBest;

    for (const v of variants) {
      if (v.value !== canonical) {
        nextMap[v.value] = canonical;
      }
    }
  });

  return nextMap;
}

