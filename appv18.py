#perfect word doc + all the features
#final final pakka final. proper loan note done. thank u <3
#used with mainv2.py
#no need to upload here.
import streamlit as st
import pandas as pd
import subprocess
from datetime import datetime
from docx import Document
from docx.shared import Pt
from io import BytesIO
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import RGBColor
from docx.oxml.ns import nsdecls
from docx.oxml import parse_xml
import random
import string
from docx.enum.table import WD_TABLE_ALIGNMENT


# ---------- Helper Functions ----------
def calculate_age(dob_str):
    try:
        dob = datetime.strptime(dob_str, "%Y-%m-%d")
        today = datetime.today()
        
        # Calculate year difference
        age = today.year - dob.year
        
        # If today's month/day is before dob's month/day, subtract 1 from age
        if (today.month, today.day) < (dob.month, dob.day):
            age -= 1
        
        return age
    except Exception as e:
        print(f"Error calculating age for dob '{dob_str}': {e}")
        return None


# Helper: format customer data to readable text
def dict_to_text(data):
    return '\n'.join([f"{key}: {value}" for key, value in data.items() if value])

def generate_delegation_eligibility_note(customer_data, eligible_loan_data):
    margin_based_amt = float(customer_data.get("AUTO_COSTLESSMARGIN", 0))
    repayment_cap = eligible_loan_data.get("h", 0)
    requested_amt = float(customer_data.get("LOAN_AMTREQD", 0))
    eligible_amt = eligible_loan_data.get("eligible_loan", 0)

    total_value = margin_based_amt * 100 / 90

    return f"""
Delegation: Four-wheeler vehicle Loan upto Rs. 100.00 lacs under {customer_data.get("LOAN_SCHEME")} Scheme is within the delegation of RLP headed by AGM as per Loan Policy Guidelines

Eligibility Calculation:
1. Amt based on margin (90% of value Rs. {total_value:,.0f}): Rs. {margin_based_amt:,.2f}/-
2. Amt based on repayment capacity: Rs. {repayment_cap:.2f} lakh/-
3. Loan requested: Rs. {requested_amt:,.0f}/-
4. Eligible Loan Amount: Rs. {eligible_amt:.2f} lakh/-
"""

def generate_observation_table_data(customer_data, eligible_loan_data):
    roi = f"EBLR+0.40% (Premium) i.e. Effective ROI of {customer_data.get('LOAN_INTRATE', 'N/A')} % p.a."
    vehicle = customer_data.get("AUTO_MODEL", "N/A")
    security = f"Hypothecation of the Four wheeler new” {vehicle}"

    tenure = customer_data.get("LOAN_TERM", "N/A")
    emi = round(float(eligible_loan_data.get("g", 0)) * 100000 / 12, 2)
    repayment = f"{tenure} months with an EMI of Rs. {emi:,.2f}\nDue to annual reset of EBLR borrower has to undertake to pay at the end of loan period..."

    disbursement = "Directly along with the margin money to the vendor/dealer by way of DD/ PO /RTGS"
    processing = "As applicable as per bank guidelines"

    security_docs = [
        "AD -02 (A)-letter of general lien and set off",
        "AD-09(M)- letter of continuity",
        "SD-24(New) EBLR interest Agreement",
        "SD-10(Modified) Hypo. of vehicles agreement",
        "KYC documents",
        "Appropriate DP Note",
        "Undertaking for disclosure to CIC from borrowers/guarantors",
        "Undertaking for disclosure to CIBIL from borrowers/guarantors",
        "Form No 29, 30 & 28, 35 as stipulated in IC 00362-2016 duly signed by the applicant.",
        "CIBIL and NeSL -Consent to be given by applicant /guarantor.",
        "Noting of Bank Lien with RTA",
        "ensure that RTO Registration should be for personal use only.",
        "Letter of lieu."
    ]

    return [
        ("Interest Rate", roi),
        ("Security", security),
        ("Repayment Schedule", repayment),
        ("Disbursement", disbursement),
        ("Processing fees", processing),
        ("Delegated Authority", "RLP Head"),
        ("Deviation", "Nil"),
        ("Personal Guarantee", "Nil"),
        ("Security Documents", "\n".join(["▪ " + doc for doc in security_docs]))
    ]

def get_terms_and_conditions_numbered():
    return [
        "The validity of sanction shall be 6 months from the date of sanction.",
        "As per IC 1122 dtd 15/03/2018 & IC 1126 dtd, Aadhaar number of the applicants is to authenticated through E-Kyc mandatorily, disbursing branch to comply with it before disbursement, for both the applicants.",
        "Loan application form, CIF, and any other documents should be filled completely and duly signed and acknowledged by the applicants. KYC documents, Financial documents should be self attested by the applicants and verified with originals by bank officials. Branch to obtain latest electricity bill of current residence prior to disbursement.",
        "In the case of new borrowers, enhanced due diligence to be undertaken by personal visit to the place of residence/business/office by Branch officials themselves independently and to make thorough enquiries. In such cases, a thorough scrutiny and authenticity of the bank account statement to be carried out by branch officials. If necessary, a visit to be made to the bank where the accounts are maintained.",
        "Prior to disbursement branch to ensure that the quotation / pro forma invoice for the particular new Four Wheeler Car is verified and genuineness to be ascertained.",
        "Margin money to be brought up front. Disbursing Branch to ensure a margin of 10% of total Onraod price (includes Ex show room, Road tax, Insurance, Accessories Registration charges) is maintained at the time of disbursement.",
        "Loan to be disbursed directly to Dealer by pay order. Borrower to bring in upfront margin. All originals receipt to be obtained by the branch and held on record.",
        "Satisfactory CPV report of applicant and genuineness of car dealer quotation(proforma invoice) to be obtained before disbursement of loan.",
        "Prior to disbursement branch to obtain undertaking from applicant that their name or name of their firms in which they are proprietor/partner/director/authorized signatory does not appear in defaulters/willful defaulters/suit filed/CFR/ECGC/SAL list.",
        "Branch to ensure that EMIs should be deducted from ACTIVE account by way of Auto recovery /Standing Instructions/ NACH mandate. Branch to explore possibility of maintaining amount to the tune of 3 months’ EMI in operative SB account of applicants with our Branch.",
        "Branch to obtain Form No. 29, 30 and 35 duly discharged by the borrower.",
        "Format of the letter to be obtained by the borrower signing Form 29 & 30 in blank.",
        "RTO registration should be for personal use only. Purchasing of vehicle for taxi purpose / commercial purpose is not permitted.",
        "Branch to inspect the vehicle and ascertain that the vehicle for which loan is sanctioned is purchased and our Hypothecation charge is noted with RTO.",
        "Entire loan commencing from succeeding month of disbursement of the loan should be repaid in 84 months.",
        "Break period interest i.e. interest from date of first disbursement up to last date of the month to be collected in advance at the time of disbursement from the customer, preferably in the operative account and credited in the loan account on interest application date.",
        "The disbursement along with margin will be made directly in the name of the Authorized Dealer as per Performa Invoice/ Seller (in case of old 4-Wheeler) by issuing a PO/DD or through NEFT/RTGS. Branches should not charge commission on this PO/DD/NEFT/RTGS.",
        "The branch to release the loan proceeds by way of pay order/e-remittance to the dealer directly with a covering letter. The letter is to be handed over to the dealer by the branch officials in person against proper acknowledgement. After taking delivery of the vehicle by the party, branch to verify the invoice for details like name of borrower, type of vehicle, make, engine and chassis number, etc.",
        "Post disbursement inspection report of branch should also cover all formalities under Union Miles Scheme and details of documents obtained.",
        "Original receipts to be obtained by the branch and held on record.",
        "Vehicle to be insured with bank Clause as per extent guidelines & duly signed Blank TCO/TCR to be held on record. Branch to ensure that periodically review/renewal note is submitted to respective delegated authority.",
        "The details of the vehicle should be fed correctly in FINACLE. The security should be necessarily marked as ‘Prime’ security and actual cost of the vehicle along with margin provided by the borrower should be entered.",
        "Bank’s charge to be registered with ROC within the stipulated time i.e. within 30 days of documents.",
        "The vehicle financed to be hypothecated in favor of the bank and Bank’s lien/hypothecation over the vehicle should be registered with Local Regional Transport Authority. Copy of Registration Certificate evidencing of Bank’s lien to be held on record.",
        "Clause regarding disclosure to CIBIL to be incorporated as per extant guidelines.",
        "Guidelines on due diligence as per I.C. no. xxx dated 14.06.20xx to be followed by the branch (For monitoring and post disbursement aspects).",
        "As VAHAN motor vehicle registry is integrated with CERSAI, registration of charges relating to motor vehicle is to be made only on the VAHAN registry and not on CERSAI. Any vehicle registered with VAHAN registry shall deemed to be registered with CERSAI for the purpose of SARFAESI Act, 2002.",
        "Processing fee applicable.",
        "Branch to take additional documents as stipulated in RBD IC No. 152-2015 dtd 24.07.2015.",
        "All terms and conditions from time to time on Union Miles Scheme to be complied with."
    ]

def create_applicant_details_table_part2(customer_data):
    """Create applicant details table for Streamlit and Word output"""

    age = calculate_age(customer_data.get('DOB', ''))
    if age is None:
        age = "N/A"

    applicant_details = {
        "Particulars": [
            "Application no",
            "Name",
            "Age", 
            "Date of Birth",
            "Occupation",
            "Address",
            "Request",
            "Loan Amount Requested"
        ],
        "Details": [
            str(customer_data.get("APPNO", "N/A")),
            f"{customer_data.get('FNAME', 'N/A')} {customer_data.get('LNAME', 'N/A')}",
            f"{age} years",
            customer_data.get("DOB", "N/A"),
            customer_data.get("OCCUPATION", "N/A"),
            f"{customer_data.get('ADDRESS1', '')}, {customer_data.get('ADDRESS2', '')}, {customer_data.get('CITY', '')}, {customer_data.get('STATE', '')} - {customer_data.get('ZIP', '')}",
            f"Purchase of {customer_data.get('AUTO_MAKE', 'N/A')} {customer_data.get('AUTO_MODEL', 'N/A')}",
            f"Rs {customer_data.get('LOAN_AMTREQD', 'N/A')}"
        ]
    }

    return applicant_details

def create_applicant_details_table(customer_data, eligible_loan_amount):
    """Create applicant details table for Streamlit and Word output"""

    age = calculate_age(customer_data.get('DOB', ''))
    if age is None:
        age = "N/A"

    applicant_details = {
        "Particulars": [
            "Application no",
            "Name",
            "Age", 
            "Date of Birth",
            "Occupation",
            "Address",
            "Request",
            "Loan Amount Requested",
            "Eligible Loan Amount"
        ],
        "Details": [
            str(customer_data.get("APPNO", "N/A")),
            f"{customer_data.get('FNAME', 'N/A')} {customer_data.get('LNAME', 'N/A')}",
            f"{age} years",
            customer_data.get("DOB", "N/A"),
            customer_data.get("OCCUPATION", "N/A"),
            f"{customer_data.get('ADDRESS1', '')}, {customer_data.get('ADDRESS2', '')}, {customer_data.get('CITY', '')}, {customer_data.get('STATE', '')} - {customer_data.get('ZIP', '')}",
            f"Purchase of {customer_data.get('AUTO_MAKE', 'N/A')} {customer_data.get('AUTO_MODEL', 'N/A')}",
            f"Rs {customer_data.get('LOAN_AMTREQD', 'N/A')}",
            f"Rs {eligible_loan_amount:.2f} lakhs"
        ]
    }

    return applicant_details


#word doc creation
from docx import Document
from docx.shared import Pt
from io import BytesIO

def create_word_document(customer_data, background, request, cibil, roi_table, cost_table, margin_text, eligible_loan_data, terms_text,delegation_note, observation_data,loan_amt, scheme, term, rate, cust, vehicle,today):
    from docx import Document
    from docx.shared import Inches, Pt, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.section import WD_SECTION
    from docx.oxml.shared import OxmlElement, qn
    from docx.oxml.ns import nsdecls
    from docx.oxml import parse_xml
    from io import BytesIO
    import random
    import string
    from datetime import datetime
    
    doc = Document()
    
    # Set up sections and page formatting
    section = doc.sections[0]
    
    # Set page margins
    section.top_margin = Inches(1.3)  # Extra space for header
    section.bottom_margin = Inches(1.1)  # Extra space for footer
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)
    
    # Add header
    header = section.header
    header_para = header.paragraphs[0]
    header_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # Add logo placeholder
    run = header_para.add_run()
    run.add_picture("C:\\Users\\User\\Downloads\\ubilogo.png", width=Inches(5.0))

    
    # Add bank name and address in header
    header_run = header_para.add_run('\nUnion Bank of India\nDIT, Union Bank of India\nOpposite Powai, New Mhada Colony, Savarkar Nagar, Chandivali, Powai\nMumbai, Maharashtra - 400072\n')
    header_run.font.name = 'Calibri'
    header_run.font.size = Pt(9)
    header_run.font.bold = True
    header_run.font.color.rgb = RGBColor(0, 0, 0)
    
    # Add horizontal line under header
    header_para.add_run('_' * 80).font.color.rgb = RGBColor(0, 0, 0)  # Changed to black
    
    # Add footer with page numbers
    footer = section.footer
    footer_para = footer.paragraphs[0]
    footer_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    footer_run = footer_para.add_run("Page ")
    footer_run.font.name = 'Calibri'
    footer_run.font.size = Pt(9)
    footer_run.font.color.rgb = RGBColor(0, 0, 0)
    
    # Add page number field
    fldXml = r'<w:fldSimple w:instr="PAGE" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>'
    fldXml_element = parse_xml(fldXml)
    footer_para._p.append(fldXml_element)
    
    # Add border to all pages - changed to black
    sectPr = section._sectPr
    pgBorders = parse_xml(r'<w:pgBorders xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:offsetFrom="page"><w:top w:val="single" w:sz="12" w:space="24" w:color="000000"/><w:left w:val="single" w:sz="12" w:space="24" w:color="000000"/><w:bottom w:val="single" w:sz="12" w:space="24" w:color="000000"/><w:right w:val="single" w:sz="12" w:space="24" w:color="000000"/></w:pgBorders>')
    sectPr.append(pgBorders)
    
    # Title with professional formatting
    title = doc.add_heading("Retail Loan Appraisal Note", 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_run = title.runs[0]
    title_run.font.name = 'Calibri'
    title_run.font.size = Pt(18)
    title_run.font.bold = True
    title_run.font.color.rgb = RGBColor(0, 0, 0)

    # Generate random reference number
    def generate_ref_number():
        return 'UBI/VL/' + ''.join(random.choices(string.ascii_uppercase + string.digits, k=8))

    # Add date and reference number section
    date_ref_para = doc.add_paragraph()
    date_ref_para.paragraph_format.space_after = Pt(12)

    # Left side - Today's date
    left_run = date_ref_para.add_run(f"Date: {datetime.now().strftime('%d/%m/%Y')}")
    left_run.font.name = 'Calibri'
    left_run.font.size = Pt(11)
    left_run.font.bold = True

    # Add tabs to push ref number to right
    date_ref_para.add_run('\t\t\t\t\t\t\t')

    # Right side - Reference number
    ref_run = date_ref_para.add_run(f"Ref No: {generate_ref_number()}")
    ref_run.font.name = 'Calibri'
    ref_run.font.size = Pt(11)
    ref_run.font.bold = True
    
    # Create a single-cell table for scheme name and loan proposal inside a black border
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cell = table.cell(0, 0)

    # Set black border using XML
    tbl = table._element
    tblPr = tbl.tblPr
    tblBorders = OxmlElement('w:tblBorders')

    for border in ['top', 'left', 'bottom', 'right']:
        border_elem = OxmlElement(f'w:{border}')
        border_elem.set(qn('w:val'), 'single')
        border_elem.set(qn('w:sz'), '12')  # thickness
        border_elem.set(qn('w:space'), '0')
        border_elem.set(qn('w:color'), '000000')  # black
        tblBorders.append(border_elem)

    tblPr.append(tblBorders)

    # Fetch data
    scheme_name = eligible_loan_data.get('scheme_name', customer_data.get('LOAN_SCHEME', 'N/A'))
    loan_amount = customer_data.get('LOAN_AMTREQD', 'N/A')
    tenure = customer_data.get('LOAN_TERM', 'N/A')
    car_model = customer_data.get('AUTO_MODEL', 'N/A')
    customer_name = f"{customer_data.get('FNAME', 'N/A')} {customer_data.get('LNAME', 'N/A')}"

    # Add scheme name (center aligned)
    scheme_para = cell.paragraphs[0]
    scheme_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    scheme_run = scheme_para.add_run(f"{scheme_name.upper()}\n")
    scheme_run.font.name = 'Calibri'
    scheme_run.font.size = Pt(12)
    scheme_run.font.bold = True
    scheme_run.font.color.rgb = RGBColor(0, 0, 0)

    # Add proposal of loan (justified)
    proposal_para = cell.add_paragraph()
    proposal_para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    proposal_text = (
        f"Proposal of term loan of Rs {loan_amount} repayable in {tenure} months "
        f"under scheme {scheme_name} for purchase of car {car_model} "
        f"in favour of {customer_name} for personal use."
    )
    proposal_run = proposal_para.add_run(proposal_text)
    proposal_run.font.name = 'Calibri'
    proposal_run.font.size = Pt(12)
    proposal_run.font.bold = True
    proposal_run.font.color.rgb = RGBColor(0, 0, 0)

    # Add Applicant Details Table
    applicant_heading = doc.add_heading("Applicant Details:", level=1)
    applicant_heading.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Apply spacing before and after
    applicant_heading.paragraph_format.space_before = Pt(18)  # Adds clear gap from table above
    applicant_heading.paragraph_format.space_after = Pt(10)   # Adds gap before table below

    # Style the run
    applicant_heading_run = applicant_heading.runs[0]
    applicant_heading_run.font.name = 'Calibri'
    applicant_heading_run.font.size = Pt(16)
    applicant_heading_run.font.bold = True
    applicant_heading_run.font.color.rgb = RGBColor(0, 0, 0)

    
    # Create applicant details table
    applicant_details = create_applicant_details_table(customer_data, eligible_loan_data['eligible_loan'])
    
    applicant_table = doc.add_table(rows=1, cols=2)
    applicant_table.style = "Table Grid"
    applicant_table.alignment = WD_TABLE_ALIGNMENT.CENTER

    
    # Format table headers
    hdr_cells = applicant_table.rows[0].cells
    hdr_cells[0].text = "Particulars"
    hdr_cells[1].text = "Details"
    
    # Style header row
    for cell in hdr_cells:
        cell._tc.get_or_add_tcPr().append(parse_xml(r'<w:shd {} w:fill="D9E2F3"/>'.format(nsdecls('w'))))
        for paragraph in cell.paragraphs:
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in paragraph.runs:
                run.font.name = 'Calibri'
                run.font.size = Pt(14)  
                run.font.bold = True
                run.font.color.rgb = RGBColor(0, 0, 0)
    
    # Add applicant data rows
    for i in range(len(applicant_details["Particulars"])):
        row_cells = applicant_table.add_row().cells
        row_cells[0].text = str(applicant_details["Particulars"][i])
        row_cells[1].text = str(applicant_details["Details"][i])
        
        # Format data cells
        for cell in row_cells:
            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    run.font.name = 'Calibri'
                    run.font.size = Pt(14)  # Changed to 14pt
                    run.font.color.rgb = RGBColor(0, 0, 0)
                paragraph.paragraph_format.space_after = Pt(0)
    
    # Set column widths for applicant table
    for row in applicant_table.rows:
        row.cells[0].width = Inches(2.5)
        row.cells[1].width = Inches(4.0)
    
    # Add page break before "Brief Background" section
    # doc.add_page_break()

    # Section 1 - Background
    heading1 = doc.add_heading("1. Brief Background of the Applicant:", level=1)

    # Set formatting for the heading
    heading1.paragraph_format.space_before = Pt(12)  # space before heading
    heading1.paragraph_format.space_after = Pt(6)    # space after heading

    heading1_run = heading1.runs[0]
    heading1_run.font.name = 'Calibri'
    heading1_run.font.size = Pt(14)
    heading1_run.font.bold = True
    heading1_run.font.color.rgb = RGBColor(0, 0, 0)

    
    # para1 = doc.add_paragraph(background)
    # para1_format = para1.paragraph_format
    # para1_format.line_spacing = 1.15
    # para1_format.space_after = Pt(6)
    # para1_format.first_line_indent = Inches(0)  # Removed first line indent
    # for run in para1.runs:
    #     run.font.name = 'Calibri'
    #     run.font.size = Pt(12)  # Changed to 12pt
    #     run.font.color.rgb = RGBColor(0, 0, 0)

    for paragraph in background.split("\n\n"):
        para = doc.add_paragraph(paragraph.strip())
        para_format = para.paragraph_format
        para_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        para_format.line_spacing = 1.15
        para_format.space_before = Pt(0)
        para_format.space_after = Pt(8)
        para_format.first_line_indent = Inches(0)
        
        for run in para.runs:
            run.font.name = 'Calibri'
            run.font.size = Pt(12)
            run.font.color.rgb = RGBColor(0, 0, 0)

    
    # Section 2 - Present Request
    heading2 = doc.add_heading("2. Present Request:", level=1)
    # Set formatting for the heading
    heading2.paragraph_format.space_before = Pt(12)  # space before heading
    heading2.paragraph_format.space_after = Pt(6)    # space after heading
    heading2_run = heading2.runs[0]
    heading2_run.font.name = 'Calibri'
    heading2_run.font.size = Pt(14)
    heading2_run.font.bold = True
    heading2_run.font.color.rgb = RGBColor(0, 0, 0)
    
    para2 = doc.add_paragraph(request)  
    para2_format = para2.paragraph_format
    para2_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    para2_format.line_spacing = 1.15
    para2_format.space_after = Pt(6)
    para2_format.first_line_indent = Inches(0)  # Removed first line indent
    for run in para2.runs:
        run.font.name = 'Calibri'
        run.font.size = Pt(12)  # Changed to 12pt
        run.font.color.rgb = RGBColor(0, 0, 0)
    
    # Section 3 - CIBIL Analysis
    heading3 = doc.add_heading("3. CIBIL Analysis:", level=1)
    # Set formatting for the heading
    heading3.paragraph_format.space_before = Pt(12)  # space before heading
    heading3.paragraph_format.space_after = Pt(6)    # space after heading
    heading3_run = heading3.runs[0]
    heading3_run.font.name = 'Calibri'
    heading3_run.font.size = Pt(14)
    heading3_run.font.bold = True
    heading3_run.font.color.rgb = RGBColor(0, 0, 0)
    
    para3 = doc.add_paragraph(cibil)
    para3_format = para3.paragraph_format
    para3_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    para3_format.line_spacing = 1.15
    para3_format.space_after = Pt(6)
    para3_format.first_line_indent = Inches(0)  # Removed first line indent
    for run in para3.runs:
        run.font.name = 'Calibri'
        run.font.size = Pt(12)  # Changed to 12pt
        run.font.color.rgb = RGBColor(0, 0, 0)
    
  
    # Section 4 - Rate of Interest
    heading4 = doc.add_heading("4. Rate of Interest:", level=1)
    # Set formatting for the heading
    heading4.paragraph_format.space_before = Pt(12)  # space before heading
    heading4.paragraph_format.space_after = Pt(6)    # space after heading
    heading4_run = heading4.runs[0]
    heading4_run.font.name = 'Calibri'
    heading4_run.font.size = Pt(14)
    heading4_run.font.bold = True
    heading4_run.font.color.rgb = RGBColor(0, 0, 0)
    
    # ROI details
    for key, value in roi_table.items():
        roi_para = doc.add_paragraph()
        roi_run = roi_para.add_run(f"{key}: ")
        roi_run.font.bold = True
        roi_run.font.name = 'Calibri'
        roi_run.font.size = Pt(12)  # Changed to 12pt
        roi_run.font.color.rgb = RGBColor(0, 0, 0)
        
        value_run = roi_para.add_run(str(value))
        value_run.font.name = 'Calibri'
        value_run.font.size = Pt(12)  # Changed to 12pt
        value_run.font.color.rgb = RGBColor(0, 0, 0)
        
        roi_para.paragraph_format.line_spacing = 1.15
        roi_para.paragraph_format.space_after = Pt(3)
    
    # Add bullet points for ROI terms
    roi_bullets = doc.add_paragraph()
    roi_bullets.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    roi_bullets.style = 'List Bullet'
    roi_bullets.add_run("The external benchmark shall be reset at least once in three months, or any other frequency prescribed by loan officer.")
    roi_bullets.paragraph_format.line_spacing = 1.15
    for run in roi_bullets.runs:
        run.font.name = 'Calibri'
        run.font.size = Pt(12)  # Changed to 12pt
        run.font.color.rgb = RGBColor(0, 0, 0)
    
    roi_bullets2 = doc.add_paragraph()
    roi_bullets2.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    roi_bullets2.style = 'List Bullet'
    roi_bullets2.add_run("The spread will remain fixed for 3 years for the borrower. The first reset will be 3 years from the date of sanction and subsequent resets will be every 3 years from the last reset date.")
    roi_bullets2.paragraph_format.line_spacing = 1.15
    for run in roi_bullets2.runs:
        run.font.name = 'Calibri'
        run.font.size = Pt(12)  # Changed to 12pt
        run.font.color.rgb = RGBColor(0, 0, 0)
    
    roi_bullets3 = doc.add_paragraph()
    roi_bullets3.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    roi_bullets3.style = 'List Bullet'
    roi_bullets3.add_run("The premium/discount component will remain fixed till maturity of the loan.")
    roi_bullets3.paragraph_format.line_spacing = 1.15
    for run in roi_bullets3.runs:
        run.font.name = 'Calibri'
        run.font.size = Pt(12)  # Changed to 12pt
        run.font.color.rgb = RGBColor(0, 0, 0)
    
    # Section 5 - Cost Components
    heading5 = doc.add_heading("5. Details of Cost Components of the Vehicle:", level=1)
    # Set formatting for the heading
    heading5.paragraph_format.space_before = Pt(12)  # space before heading
    heading5.paragraph_format.space_after = Pt(6)    # space after heading
    heading5_run = heading5.runs[0]
    heading5_run.font.name = 'Calibri'
    heading5_run.font.size = Pt(14)
    heading5_run.font.bold = True
    heading5_run.font.color.rgb = RGBColor(0, 0, 0)
    
    # Cost table
    cost_intro = doc.add_paragraph("As per Proforma Invoice provided by the dealer, on-road price of the vehicle is detailed below:")
    cost_intro.paragraph_format.line_spacing = 1.15
    cost_intro.paragraph_format.space_after = Pt(6)
    for run in cost_intro.runs:
        run.font.name = 'Calibri'
        run.font.size = Pt(12)  # Changed to 12pt
        run.font.color.rgb = RGBColor(0, 0, 0)
    
    cost_table_doc = doc.add_table(rows=1, cols=2)
    cost_table_doc.style = "Table Grid"
    cost_table_doc.alignment = WD_TABLE_ALIGNMENT.CENTER
    
    # Format table headers
    hdr_cells = cost_table_doc.rows[0].cells
    hdr_cells[0].text = "Particulars"
    hdr_cells[1].text = "Amount (in Rs.)"
    
    # Style header row
    for cell in hdr_cells:
        cell._tc.get_or_add_tcPr().append(parse_xml(r'<w:shd {} w:fill="D9E2F3"/>'.format(nsdecls('w'))))
        for paragraph in cell.paragraphs:
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in paragraph.runs:
                run.font.name = 'Calibri'
                run.font.size = Pt(12)  # Changed to 12pt
                run.font.bold = True
                run.font.color.rgb = RGBColor(0, 0, 0)
    
    # Add cost data rows
    for i in range(len(cost_table["Particulars"])):
        row_cells = cost_table_doc.add_row().cells
        row_cells[0].text = str(cost_table["Particulars"][i])
        row_cells[1].text = str(cost_table["Amount(in Rs.)"][i])
        
        # Format data cells
        for cell in row_cells:
            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    run.font.name = 'Calibri'
                    run.font.size = Pt(12)  # Changed to 12pt
                    run.font.color.rgb = RGBColor(0, 0, 0)
                paragraph.paragraph_format.space_after = Pt(0)
        
        # Right align amount column
        row_cells[1].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    
    # Set column widths for cost table
    for row in cost_table_doc.rows:
        row.cells[0].width = Inches(4.5)
        row.cells[1].width = Inches(1.5)
    
    # Section 6 - Margin
    heading6 = doc.add_heading("6. Margin:", level=1)
    # Set formatting for the heading
    heading6.paragraph_format.space_before = Pt(12)  # space before heading
    heading6.paragraph_format.space_after = Pt(6)    # space after heading
    heading6_run = heading6.runs[0]
    heading6_run.font.name = 'Calibri'
    heading6_run.font.size = Pt(14)
    heading6_run.font.bold = True
    heading6_run.font.color.rgb = RGBColor(0, 0, 0)
    
    # Convert margin_text to bullet points if it's not already formatted
    margin_bullets = margin_text.split('\n') if isinstance(margin_text, str) else [margin_text]
    
    for bullet_text in margin_bullets:
        if bullet_text.strip():  # Only add non-empty lines
            margin_bullet = doc.add_paragraph()
            margin_bullet.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            margin_bullet.style = 'List Bullet'
            margin_bullet.add_run(bullet_text.strip())
            margin_bullet.paragraph_format.line_spacing = 1.15
            margin_bullet.paragraph_format.space_after = Pt(3)
            for run in margin_bullet.runs:
                run.font.name = 'Calibri'
                run.font.size = Pt(12)
                run.font.color.rgb = RGBColor(0, 0, 0)

    
    
    # Section 7 - Eligible Loan Calculation
    heading7 = doc.add_heading("7. Calculation of Eligible Loan Amount:", level=1)
    # Set formatting for the heading
    heading7.paragraph_format.space_before = Pt(12)  # space before heading
    heading7.paragraph_format.space_after = Pt(6)    # space after heading
    heading7_run = heading7.runs[0]
    heading7_run.font.name = 'Calibri'
    heading7_run.font.size = Pt(14)
    heading7_run.font.bold = True
    heading7_run.font.color.rgb = RGBColor(0, 0, 0)
    
    
    # Create eligible loan table with professional formatting
    loan_table = doc.add_table(rows=19, cols=3)  # Pre-create all rows
    loan_table.style = "Table Grid"
    loan_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    
    # Header row
    hdr_cells = loan_table.rows[0].cells
    hdr_cells[0].text = "Sr. No."
    hdr_cells[1].text = "Particulars"
    hdr_cells[2].text = "Amount (Rs. in lakh)"
    
    # Style header row
    for cell in hdr_cells:
        cell._tc.get_or_add_tcPr().append(parse_xml(r'<w:shd {} w:fill="D9E2F3"/>'.format(nsdecls('w'))))
        for paragraph in cell.paragraphs:
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in paragraph.runs:
                run.font.name = 'Calibri'
                run.font.size = Pt(12)
                run.font.bold = True
                run.font.color.rgb = RGBColor(0, 0, 0)  
    
    # Row 1-2: A (merged vertically)
    loan_table.rows[1].cells[0].text = "A"
    loan_table.rows[1].cells[1].text = "Self-employed/Firm/Company: Average Gross Annual Income as per last 2 years income tax returns (ITR)"
    loan_table.rows[1].cells[2].text = f"{eligible_loan_data['a']:.2f}"
    
    # Row 2: Second part of A description
    loan_table.rows[2].cells[1].text = "Salaried: Income as per latest salary slip/pension x 12 or income as per latest income tax return (ITR) (Refer Para 11.4 for details) Note: Gross pension income should not be more than 50% of present gross income"
    
    # Merge A cells vertically (rows 1-2)
    loan_table.rows[1].cells[0].merge(loan_table.rows[2].cells[0])
    loan_table.rows[1].cells[2].merge(loan_table.rows[2].cells[2])
    
    # Row 3-5: B (merged vertically)
    loan_table.rows[3].cells[0].text = "B"
    loan_table.rows[3].cells[1].text = "Self-employed: Average of tax paid as per last 2 years ITRs"
    loan_table.rows[3].cells[2].text = f"{eligible_loan_data['b']:.2f}"
    
    loan_table.rows[4].cells[1].text = "Salaried: Tax as per latest salary slip (as used in A) x 12 or tax as per latest income tax return (ITR)"
    loan_table.rows[5].cells[1].text = "Firm/Company: no tax to be deducted separately as net profit is arrived after tax"
    
    # Merge B cells vertically (rows 3-5)
    loan_table.rows[3].cells[0].merge(loan_table.rows[4].cells[0])
    loan_table.rows[4].cells[0].merge(loan_table.rows[5].cells[0])
    loan_table.rows[3].cells[2].merge(loan_table.rows[4].cells[2])
    loan_table.rows[4].cells[2].merge(loan_table.rows[5].cells[2])
    
    # Row 6: C
    loan_table.rows[6].cells[0].text = "C"
    loan_table.rows[6].cells[1].text = "Income net of taxes i.e. C = A-B"
    loan_table.rows[6].cells[2].text = f"{eligible_loan_data['c']:.2f}"
    
    # Row 7-8: D (merged vertically)
    loan_table.rows[7].cells[0].text = "D"
    loan_table.rows[7].cells[1].text = "Salaried & self-employed: Total of all annual outgoes like EMIs, life/medical insurance premium, contribution to PPF/PF etc which are recurring in nature\nNote: Voluntary investments such as VPF, MF, etc need not be considered for calculations if the applicant gives an undertaking to stop the same."
    loan_table.rows[7].cells[2].text = f"{eligible_loan_data['d']:.2f}"
    
    loan_table.rows[8].cells[1].text = "Company/Firm: Principal amount of existing loan to be deducted as net profit is being considered i.e interest is factored in P & L account."
    
    # Merge D cells vertically (rows 7-8)
    loan_table.rows[7].cells[0].merge(loan_table.rows[8].cells[0])
    loan_table.rows[7].cells[2].merge(loan_table.rows[8].cells[2])
    
    # Row 9: E
    loan_table.rows[9].cells[0].text = "E"
    loan_table.rows[9].cells[1].text = "Amount for sustenance % of C (as per Para 12)"
    loan_table.rows[9].cells[2].text = f"{eligible_loan_data['e']:.2f}"
    
    # Row 10: F
    loan_table.rows[10].cells[0].text = "F"
    loan_table.rows[10].cells[1].text = "Max. annual surplus available for repayment of proposed loan F = C- (D+E)"
    loan_table.rows[10].cells[2].text = f"{eligible_loan_data['f']:.2f}"
    
    # Row 11: G
    loan_table.rows[11].cells[0].text = "G"
    loan_table.rows[11].cells[1].text = "Maximum EMI allowed for the proposed loan G = F/12"
    loan_table.rows[11].cells[2].text = f"{eligible_loan_data['g']:.2f}"
    
    # Row 12: Working header (merged across all columns)
    loan_table.rows[12].cells[0].text = "Working of eligible quantum of loan"
    merged_cell = loan_table.rows[12].cells[0].merge(loan_table.rows[12].cells[1])
    merged_cell.merge(loan_table.rows[12].cells[2])
    
    # Style working header
    loan_table.rows[12].cells[0]._tc.get_or_add_tcPr().append(parse_xml(r'<w:shd {} w:fill="E7E6E6"/>'.format(nsdecls('w'))))
    
    # Row 13-15: H (merged vertically)
    loan_table.rows[13].cells[0].text = "H"
    loan_table.rows[13].cells[1].text = "Self-employed: Calculate the eligible quantum of loan based on the maximum possible EMI so that the entire loan is liquidated by the end of the tenure"
    loan_table.rows[13].cells[2].text = f"{eligible_loan_data['h']:.2f}"
    
    loan_table.rows[14].cells[1].text = "Salaried: The maximum possible EMI is to be calculated separately for the period during service (I) and post retirement (II) as EMI (1) and EMI (II) respectively. EMI (II) not to be more than 1.5 times of EMI (I) This condition will avoid the cases where EMI (I) is less than the interest charged on the loan account during service tenure (I). Based on these EMIs, the loan amount is to be calculated such that the entire loan is liquidated by the end of the tenure"
    
    loan_table.rows[15].cells[1].text = "Firm: Calculate the eligible quantum of loan based on maximum possible EMI so that the entire loan is liquidated by the end of the tenure"
    
    # Merge H cells vertically (rows 13-15)
    loan_table.rows[13].cells[0].merge(loan_table.rows[14].cells[0])
    loan_table.rows[14].cells[0].merge(loan_table.rows[15].cells[0])
    loan_table.rows[13].cells[2].merge(loan_table.rows[14].cells[2])
    loan_table.rows[14].cells[2].merge(loan_table.rows[15].cells[2])
    
    # Row 16: I
    loan_table.rows[16].cells[0].text = "I"
    loan_table.rows[16].cells[1].text = "Cost of Vehicle proposed to be purchased less margin"
    loan_table.rows[16].cells[2].text = f"{eligible_loan_data['i']:.2f}"
    
    # Row 17: J
    loan_table.rows[17].cells[0].text = "J"
    loan_table.rows[17].cells[1].text = "Loan amount requested by the borrower"
    loan_table.rows[17].cells[2].text = f"{eligible_loan_data['j']:.2f}"
    
    # Row 18: Final result (merged first two columns)
    loan_table.rows[18].cells[0].text = "Eligible loan quantum = Lower of H, I, J"
    loan_table.rows[18].cells[0].merge(loan_table.rows[18].cells[1])
    loan_table.rows[18].cells[2].text = f"{eligible_loan_data['eligible_loan']:.2f}"
    
    # Style final result row
    loan_table.rows[18].cells[0]._tc.get_or_add_tcPr().append(parse_xml(r'<w:shd {} w:fill="C5D9F1"/>'.format(nsdecls('w'))))
    loan_table.rows[18].cells[2]._tc.get_or_add_tcPr().append(parse_xml(r'<w:shd {} w:fill="C5D9F1"/>'.format(nsdecls('w'))))
    
    # Format all table cells
    for row_idx, row in enumerate(loan_table.rows):
        for cell_idx, cell in enumerate(row.cells):
            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    run.font.name = 'Calibri'
                    run.font.size = Pt(12) if len(run.text) > 100 else Pt(12)
                    run.font.color.rgb = RGBColor(0, 0, 0)
                    
                    # Make certain values bold
                    if row_idx in [6, 9, 10, 11, 13, 18] and cell_idx == 2:
                        run.font.bold = True
                    elif row_idx == 18 and cell_idx == 0:
                        run.font.bold = True
                    elif row_idx == 12:
                        run.font.bold = True
                
                paragraph.paragraph_format.space_after = Pt(0)
                if cell_idx == 2:  # Amount column
                    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # Set column widths for loan table
    for row in loan_table.rows:
        row.cells[0].width = Inches(0.8)  # Sr. No column
        row.cells[1].width = Inches(4.5)  # Particulars column
        row.cells[2].width = Inches(1.5)  # Amount column
    
    # Section 8 - Delegation & Eligibility
    heading8 = doc.add_heading("8. Delegation & Eligibility Calculation", level=1)
    # Set formatting for the heading
    heading8.paragraph_format.space_before = Pt(12)  # space before heading
    heading8.paragraph_format.space_after = Pt(4)    # space after heading
    heading8_run = heading8.runs[0]
    heading8_run.font.name = 'Calibri'
    heading8_run.font.size = Pt(14)
    heading8_run.font.bold = True
    heading8_run.font.color.rgb = RGBColor(0, 0, 0)

    # para = doc.add_paragraph(delegation_note)
    # para.paragraph_format.line_spacing = 1.15
    # para.paragraph_format.space_before = Pt(0)
    # para.paragraph_format.space_after= Pt(0)
    # for run in para.runs:
    #     run.font.name = 'Calibri'
    #     run.font.size = Pt(12)

    # Body paragraph for Delegation Note
    for para_text in delegation_note.strip().split("\n\n"):
        para = doc.add_paragraph(para_text.strip())
        para.paragraph_format.line_spacing = 1.15
        para.paragraph_format.space_before = Pt(0)
        para.paragraph_format.space_after = Pt(8)  # space between paragraph and next block
        para.paragraph_format.first_line_indent = Inches(0)
        for run in para.runs:
            run.font.name = 'Calibri'
            run.font.size = Pt(12)
            run.font.color.rgb = RGBColor(0, 0, 0)

    # Section 9 - Observations and Recommendations
    heading9 = doc.add_heading("9. Observations and Recommendations", level=1)
    # Set formatting for the heading
    heading9.paragraph_format.space_before = Pt(6)  # space before heading
    heading9.paragraph_format.space_after = Pt(4)    # space after heading
    heading9_run = heading9.runs[0]
    heading9_run.font.name = 'Calibri'
    heading9_run.font.size = Pt(14)
    heading9_run.font.bold = True
    heading9_run.font.color.rgb = RGBColor(0, 0, 0)

    # Create table with no header row
    obs_table = doc.add_table(rows=0, cols=2)
    obs_table.style = "Table Grid"
    obs_table.alignment = WD_TABLE_ALIGNMENT.CENTER

    for row in observation_data:
        row_cells = obs_table.add_row().cells
        row_cells[0].text = row[0]
        row_cells[1].text = row[1]

        for cell in row_cells:
            for para in cell.paragraphs:
                for run in para.runs:
                    run.font.name = 'Calibri'
                    run.font.size = Pt(12)
                    run.font.color.rgb = RGBColor(0, 0, 0)

    # Section 10 - Terms & Conditions
    heading10 = doc.add_heading("10. Terms & Conditions:", level=1)
    # Set formatting for the heading
    heading10.paragraph_format.space_before = Pt(12)  # space before heading
    heading10.paragraph_format.space_after = Pt(6)    # space after heading
    heading10_run = heading10.runs[0]
    heading10_run.font.name = 'Calibri'
    heading10_run.font.size = Pt(14)
    heading10_run.font.bold = True
    heading10_run.font.color.rgb = RGBColor(0, 0, 0)

    # Add each point as a numbered paragraph
    for term in terms_text:
        para = doc.add_paragraph(term, style='List Number')
        para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        para.paragraph_format.line_spacing = 1.15
        para.paragraph_format.space_after = Pt(4)
        for run in para.runs:
            run.font.name = 'Calibri'
            run.font.size = Pt(11)
            run.font.color.rgb = RGBColor(0, 0, 0)

    heading11 = doc.add_heading("11. Final Recommendation:", level=1)
    # Set formatting for the heading
    heading11.paragraph_format.space_before = Pt(12)  # space before heading
    heading11.paragraph_format.space_after = Pt(6)    # space after heading
    heading11_run = heading11.runs[0]
    heading11_run.font.name = 'Calibri'
    heading11_run.font.size = Pt(14)
    heading11_run.font.bold = True
    heading11_run.font.color.rgb = RGBColor(0, 0, 0)
    # Add Final Recommendation Section
    paru=doc.add_paragraph(
        f"Based upon the documents collected, submitted, due diligence and pre sanction inspection, along with the various other reports as stated above we have presented the above facts and the below mentioned terms and conditions to be complied by branch/Marketing Officer. "
        f"We hereby recommend sanctioning the proposal of 4-wheeler loan of Rs. {loan_amt}/- under {scheme}, with repayment period of {term} months and ROI as {rate}% to Mr. {cust}, for Purchase of Brand New 4-wheeler, "
        f"{vehicle}.", style="Normal"
    )
    paru.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    para.paragraph_format.space_after = Pt(24)  # Adds spacing before 'Processing officer'
    doc.add_paragraph()
    doc.add_paragraph()
    centered = doc.add_paragraph("Processing officer")
    centered.paragraph_format.space_before = Pt(12)
    centered.paragraph_format.space_after = Pt(6)
    centered.alignment = WD_ALIGN_PARAGRAPH.CENTER
    centered.runs[0].bold = True

    manager = doc.add_paragraph("Manager- Ms. Tiger Roy")
    manager.paragraph_format.space_after = Pt(24)  # More gap before next paragraph
    manager.alignment = WD_ALIGN_PARAGRAPH.CENTER
    manager.runs[0].bold = True

    paru2=doc.add_paragraph(
        f"With a view of above and eligibility Union Miles loan for Rs. {loan_amt} to Mr. {cust} for purchase of Brand New 4-wheeler, {vehicle} for personal use is sanctioned, subject to terms & conditions mentioned in our process note vide RLP Vashi/878788/2024 dated {today}.", style="Normal"
    )
    paru2.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    para2.paragraph_format.space_after = Pt(24)
    doc.add_paragraph()
    doc.add_paragraph()
    centered2 = doc.add_paragraph("Sanction/Reject")
    centered2.paragraph_format.space_before = Pt(6)
    centered2.paragraph_format.space_after = Pt(6)
    centered2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    centered2.runs[0].bold = True

    centered3 = doc.add_paragraph("Assistant General Manager – Mr. Prakash")
    centered3.paragraph_format.space_after = Pt(4)
    centered3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    centered3.runs[0].bold = True

    centered4 = doc.add_paragraph("RLP Head")
    centered4.paragraph_format.space_after = Pt(0)
    centered4.alignment = WD_ALIGN_PARAGRAPH.CENTER
    centered4.runs[0].bold = True

    
    # Save to buffer
    buffer = BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer


# Main prompt generation
def generate_background_prompt(data):
    age = calculate_age(data.get('DOB', ''))
    if age is not None:
        data['Age'] = age
    else:
        data['Age'] = "N/A"  # fallback
    
    customer_text = dict_to_text(data)

    return f"""
    You are a financial assistant tasked with preparing a professional customer background section for a bank loan proposal document.

    Your objective is to generate a formal, cohesive background summary of the applicant, suitable for inclusion in official credit assessment documentation.

    Structure and Content:

    1. **Introduction**: Begin with the customer's name, age (already calculated), marital status, and residential address. Clearly mention whether the customer resides in an owned or rented property, and specify how long they have been living at their current address.
    2. **Employment or Business Details**:
    - If the applicant is salaried, include designation, employer name, department (if applicable), duration of current employment, and work location. Mention income proof documents submitted (e.g., salary slips, Form 16).
    - If self-employed, describe the nature of business, business name and address, industry type, and total experience. Include details of registration and submitted financial documents.

    3. **Income Details**: Summarize primary income and additional income (if any), and clarify whether all sources are considered for loan eligibility.

    4. **Banking & Financial History**: Mention the applicant's relationship with banks (e.g., savings account, past loans), highlighting any repayment behavior or financial discipline.

    5. **Loan Context**: Conclude with a brief mention of the current loan being proposed, its purpose (e.g., purchase of a new vehicle), and relevant financial facts such as vehicle price, loan amount requested, and scheme name.

    Instructions:
    - Make sure u dont include anything like this "Here is the customer background section for the bank loan proposal document:" everytime.
    - Write the entire profile in a formal paragraph (200–220 words) without breaking into sections or using headings.
    - Do not refer to the applicant as having already purchased any assets being financed (e.g., car).
    - Maintain a neutral, professional tone with no exaggeration or promotional language.
    - Use bullet points only if they improve clarity (not mandatory).
    - Ensure the content is factually consistent with the customer data provided below.
    - IMPORTANT: Always use "Rs." for all currency amounts, never use ₹ symbol.
    

    Customer Data:
    {customer_text}
    """


def generate_request_prompt(customer):
    return f"""
    You are a loan officer and
    You are drafting a formal paragraph (2-3 lines) for a bank credit proposal to sanction a term loan for a customer intending to purchase a new vehicle.Use the following details to generate the paragraph:
    - Customer Name: {customer.get("FNAME","N/A")} {customer.get("LNAME","N/A")}
    - Vehicle Model: {customer.get("AUTO_MAKE", "N/A")} {customer.get("AUTO_MODEL", "N/A")}
    - Purchase Location: {customer.get("AUTO_DEALER", "N/A")}
    - Vehicle Price: Rs {customer.get("AUTO_COST", "N/A")}
    - Loan Amount: Rs {customer.get("LOAN_AMTREQD", "N/A")}
    - Loan Scheme: {customer.get("LOAN_SCHEME", "N/A")}

    Tone: Formal and suitable for bank credit documentation. Avoid informal language or exaggeration.
    Instructions:

    Use a formal, concise, and professional banking tone.

    Present the loan purpose, amount, scheme, vehicle details, and dealer info.

    Begin with "Proposal for sanction of term loan..." or similar wording.

    Make the paragraph suitable for inclusion in official bank documentation.

    Output should be 2-3 formal lines only (approx. 50 words).
    Avoid repetition and overly generic language.
    dont include "Here is a formal paragraph for the bank credit proposal:" like this everytime
    """
def generate_cibil_analysis(customer):
    """
    Generates a formal paragraph analyzing CIBIL score for bank documentation.
    """
    return f"""
    You are a loan officer and
    Write a formal 3–4 line paragraph for inclusion in a bank loan proposal, analyzing the customer's CIBIL score.

    Customer Name: {customer.get("FNAME", "N/A")} {customer.get("LNAME", "N/A")}
    CIBIL Score: {customer.get("CIBIL", "N/A")}

    Instructions:
    - dont include "Here is a formal 3-4 line paragraph analyzing Aman Babbar's CIBIL score" like this everytime
    - Mention the score explicitly.
    - Comment on whether it is excellent/good/average/low (based on standard ranges).
    - Comment on repayment behavior if known.
    - Mention its influence on creditworthiness for the current loan proposal.
    - Keep it objective, formal, and suitable for bank documentation.
    """

def get_sustenance_percent(agi):
    if agi <= 3:
        return 45
    elif agi <= 6:
        return 35
    elif agi <= 12:
        return 30
    elif agi <= 18:
        return 25
    else:
        return 20

def calculate_eligible_loan_data(customer_data):
    """Calculate all values for the eligible loan table based on input data dictionary"""
    a = float(customer_data.get('LOAN_AGI', 720000)) / 100000  # Convert to lakhs
    b = float(customer_data.get('LOAN_TAX', 18000)) / 100000   # Convert to lakhs
    c = a - b
    d = float(customer_data.get('LOAN_OTHERDEC', 2500)) / 100000  # Convert to lakhs
    i = float(customer_data.get('AUTO_COSTLESSMARGIN', 425000)) / 100000  # Convert to lakhs
    j = float(customer_data.get('LOAN_AMTREQD', 500000)) / 100000  # Convert to lakhs
    roi = float(customer_data.get('LOAN_INTRATE', 8.5))
    term = int(customer_data.get('LOAN_TERM', 60)) 
    # Calculate sustenance and surplus
    sustenance_percent = get_sustenance_percent(c)
    e = round((sustenance_percent / 100) * c, 2)  # Sustenance amount
    f = round(c - (d + e), 2)                     # Annual surplus
    g = round(f / 12, 2)                          # Max EMI per month

    # EMI per lakh calculation
    principal = 100000  # For per lakh calculation
    r = roi / 1200  # Monthly interest rate

    # EMI per lakh formula
    per_lac_emi = principal * (r * (1 + r) ** term) / ((1 + r) ** term - 1)

    # Eligible loan quantum H (in lakhs)
    h = round((g / per_lac_emi) * 100000, 2)  # Convert to rupees

    # Final eligible loan = lower of H, I, J
    eligible_loan = min(h, i, j)
    
    return {
        'a': a, 'b': b, 'c': c, 'd': d, 'e': e, 'f': f, 'g': g,
        'h': h, 'i': i, 'j': j, 'eligible_loan': eligible_loan,
        'roi': roi, 'term': term
    }

def show_eligible_loan_table(customer_data):
    st.markdown("### 7) Calculation of Eligible Loan Amount")
    
    # Get calculated data
    data = calculate_eligible_loan_data(customer_data)
    
    html_table = f"""
        <table>
            <tr>
                <th>Sr. No.</th>
                <th>Particulars</th>
                <th>Amount (Rs. in lakh)</th>
            </tr>
            <tr>
                <td rowspan="2">A</td>
                <td>Self-employed/Firm/Company: Average Gross Annual Income as per last 2 years income tax returns (ITR)</td>
                <td rowspan="2">{data['a']:.2f}</td>
            </tr>
            <tr>
                <td>Salaried: Income as per latest salary slip/pension x 12 or income as per latest income tax return (ITR) (Refer Para 11.4 for details) Note Note: Gross pension income should not be more than 50percent of present gross income</td>
            </tr>
            <tr>
                <td rowspan="3">B</td>
                <td>Self-employed: Average of tax paid as per last 2 years ITRs</td>
                <td rowspan="3">{data['b']:.2f}</td>
            </tr>
            <tr>
                <td>Salaried: Tax as per latest salary slip (as used in A) x 12 or tax as per latest income tax return (ITR)</td>
            </tr>
            <tr>    
                <td>Firm/Company: no tax to be deducted separately as net profit is arrived after tax</td>
            </tr>
            <tr>
                <td>C</td>
                <td>Income net of taxes i.e. C = A-B</td>
                <td><strong>{data['c']:.2f}</strong></td>
            </tr>
            <tr>
                <td rowspan="2">D</td>
                <td>Salaried & self-employed: Total of all annual outgoes like EMIs, life/medical insurance premium, contribution to PPF/PF etc which are recurring in natures
                Note: Voluntary investments such as VPF, MF, etc need not be considered for calculations if the applicant gives an undertaking to stop the same.</td>
                <td rowspan="2">{data['d']:.2f}</td>
            </tr>
            <tr>
                <td>Company/Firm: Principal amount of existing loan to be deducted as net profit is being considered i.e interest is factored in P & L account.</td>
            </tr>
            <tr>
                <td>E</td>
                <td>Amount for sustenance percent of C (as per Para 12)</td>
                <td><strong>{data['e']:.2f}</strong></td>
            </tr>
            <tr>
                <td>F</td>
                <td>Max. annual surplus available for repayment of proposed loan F = C- (D+E)</td>
                <td><strong>{data['f']:.2f}</strong></td>
            </tr>
            <tr>
                <td>G</td>
                <td>Maximum EMI allowed for the proposed loan G = F/12</td>
                <td><strong>{data['g']:.2f}</strong></td>
            </tr>
            <tr>
                <td colspan="3"><strong>Working of eligible quantum of loan<strong></td>
            </tr>
            <tr>
                <td rowspan="3">H</td>
                <td>Self-employed: Calculate the eligible quantum of loan based on the maximum possible EMI so that the entire loan is liquidated by the end of the tenure</td>
                <td rowspan="3"><b>{data['h']:.2f}</b></td>
            </tr>
            <tr>
                <td>Salaried: The maximum possible EMI is to be calculated ated separately for the period during service (I) and post retirement (II) as EMI (1) and EMI (II) respectively. EMI (II) not to be more than 1.5 times of EMI (I) This condition will avoid the cases where EMI (I) is less than the interest charged on the loan account during service tenure (I). Based on these EMIs, the loan amount is to be calculated such that the entire laon is liquidated by the end of the tenure</td>
            </tr>
            <tr>
                <td>Firm: Calculate the eligible quantum of loan based on maximum possible EMI so that the entire loan is liquidated by the end of the tenure</td>
            </tr>
            <tr>
                <td>I</td>
                <td>Cost of Vehicle proposed to be purchased less margin</td>
                <td>{data['i']:.2f}</td>
            </tr>
            <tr>
                <td>J</td>
                <td>Loan amount requested by the borrower</td>
                <td>{data['j']:.2f}</td>
            </tr>
            <tr>
                <td colspan="2"><strong>Eligible loan quantum = Lower of H, I, J</strong></td>
                <td><strong>{data['eligible_loan']:.2f}</strong></td> 
            </tr>
        </table>
        """
    st.markdown(html_table, unsafe_allow_html=True)
    return data  # Return calculated data instead of HTML

def run_ollama(prompt, model="llama3.1:8b"):
    prompt = prompt.replace("₹", "Rs")

    command = ["ollama", "run", model]
    process = subprocess.Popen(command, stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
    output, error = process.communicate(input=prompt)
    return output.strip()

# ---------- Streamlit UI ----------
def main(customer_data):
    """
    Main function to generate loan profile - replace your existing main() function with this
    """
    # Remove the authentication check since we're already authenticated in main.py
    # if 'authenticated' not in st.session_state or not st.session_state.authenticated:
    #     st.warning("🔒 Please log in via the main page.")
    #     st.stop()

    st.title("📄 Customer Background Profile Generator using Gen AI")

    # Model selection
    selected_model = st.selectbox("Choose Model", ["llama3.1:8b", "phi4", "llama3.2", "mistral", "gemma2", "deepseek-r1:8b"])

    if customer_data:
        selected_customer = f"{customer_data.get('FNAME', '')} {customer_data.get('LNAME', '')}"
        
        # Show customer name
        st.info(f"Generating profile for: **{selected_customer}**")

        if st.button("Generate Background Profile", type="primary"):
            with st.spinner("Generating background profile using LLM..."):
                try:
                    # Generate background
                    background_prompt = generate_background_prompt(customer_data)
                    background_text = run_ollama(background_prompt, selected_model)

                    # Generate request
                    request_prompt = generate_request_prompt(customer_data)
                    present_request_text = run_ollama(request_prompt, selected_model)

                    # Generate CIBIL analysis
                    cibil_prompt = generate_cibil_analysis(customer_data)
                    cibil_text = run_ollama(cibil_prompt, selected_model)

                    # Calculate eligible loan
                    eligible_loan_data1 = calculate_eligible_loan_data(customer_data)
                    
                    # Display sections
                    st.markdown("### Applicant Details")
                    applicant_details = create_applicant_details_table(customer_data, eligible_loan_data1['eligible_loan'])
                    st.table(pd.DataFrame(applicant_details))

                    st.subheader("1) Brief Background of the Applicant")
                    if background_text and not background_text.startswith("Error:"):
                        st.markdown(background_text)
                    else:
                        st.error(f"Failed to generate background: {background_text}")

                    st.markdown("### 2) Present Request")
                    if present_request_text and not present_request_text.startswith("Error:"):
                        st.markdown(present_request_text)
                    else:
                        st.error(f"Failed to generate request: {present_request_text}")

                    st.markdown("### 3) CIBIL Analysis")
                    if cibil_text and not cibil_text.startswith("Error:"):
                        st.markdown(cibil_text)
                    else:
                        st.error(f"Failed to generate CIBIL analysis: {cibil_text}")

                    # Rate of Interest section
                    st.markdown("### 4) Rate of Interest")
                    current_date = datetime.now()
                    current_year = current_date.year
                    fc_year_range = f"{current_year}-{current_year + 1}"
                    formatted_date = current_date.strftime("%d.%m.%Y")

                    try:
                        loan_roi = float(customer_data.get("LOAN_INTRATE", 8.5))
                        eblr_rate = loan_roi - 1.0
                    except (ValueError, TypeError):
                        loan_roi = 8.5
                        eblr_rate = 7.5

                    roi_display = f"EBLR + 1 = {loan_roi}% as per FC {fc_year_range} dated {formatted_date}"

                    roi_data = {
                        "Scheme": [customer_data.get("LOAN_SCHEME", "N/A")],
                        "Applicable ROI": [roi_display]
                    }
                    st.table(pd.DataFrame(roi_data))
                    st.markdown(f"EBLR as on date is {eblr_rate}% p.a.")

                    st.markdown("""
                    - The external benchmark shall be reset at least once in three months, or any other frequency prescribed by loan officer.
                    - The spread will remain fixed for 3 years for the borrower. The first reset will be 3 years from the date of sanction and subsequent resets will be every 3 years from the last reset date.
                    - The premium/discount component will remain fixed till maturity of the loan.
                    """)

                    # Vehicle cost details
                    st.markdown("### 5) Details of Cost components of the vehicle")
                    cost_data = {
                        "Particulars": [
                            "Ex Showroom Price", "Corporate Offer Discount", "Net Ex Showroom",
                            "Insurance Zero Dep", "Registration", "RST", "Fastag",
                            "TCS(1%)", "Total Price with TCS",
                            "Total Price considered for loan calculation"
                        ],
                        "Amount(in Rs.)": [
                            customer_data.get("AUTO_EXPRICE", "N/A"),
                            customer_data.get("AUTO_DISCOUNT", "N/A"),
                            customer_data.get("AUTO_EXPRICE", "N/A"),
                            customer_data.get("AUTO_INSURANCE", "N/A"),
                            customer_data.get("AUTO_REGISTRATION", "N/A"),
                            customer_data.get("AUTO_TAX", "N/A"),
                            customer_data.get("AUTO_CHARGES", "N/A"),
                            customer_data.get("AUTO_TCSTOTALAMU", "N/A"),
                            customer_data.get("AUTO_COST", "N/A"),
                            customer_data.get("AUTO_COSTLESSMARGIN", "N/A")
                        ]
                    }
                    st.table(pd.DataFrame(cost_data))

                    # Margin calculation
                    st.markdown("### 6) Margin")
                    try:
                        auto_cost = float(customer_data.get("AUTO_COST", 0))
                        auto_costless = float(customer_data.get("AUTO_COSTLESSMARGIN", 0))
                        margin_amt = auto_cost - auto_costless if auto_cost and auto_costless else "N/A"
                    except (ValueError, TypeError):
                        margin_amt = "N/A"

                    st.markdown(f"""
                    - Accepted on road price: Rs {customer_data.get("AUTO_COST", "N/A")}
                    - Eligible loan amount: Rs {customer_data.get("AUTO_COSTLESSMARGIN", "N/A")}
                    - Loan Amount requested by borrower: Rs {customer_data.get("LOAN_AMTREQD", "N/A")}
                    - Loan Amount recommended: Rs {customer_data.get("LOAN_RECMDAMT", "N/A")}
                    - Minimum Margin required: Rs {margin_amt}
                    - Margin Offered: {customer_data.get("OFFEREDMARGIN", "N/A")}%
                    """)

                    # Continue with other sections...
                    eligible_loan_data = show_eligible_loan_table(customer_data)

                    st.markdown("### 8) Delegation & Eligibility Calculation")
                    delegation_note = generate_delegation_eligibility_note(customer_data, eligible_loan_data)
                    st.markdown(delegation_note)

                    st.markdown("### 9) Observations:")
                    obs_data = generate_observation_table_data(customer_data, eligible_loan_data)
                    obs_df = pd.DataFrame(obs_data, columns=["Parameter", "Details"])
                    st.table(obs_df)

                    st.markdown("### 10) Terms & Conditions")
                    t_and_c_list = get_terms_and_conditions_numbered()
                    df_terms = pd.DataFrame({"S.No": list(range(1, len(t_and_c_list) + 1)), 
                                           "Terms & Conditions": t_and_c_list})
                    st.table(df_terms)

                    # Final recommendation
                    today = datetime.today().strftime("%d/%m/%Y")
                    vehicle = customer_data.get("AUTO_MODEL", "N/A")
                    loan_amt = customer_data.get("LOAN_AMTREQD", "N/A")
                    scheme = customer_data.get("LOAN_SCHEME", "N/A")
                    term = customer_data.get("LOAN_TERM", "N/A")
                    rate = customer_data.get("LOAN_INTRATE", "N/A")
                    cust = customer_data.get("FNAME", "N/A")
            
                    st.markdown("---")
                    st.markdown("### Final Recommendation & Approval")

                    st.markdown(f"""Based upon the documents collected, submitted, due diligence and pre sanction inspection, along with the various other reports as stated above we have presented the above facts and the below mentioned terms and conditions to be complied by branch/Marketing Officer. We hereby recommend sanctioning the proposal of 4-wheeler loan of Rs. {loan_amt}/- under {scheme}, with repayment period of {term} months and ROI as {rate}% to Mr. {cust}, for Purchase of Brand New 4-wheeler, **{vehicle}**.""")

                    st.markdown("<p style='text-align:center'><strong>Processing officer</strong></p>", unsafe_allow_html=True)
                    st.markdown("<p style='text-align:center'><strong>Manager- Ms. Tiger Roy</strong></p>", unsafe_allow_html=True)
                    st.markdown(f"""With a view of above and eligibility Union Miles loan for Rs. {loan_amt} to Mr. {cust} for purchase of Brand New 4-wheeler, **{vehicle}** for personal use is sanctioned, subject to terms & conditions mentioned in our process note vide <strong>RLP Vashi/878788/2024 dated {today}</strong>.""", unsafe_allow_html=True)
                    st.markdown("<p style='text-align:center'><strong>Sanction/Reject</strong></p>", unsafe_allow_html=True)
                    st.markdown("<p style='text-align:center'><strong>Assistant General Manager – Mr. Prakash</strong></p>", unsafe_allow_html=True)
                    st.markdown("<p style='text-align:center'><strong>RLP Head</strong></p>", unsafe_allow_html=True)
                    # Word document generation
                    margin_text = f"Accepted on road price: Rs {customer_data.get('AUTO_COST', 'N/A')}\nEligible loan amount: Rs {customer_data.get('AUTO_COSTLESSMARGIN', 'N/A')}\nLoan Amount requested: Rs {customer_data.get('LOAN_AMTREQD', 'N/A')}\nLoan Recommended: Rs {customer_data.get('LOAN_RECMDAMT', 'N/A')}\nMinimum Margin: Rs {margin_amt}\nMargin Offered: {customer_data.get('OFFEREDMARGIN', 'N/A')}%"

                    roi_table = {
                        "Scheme": customer_data.get("LOAN_SCHEME", "N/A"),
                        "Applicable ROI": f"EBLR + 1 = {loan_roi}% as per FC {fc_year_range} dated {formatted_date}",
                        "EBLR Note": f"EBLR as on date is {eblr_rate}% p.a."
                    }

                    try:
                        word_buffer = create_word_document(
                            customer_data, background_text, present_request_text, cibil_text, roi_table,
                            cost_data, margin_text, eligible_loan_data, t_and_c_list,
                            delegation_note, obs_data, loan_amt, scheme, term, rate, cust, vehicle, today
                        )

                        st.download_button(
                            label="📥 Download Word Document",
                            data=word_buffer,
                            file_name=f"{selected_customer}_Loan_Proposal.docx",
                            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                        )
                    except Exception as e:
                        st.warning(f"Could not generate Word document: {str(e)}")

                    # Debug sections
                    with st.expander("🔍 View Prompt (Background)"):
                        st.text_area("Prompt Sent to Model", background_prompt, height=400, key="bg_prompt")

                    with st.expander("🔍 View Prompt (Present Request)"):
                        st.text_area("Prompt Sent to Model", request_prompt, height=200, key="req_prompt")

                    with st.expander("📄 Raw Customer Data"):
                        st.json(customer_data, expanded=False)

                except Exception as e:
                    st.error(f"❌ Error during profile generation: {str(e)}")
                    st.info("Please check if Ollama is running and all required functions are available.")
                    
                    with st.expander("🔍 Error Details"):
                        st.code(str(e))
    else:
        st.warning("No customer data provided.")
