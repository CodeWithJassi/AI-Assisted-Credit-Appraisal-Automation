#used with main and mainv2
import streamlit as st
import pdfplumber
import requests
from jinja2 import Template
import re
from datetime import datetime
import pandas as pd
import json
from docx import Document
from docx.shared import Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.shared import OxmlElement, qn
import io
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.shared import OxmlElement, qn
from docx.oxml.ns import nsdecls
from docx.oxml import parse_xml
from datetime import datetime


# ----------------------
# Configuration
# ----------------------
OLLAMA_BASE_URL = "http://localhost:11434/api/generate"
OLLAMA_TIMEOUT = 120
MODEL_OPTIONS = ["llama3.1:8b", "phi4", "llama3.2", "mistral", "gemma3", "deepseek-r1:8b", "qwen2.5:7b"]

class CIBILExtractor:
    """Class to handle CIBIL report data extraction"""
    
    @staticmethod
    def extract_personal_info(text):
        """Extract personal information from CIBIL report"""
        info = {}
        
        # Name extraction - improved pattern
        name_match = re.search(r"NAME:\s*([A-Z\s]{3,50})\s*(?=DATE OF BIRTH|DOB|PAN|SEX|GENDER|ADDRESS|$)", text)
        info['FULL_NAME'] = name_match.group(1).strip() if name_match else "N/A"
        
        # Date of Birth
        dob_match = re.search(r"DATE OF BIRTH[:\s]*([0-9]{4}-[0-9]{2}-[0-9]{2})", text)
        info['DOB'] = dob_match.group(1) if dob_match else 'N/A'
        
        # PAN Number
        pan_match = re.search(r"INCOME TAX ID NUMBER\(PAN\)\s*([A-Z]{5}[0-9]{4}[A-Z])", text)
        info['PAN'] = pan_match.group(1) if pan_match else 'N/A'
        
        # Phone Number
        phone_match = re.search(r"Mobile Phone\s*(\d{10})", text)
        info['PHONE'] = phone_match.group(1) if phone_match else 'N/A'
        
        # Address
        address_match = re.search(r"ADDRESS:\s*([^\n]+)", text)
        info['ADDRESS'] = address_match.group(1).strip() if address_match else 'N/A'
        
        return info
    
    @staticmethod
    def extract_credit_score(text):
        """Extract CIBIL score with multiple patterns"""
        patterns = [
            r"CIBIL.*?Score.*?[:\-]?\s*(\d{3})",
            r"Credit Score.*?[:\-]?\s*(\d{3})",
            r"Score.*?[:\-]?\s*(\d{3})",
            r"Your Score.*?[:\-]?\s*(\d{3})",
            r"(?:Score|Rating).*?(\d{3})",
            r"\b([3-9]\d{2})\b(?=\s*(?:Excellent|Good|Fair|Poor|Very Poor|Score))"
        ]
        
        for pattern in patterns:
            matches = re.findall(pattern, text, re.IGNORECASE)
            for match in matches:
                score = int(match)
                if 300 <= score <= 900:  # Valid CIBIL score range
                    return score
        return None
    
    @staticmethod
    def extract_account_summary(text):
        """Extract account summary information"""
        summary = {}
        
        # Total Accounts
        total_match = re.search(r"ALL\s+ACCOUNTS\s+TOTAL:\s*(\d+)", text, re.IGNORECASE)
        summary['TOTAL_ACCOUNTS'] = int(total_match.group(1)) if total_match else 'N/A'
        
        # Active and Closed Accounts
        closed_accounts = len(re.findall(r"CLOSED:\s*(?!NOT AVAILABLE)", text))
        active_accounts = len(re.findall(r"CLOSED:\s*NOT AVAILABLE", text))
        
        summary['CLOSED_ACCOUNTS'] = closed_accounts if closed_accounts > 0 else 'N/A'
        summary['ACTIVE_ACCOUNTS'] = active_accounts if active_accounts > 0 else 'N/A'
        
        # Total Outstanding - sum all current balances
        balance_matches = re.findall(r"CURRENT BALANCE:\s*(\d+)", text)
        total_outstanding = sum(int(val) for val in balance_matches if int(val) > 0)
        summary['TOTAL_OUTSTANDING'] = f"₹{total_outstanding:,}" if total_outstanding > 0 else "₹0"
        
        # Maximum Credit Limit
        limit_matches = re.findall(r"CREDIT LIMIT:\s*(\d+)", text)
        if limit_matches:
            max_limit = max(int(lim) for lim in limit_matches)
            summary['CREDIT_LIMIT'] = f"₹{max_limit:,}"
        else:
            summary['CREDIT_LIMIT'] = "N/A"
        
        return summary
    
    @staticmethod
    def extract_enquiry_info(text):
        """Extract credit enquiry information"""
        enquiry_patterns = [
            r"Enquir(?:y|ies).*?(\d+).*?(?:month|months)",
            r"(\d+).*?Enquir(?:y|ies).*?(?:recent|last)",
            r"Credit.*?Enquir(?:y|ies).*?[:\-]?\s*(\d+)"
        ]
        
        for pattern in enquiry_patterns:
            match = re.search(pattern, text, re.IGNORECASE)
            if match:
                return {'RECENT_ENQUIRIES': int(match.group(1))}
        
        return {'RECENT_ENQUIRIES': 'N/A'}
    
    @staticmethod
    def extract_loan_type(raw_type_text):
        """
        Extract clean loan type from raw text
        Handles cases like: 'Business loan-Priority Sector-Small BCuLsOinSeEsDs:NOT AVAILABLE OVERDUE:0.0'
        Returns: 'Business Loan-Priority Sector-Small'
        """
        if not raw_type_text or raw_type_text == "N/A":
            return "N/A"
        
        # Remove everything after "CLOSED:" or similar patterns
        cleaned = re.split(r'(?:CLOSED|OVERDUE|CURRENT|BALANCE):', raw_type_text)[0].strip()
        
        # Handle specific patterns and clean up
        # Remove random characters that might be OCR artifacts
        cleaned = re.sub(r'[^A-Za-z0-9\s\-]', '', cleaned)
        
        # Normalize spacing and capitalization
        cleaned = re.sub(r'\s+', ' ', cleaned).strip()
        
        # Convert to proper case (first letter of each word capitalized)
        words = cleaned.split()
        proper_case_words = []
        
        for word in words:
            if word.lower() in ['loan', 'card', 'line', 'of', 'credit', 'overdraft']:
                proper_case_words.append(word.capitalize())
            elif '-' in word:
                # Handle hyphenated words
                parts = word.split('-')
                proper_case_words.append('-'.join(part.capitalize() for part in parts))
            else:
                proper_case_words.append(word.capitalize())
        
        return ' '.join(proper_case_words) if proper_case_words else "N/A"
    
    @staticmethod
    def extract_account_table(text, max_accounts=20):
        """Extract recent loan account details sorted by sanction date"""
        accounts = []
        
        # Split account blocks
        raw_blocks = re.findall(r"(Account.*?CLOSED:.*?(?=Account|\Z))", text, re.DOTALL | re.IGNORECASE)
        
        for block in raw_blocks:
            def clean_extract(pattern, default="N/A"):
                match = re.search(pattern, block, re.IGNORECASE)
                if match:
                    return match.group(1).strip().split()[0]  # Take first value
                return default
            
            # Extract loan type with special handling
            type_match = re.search(r"TYPE:\s*(.*?)(?=CLOSED|$)", block, re.IGNORECASE | re.DOTALL)
            raw_loan_type = type_match.group(1).strip() if type_match else "N/A"
            
            # Extract sanction date for sorting
            sanction_date_raw = clean_extract(r"OPENED:\s*(.*)")
            
            account = {
                "Loan Type": CIBILExtractor.extract_loan_type(raw_loan_type),
                "Sanction Date": sanction_date_raw,
                "Sanction Limit": clean_extract(r"HIGH CREDIT:\s*(.*)"),
                "Outstanding": clean_extract(r"CURRENT BALANCE:\s*(.*)"),
                "Overdue": clean_extract(r"OVERDUE:\s*(.*)"),
                "raw_date": sanction_date_raw  # Keep for sorting
            }
            
            accounts.append(account)
        
        # Convert to DataFrame
        df = pd.DataFrame(accounts)
        
        if df.empty:
            return df
        
        # Sort by date (most recent first) and take top 10
        def parse_date(date_str):
            """Parse date string to datetime for sorting"""
            if date_str == "N/A" or not date_str:
                return datetime.min
            
            # Try different date formats commonly used in CIBIL reports
            date_formats = [
                "%Y-%m-%d",     # 2023-01-15
                "%d-%m-%Y",     # 15-01-2023
                "%d/%m/%Y",     # 15/01/2023
                "%Y/%m/%d",     # 2023/01/15
                "%d%m%Y",       # 15012023
                "%Y%m%d"        # 20230115
            ]
            
            for fmt in date_formats:
                try:
                    return datetime.strptime(date_str, fmt)
                except ValueError:
                    continue
            
            # If no format matches, try to extract year and use it for basic sorting
            year_match = re.search(r'(20\d{2})', date_str)
            if year_match:
                try:
                    return datetime(int(year_match.group(1)), 1, 1)
                except ValueError:
                    pass
            
            return datetime.min
        
        # Add parsed date column for sorting
        df['parsed_date'] = df['raw_date'].apply(parse_date)
        
        # Sort by parsed date (most recent first) and take top recent accounts
        df_sorted = df.sort_values('parsed_date', ascending=False).head(max_accounts)
        
        # Remove helper columns and add serial number
        df_sorted = df_sorted.drop(['raw_date', 'parsed_date'], axis=1)
        df_sorted.reset_index(drop=True, inplace=True)
        df_sorted.insert(0, 'Sr No', range(1, len(df_sorted) + 1))
        
        return df_sorted

class CreditAnalyzer:
    """Class to handle credit analysis and scoring"""
    
    @staticmethod
    def classify_credit_score(score):
        """Classify credit score into categories"""
        if score is None:
            return "Unknown"
        elif score >= 750:
            return "Excellent"
        elif score >= 700:
            return "Good"
        elif score >= 650:
            return "Average"
        else:
            return "Poor"
    
    @staticmethod
    def get_analysis_prompt_template():
        """Return the comprehensive analysis prompt template"""
        return Template("""
You are a senior credit analyst at a leading bank preparing a comprehensive "CIBIL ANALYSIS" section for a vehicle loan application. Based on the complete CIBIL credit report data extracted, provide a detailed 4-5 paragraph professional analysis suitable for internal credit documentation and decision-making.

**CUSTOMER PROFILE:**
- Name: {{ customer.FULL_NAME }}
- PAN: {{ customer.PAN }}
- Date of Birth: {{ customer.DOB }}
- Phone: {{ customer.PHONE }}
- CIBIL Score: {{ customer.CIBIL_SCORE }} ({{ customer.SCORE_CLASSIFICATION }})
- Total Credit Accounts: {{ customer.TOTAL_ACCOUNTS }}
- Active Accounts: {{ customer.ACTIVE_ACCOUNTS }}
- Closed Accounts: {{ customer.CLOSED_ACCOUNTS }}
- Total Outstanding: {{ customer.TOTAL_OUTSTANDING }}
- Credit Limit: {{ customer.CREDIT_LIMIT }}
- Recent Credit Enquiries: {{ customer.RECENT_ENQUIRIES }}
- Analysis Date: {{ customer.REPORT_DATE }}

**COMPREHENSIVE ANALYSIS REQUIRED:**

**Credit Score Assessment:** Begin with the customer's CIBIL score of {{ customer.CIBIL_SCORE }}. Provide detailed commentary on creditworthiness, industry benchmarks, score classification implications, and factors contributing to this score level.

**Account Portfolio Analysis:** Analyze the credit account portfolio including total accounts ({{ customer.TOTAL_ACCOUNTS }}), credit mix, account types, vintage, active vs closed accounts balance, and risk assessment implications.

**Outstanding Obligations:** Detailed analysis of total outstanding ({{ customer.TOTAL_OUTSTANDING }}), credit utilization patterns, EMI obligations, debt-to-income considerations, and utilization levels against credit limits ({{ customer.CREDIT_LIMIT }}).

**Repayment Behavior:** Comprehensive assessment of repayment track record, delays, defaults, payment consistency, adverse remarks, and behavioral patterns indicating credit discipline or risks.

**Final Recommendation:** Conclude with a clear professional recommendation on extending the proposed vehicle loan, highlighting key risk factors and positive indicators.

**FORMATTING:** Use formal banking language, narrative paragraphs (no bullet points), include specific data points, maintain objectivity, and provide clear lending recommendation.
""")

from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.shared import OxmlElement, qn
from docx.oxml.ns import nsdecls
from docx.oxml import parse_xml
from datetime import datetime
import random
import string

class WordDocumentGenerator:
    """Class to handle Word document generation with professional formatting"""
    
    @staticmethod
    def create_comprehensive_report(customer_data, analysis_text, account_df):
        """Create a comprehensive Word document with all components and professional formatting"""
        doc = Document()
        
        # Set up page formatting and margins
        section = doc.sections[0]
        section.top_margin = Inches(1.3)  # Extra space for header
        section.bottom_margin = Inches(1.1)  # Extra space for footer
        section.left_margin = Inches(1)
        section.right_margin = Inches(1)
        
        # Add professional header
        WordDocumentGenerator._add_professional_header(section)
        
        # Add professional footer
        WordDocumentGenerator._add_professional_footer(section)
        
        # Add page borders
        WordDocumentGenerator._add_page_borders(section)
        
        # Document Title
        title = doc.add_heading('CIBIL CREDIT ANALYSIS REPORT', 0)
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        title_run = title.runs[0]
        title_run.font.name = 'Calibri'
        title_run.font.size = Pt(18)
        title_run.font.bold = True
        title_run.font.color.rgb = RGBColor(0, 0, 0)
        
        # Add date and reference number section
        WordDocumentGenerator._add_date_ref_section(doc, customer_data)
        
        # Section 1: Customer Profile
        WordDocumentGenerator._add_customer_profile_section(doc, customer_data)
        
        # Section 2: CIBIL Analysis
        WordDocumentGenerator._add_analysis_section(doc, analysis_text)
        
        # Section 3: Account Summary Table
        if not account_df.empty:
            WordDocumentGenerator._add_account_table_section(doc, account_df)
        
        # Footer
        WordDocumentGenerator._add_footer_section(doc)
        
        return doc
    
    @staticmethod
    def _add_professional_header(section):
        """Add professional header with logo and bank details"""
        header = section.header
        header_para = header.paragraphs[0]
        header_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # Add logo placeholder (uncomment and update path when needed)
        run = header_para.add_run()
        run.add_picture("C:\\Users\\User\\Desktop\\Divyanshu\\code\\ubilogo.png", width=Inches(5.0))
        
        # Add bank name and address in header
        header_run = header_para.add_run('\nUnion Bank of India\nDIT, Union Bank of India\nOpposite Powai, New Mhada Colony, Savarkar Nagar, Chandivali, Powai\nMumbai, Maharashtra - 400072\n')
        header_run.font.name = 'Calibri'
        header_run.font.size = Pt(9)
        header_run.font.bold = True
        header_run.font.color.rgb = RGBColor(0, 0, 0)
        
        # Add horizontal line under header
        line_run = header_para.add_run('_' * 80)
        line_run.font.color.rgb = RGBColor(0, 0, 0)
    
    @staticmethod
    def _add_professional_footer(section):
        """Add professional footer with page numbers"""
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
    
    @staticmethod
    def _add_page_borders(section):
        """Add black borders to all pages"""
        sectPr = section._sectPr
        pgBorders = parse_xml(r'<w:pgBorders xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:offsetFrom="page"><w:top w:val="single" w:sz="12" w:space="24" w:color="000000"/><w:left w:val="single" w:sz="12" w:space="24" w:color="000000"/><w:bottom w:val="single" w:sz="12" w:space="24" w:color="000000"/><w:right w:val="single" w:sz="12" w:space="24" w:color="000000"/></w:pgBorders>')
        sectPr.append(pgBorders)
    
    @staticmethod
    def _add_date_ref_section(doc, customer_data):
        """Add date and reference number section"""
        def generate_ref_number():
            return 'UBI/CIBIL/' + ''.join(random.choices(string.ascii_uppercase + string.digits, k=8))
        
        date_ref_para = doc.add_paragraph()
        date_ref_para.paragraph_format.space_after = Pt(12)
        
        # Left side - Today's date
        left_run = date_ref_para.add_run(f"Date: {datetime.now().strftime('%d/%m/%Y')}")
        left_run.font.name = 'Calibri'
        left_run.font.size = Pt(11)
        left_run.font.bold = True
        left_run.font.color.rgb = RGBColor(0, 0, 0)
        
        # Add tabs to push ref number to right
        date_ref_para.add_run('\t\t\t\t\t\t\t')
        
        # Right side - Reference number
        ref_run = date_ref_para.add_run(f"Ref No: {generate_ref_number()}")
        ref_run.font.name = 'Calibri'
        ref_run.font.size = Pt(11)
        ref_run.font.bold = True
        ref_run.font.color.rgb = RGBColor(0, 0, 0)
    
    @staticmethod
    def _add_customer_profile_section(doc, customer_data):
        """Add customer profile section to document with professional formatting"""
        # Section heading
        profile_heading = doc.add_heading('1. CUSTOMER PROFILE SUMMARY', level=1)
        profile_heading.paragraph_format.space_before = Pt(12)
        profile_heading.paragraph_format.space_after = Pt(6)
        
        profile_heading_run = profile_heading.runs[0]
        profile_heading_run.font.name = 'Calibri'
        profile_heading_run.font.size = Pt(14)
        profile_heading_run.font.bold = True
        profile_heading_run.font.color.rgb = RGBColor(0, 0, 0)
        
        # Create customer profile table
        profile_table = doc.add_table(rows=1, cols=2)
        profile_table.style = 'Table Grid'
        profile_table.alignment = WD_TABLE_ALIGNMENT.CENTER
        
        # Header row
        hdr_cells = profile_table.rows[0].cells
        hdr_cells[0].text = 'PARAMETER'
        hdr_cells[1].text = 'VALUE'
        
        # Style header row with blue background
        for cell in hdr_cells:
            cell._tc.get_or_add_tcPr().append(parse_xml(r'<w:shd {} w:fill="D9E2F3"/>'.format(nsdecls('w'))))
            for paragraph in cell.paragraphs:
                paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                for run in paragraph.runs:
                    run.font.name = 'Calibri'
                    run.font.size = Pt(12)
                    run.font.bold = True
                    run.font.color.rgb = RGBColor(0, 0, 0)
        
        # Customer profile data
        profile_data = [
            ('Customer Name', customer_data.get('FULL_NAME', 'N/A')),
            ('PAN Number', customer_data.get('PAN', 'N/A')),
            ('Date of Birth', customer_data.get('DOB', 'N/A')),
            ('Phone Number', customer_data.get('PHONE', 'N/A')),
            ('Address', customer_data.get('ADDRESS', 'N/A')),
            ('CIBIL Score', f"{customer_data.get('CIBIL_SCORE', 'N/A')} ({customer_data.get('SCORE_CLASSIFICATION', 'N/A')})"),
            ('Total Credit Accounts', str(customer_data.get('TOTAL_ACCOUNTS', 'N/A'))),
            ('Active Accounts', str(customer_data.get('ACTIVE_ACCOUNTS', 'N/A'))),
            ('Closed Accounts', str(customer_data.get('CLOSED_ACCOUNTS', 'N/A'))),
            ('Total Outstanding', customer_data.get('TOTAL_OUTSTANDING', 'N/A')),
            ('Credit Limit', customer_data.get('CREDIT_LIMIT', 'N/A')),
            ('Recent Credit Enquiries', str(customer_data.get('RECENT_ENQUIRIES', 'N/A')))
        ]
        
        # Add data rows
        for param, value in profile_data:
            row_cells = profile_table.add_row().cells
            row_cells[0].text = param
            row_cells[1].text = value
            
            # Format data cells
            for i, cell in enumerate(row_cells):
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        run.font.name = 'Calibri'
                        run.font.size = Pt(12)
                        run.font.color.rgb = RGBColor(0, 0, 0)
                        if i == 0:  # First column (parameter names) should be bold
                            run.font.bold = True
                    paragraph.paragraph_format.space_after = Pt(0)
        
        # Set column widths
        for row in profile_table.rows:
            row.cells[0].width = Inches(2.5)
            row.cells[1].width = Inches(4.0)
        
        doc.add_paragraph()  # Empty line after table
    
    @staticmethod
    def _add_analysis_section(doc, analysis_text):
        """Add CIBIL analysis section to document with professional formatting"""
        # Section heading
        analysis_heading = doc.add_heading('2. COMPREHENSIVE CIBIL ANALYSIS', level=1)
        analysis_heading.paragraph_format.space_before = Pt(12)
        analysis_heading.paragraph_format.space_after = Pt(6)
        
        analysis_heading_run = analysis_heading.runs[0]
        analysis_heading_run.font.name = 'Calibri'
        analysis_heading_run.font.size = Pt(14)
        analysis_heading_run.font.bold = True
        analysis_heading_run.font.color.rgb = RGBColor(0, 0, 0)
        
        # Add analysis content with proper formatting
        paragraphs = analysis_text.split('\n\n')
        for paragraph_text in paragraphs:
            if paragraph_text.strip():
                para = doc.add_paragraph()
                
                # Check if this is a heading/title line (contains ** markers)
                if '**' in paragraph_text:
                    # Handle bold text within paragraphs
                    parts = paragraph_text.split('**')
                    for i, part in enumerate(parts):
                        if part.strip():  # Skip empty parts
                            run = para.add_run(part)
                            run.font.name = 'Calibri'
                            run.font.size = Pt(12)
                            run.font.color.rgb = RGBColor(0, 0, 0)
                            
                            # Make every odd index bold (text between ** markers)
                            if i % 2 == 1:
                                run.font.bold = True
                    
                    # For headings, use left alignment instead of justify
                    para_format = para.paragraph_format
                    para_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
                    para_format.line_spacing = 1.15
                    para_format.space_before = Pt(6)
                    para_format.space_after = Pt(6)
                else:
                    # Regular paragraph content
                    run = para.add_run(paragraph_text.strip())
                    run.font.name = 'Calibri'
                    run.font.size = Pt(12)
                    run.font.color.rgb = RGBColor(0, 0, 0)
                    
                    # Use justify alignment for regular content
                    para_format = para.paragraph_format
                    para_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                    para_format.line_spacing = 1.15
                    para_format.space_before = Pt(0)
                    para_format.space_after = Pt(8)
                    para_format.first_line_indent = Inches(0)
        
        doc.add_paragraph()  # Empty line
    
    @staticmethod
    def _add_account_table_section(doc, account_df):
        """Add account summary table section to document with professional formatting"""
        # Section heading
        accounts_heading = doc.add_heading('3. LOAN ACCOUNTS SUMMARY', level=1)
        accounts_heading.paragraph_format.space_before = Pt(12)
        accounts_heading.paragraph_format.space_after = Pt(6)
        
        accounts_heading_run = accounts_heading.runs[0]
        accounts_heading_run.font.name = 'Calibri'
        accounts_heading_run.font.size = Pt(14)
        accounts_heading_run.font.bold = True
        accounts_heading_run.font.color.rgb = RGBColor(0, 0, 0)
        
        # Add description
        desc_para = doc.add_paragraph(f"The following table shows {len(account_df)} most recent loan accounts based on sanction date:")
        desc_para.italic = True
        desc_para.paragraph_format.line_spacing = 1.15
        desc_para.paragraph_format.space_after = Pt(6)
        for run in desc_para.runs:
            run.font.name = 'Calibri'
            run.font.size = Pt(12)
            run.font.color.rgb = RGBColor(0, 0, 0)
        
        # Create accounts table
        accounts_table = doc.add_table(rows=1, cols=len(account_df.columns))
        accounts_table.style = 'Table Grid'
        accounts_table.alignment = WD_TABLE_ALIGNMENT.CENTER
        
        # Header row
        hdr_cells = accounts_table.rows[0].cells
        for i, column in enumerate(account_df.columns):
            hdr_cells[i].text = str(column)
            # Style header row with blue background
            hdr_cells[i]._tc.get_or_add_tcPr().append(parse_xml(r'<w:shd {} w:fill="D9E2F3"/>'.format(nsdecls('w'))))
            for paragraph in hdr_cells[i].paragraphs:
                paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                for run in paragraph.runs:
                    run.font.name = 'Calibri'
                    run.font.size = Pt(12)
                    run.font.bold = True
                    run.font.color.rgb = RGBColor(0, 0, 0)
        
        # Add data rows
        for _, row in account_df.iterrows():
            row_cells = accounts_table.add_row().cells
            for i, value in enumerate(row):
                row_cells[i].text = str(value)
                # Format data cells
                for paragraph in row_cells[i].paragraphs:
                    for run in paragraph.runs:
                        run.font.name = 'Calibri'
                        run.font.size = Pt(12)
                        run.font.color.rgb = RGBColor(0, 0, 0)
                    paragraph.paragraph_format.space_after = Pt(0)
        
        doc.add_paragraph()  # Empty line
    
    @staticmethod
    def _add_footer_section(doc):
        """Add footer section to document with professional formatting"""
        separator_para = doc.add_paragraph('_' * 80)
        separator_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for run in separator_para.runs:
            run.font.color.rgb = RGBColor(0, 0, 0)
        
        footer_para = doc.add_paragraph()
        disclaimer_run = footer_para.add_run("DISCLAIMER: ")
        disclaimer_run.bold = True
        disclaimer_run.font.name = 'Calibri'
        disclaimer_run.font.size = Pt(12)
        disclaimer_run.font.color.rgb = RGBColor(0, 0, 0)
        
        disclaimer_text_run = footer_para.add_run("This analysis is generated based on the provided CIBIL report data and is intended for internal assessment purposes only. The recommendations should be considered alongside other factors in the lending decision process.")
        disclaimer_text_run.font.name = 'Calibri'
        disclaimer_text_run.font.size = Pt(12)
        disclaimer_text_run.font.color.rgb = RGBColor(0, 0, 0)
        footer_para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        footer_para.paragraph_format.line_spacing = 1.15
        
        footer_para2 = doc.add_paragraph()
        generated_run = footer_para2.add_run("Generated by CIBIL Report Analyzer | Confidential Document")
        generated_run.italic = True
        generated_run.font.name = 'Calibri'
        generated_run.font.size = Pt(12)
        generated_run.font.color.rgb = RGBColor(0, 0, 0)
        footer_para2.alignment = WD_ALIGN_PARAGRAPH.CENTER

class OllamaClient:
    """Class to handle Ollama API interactions"""
    
    @staticmethod
    def call_ollama(prompt, model="llama3.1:8b"):
        """Make API call to Ollama with error handling"""
        try:
            payload = {
                "model": model,
                "prompt": prompt,
                "stream": False,
                "options": {
                    "temperature": 0.7,
                    "top_p": 0.9,
                    "num_ctx": 8192
                }
            }
            
            response = requests.post(OLLAMA_BASE_URL, json=payload, timeout=OLLAMA_TIMEOUT)
            response.raise_for_status()
            
            return response.json().get('response', 'No response received')
            
        except requests.exceptions.ConnectionError:
            return "❌ Error: Cannot connect to Ollama. Please ensure Ollama is running on localhost:11434"
        except requests.exceptions.Timeout:
            return "❌ Error: Request timed out. The model might be taking too long to respond."
        except requests.exceptions.RequestException as e:
            return f"❌ Error: Request failed - {str(e)}"
        except Exception as e:
            return f"❌ Error: Unexpected error - {str(e)}"

def main():
    """Main Streamlit application"""
    # Page Configuration
    st.title("🏦 CIBIL Report Analyzer")
    st.markdown("Upload your CIBIL report PDF to generate detailed credit analysis")
    
    # File Upload
    uploaded_file = st.file_uploader(
        "Upload CIBIL Report PDF", 
        type=["pdf"], 
        help="Upload a complete CIBIL credit report (PDF format)"
    )
    
    # Model Selection
    selected_model = st.selectbox("Select Ollama Model", MODEL_OPTIONS, index=1)
    
    if not uploaded_file:
        st.info("👆 Please upload a CIBIL report PDF to begin analysis")
        return
    
    # Process PDF
    with st.spinner("Processing PDF..."):
        try:
            with pdfplumber.open(uploaded_file) as pdf:
                full_text = ""
                for page in pdf.pages:
                    page_text = page.extract_text()
                    if page_text:
                        full_text += page_text + "\n"
        except Exception as e:
            st.error(f"Error processing PDF: {str(e)}")
            return
    
    if not full_text.strip():
        st.error("No text could be extracted from the PDF. Please ensure it's a valid CIBIL report.")
        return
    
    # Extract Information
    extractor = CIBILExtractor()
    analyzer = CreditAnalyzer()
    
    personal_info = extractor.extract_personal_info(full_text)
    credit_score = extractor.extract_credit_score(full_text)
    account_summary = extractor.extract_account_summary(full_text)
    enquiry_info = extractor.extract_enquiry_info(full_text)
    score_classification = analyzer.classify_credit_score(credit_score)
    
    # Combine customer data
    customer_data = {
        **personal_info,
        'CIBIL_SCORE': credit_score,
        'SCORE_CLASSIFICATION': score_classification,
        **account_summary,
        **enquiry_info,
        'REPORT_DATE': datetime.now().strftime("%B %d, %Y")
    }
    
    # Display Customer Profile
    display_customer_profile(customer_data, credit_score, score_classification)
    
    # Generate Analysis
    if st.button("🔍 Generate Comprehensive CIBIL Analysis"):
        analysis_response = generate_analysis(customer_data, selected_model, analyzer)
        
        if analysis_response and not analysis_response.startswith("❌"):
            # Display Account Table after analysis is generated
            account_df = display_account_table(extractor, full_text)
            
            # Generate Word Document
            generate_word_document(customer_data, analysis_response, account_df)
    
    # Debug Information
    with st.expander("🔧 Debug Information (For Development)"):
        st.json(customer_data)
        st.text_area("Raw Text Sample (First 1000 chars)", full_text[:1000], height=200)

def display_customer_profile(customer_data, credit_score, score_classification):
    """Display customer profile section"""
    st.subheader("📋 Extracted Customer Profile")
    
    col1, col2, col3 = st.columns(3)
    
    with col1:
        st.metric("Customer Name", customer_data.get('FULL_NAME', 'N/A'))
        st.metric("PAN Number", customer_data.get('PAN', 'N/A'))
        st.metric("Phone", customer_data.get('PHONE', 'N/A'))
    
    with col2:
        st.metric("CIBIL Score", 
                 f"{credit_score} ({score_classification})" if credit_score else "N/A")
        st.metric("Total Accounts", customer_data.get('TOTAL_ACCOUNTS', 'N/A'))
        st.metric("Recent Enquiries", customer_data.get('RECENT_ENQUIRIES', 'N/A'))
    
    with col3:
        st.metric("Total Outstanding", customer_data.get('TOTAL_OUTSTANDING', 'N/A'))
        st.metric("Credit Limit", customer_data.get('CREDIT_LIMIT', 'N/A'))
        st.metric("Date of Birth", customer_data.get('DOB', 'N/A'))

def generate_analysis(customer_data, selected_model, analyzer):
    """Generate and display credit analysis"""
    with st.spinner(f"Generating detailed analysis using {selected_model}..."):
        prompt_template = analyzer.get_analysis_prompt_template()
        final_prompt = prompt_template.render(customer=customer_data)
        
        client = OllamaClient()
        analysis_response = client.call_ollama(final_prompt, model=selected_model)
        st.session_state['analysis_response'] = analysis_response
    
    # Display Analysis
    if 'analysis_response' in st.session_state:
        response_text = st.session_state['analysis_response']
        st.subheader("🔍 Generated CIBIL Analysis")
        st.markdown(response_text)
        return response_text
    
    return None

def display_account_table(extractor, full_text):
    """Display account summary table with only recent loans"""
    account_df = extractor.extract_account_table(full_text)
    
    if not account_df.empty:
        st.subheader("📘 Summary of Loan Accounts")
        st.markdown(f"*Showing {len(account_df)} most recent loan accounts based on sanction date*")
        st.dataframe(account_df, use_container_width=True)
    else:
        st.warning("No account data could be extracted.")
    
    return account_df

def generate_word_document(customer_data, analysis_text, account_df):
    """Generate and provide download for comprehensive Word document"""
    try:
        # Generate Word document
        word_generator = WordDocumentGenerator()
        doc = word_generator.create_comprehensive_report(customer_data, analysis_text, account_df)
        
        # Save to bytes buffer
        doc_buffer = io.BytesIO()
        doc.save(doc_buffer)
        doc_buffer.seek(0)
        
        # Create filename
        customer_name = customer_data.get('FULL_NAME', 'Customer').replace(' ', '_').replace('/', '_')
        filename = f"CIBIL_Analysis_Report_{customer_name}_{datetime.now().strftime('%Y%m%d_%H%M')}.docx"
        
        # Display download button
        st.success("✅ Comprehensive Word document generated successfully!")
        st.download_button(
            label="📄 Download Complete CIBIL Analysis Report (Word)",
            data=doc_buffer.getvalue(),
            file_name=filename,
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )
        
    except Exception as e:
        st.error(f"Error generating Word document: {str(e)}")
        st.info("💡 Make sure you have installed python-docx: pip install python-docx")

if __name__ == "__main__":
    main()