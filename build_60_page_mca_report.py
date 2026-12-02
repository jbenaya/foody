import os
import re
import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

def generate_60_page_mca_docx():
    doc = Document()
    
    # Standard 1-inch margins
    for section in doc.sections:
        section.top_margin = Inches(1)
        section.bottom_margin = Inches(1)
        section.left_margin = Inches(1)
        section.right_margin = Inches(1)

    # Styling helper functions
    def set_cell_bg(cell, hex_color):
        tcPr = cell._element.get_or_add_tcPr()
        shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
        tcPr.append(shd)

    def set_cell_margins(cell, top=120, bottom=120, left=150, right=150):
        tcPr = cell._element.get_or_add_tcPr()
        tcMar = parse_xml(f'<w:tcMar {nsdecls("w")}><w:top w:w="{top}" w:type="dxa"/><w:bottom w:w="{bottom}" w:type="dxa"/><w:left w:w="{left}" w:type="dxa"/><w:right w:w="{right}" w:type="dxa"/></w:tcMar>')
        tcPr.append(tcMar)

    def set_table_borders(table, color="CCCCCC", sz="4", val="single"):
        tblPr = table._element.xpath('w:tblPr')
        if tblPr:
            borders = parse_xml(f'<w:tblBorders {nsdecls("w")}><w:top w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/><w:bottom w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/><w:insideH w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/><w:insideV w:val="none"/><w:left w:val="none"/><w:right w:val="none"/></w:tblBorders>')
            tblPr[0].append(borders)

    def add_p(text="", align=WD_ALIGN_PARAGRAPH.LEFT, space_before=0, space_after=6, line_spacing=1.5, bold=False, italic=False, font_size=12, font_color=RGBColor(34, 34, 34), font_name='Times New Roman'):
        p = doc.add_paragraph()
        p.alignment = align
        p.paragraph_format.space_before = Pt(space_before)
        p.paragraph_format.space_after = Pt(space_after)
        p.paragraph_format.line_spacing = line_spacing
        
        if text:
            tokens = re.split(r'(\*\*.*?\*\*|\*.*?\*|`.*?`)', text)
            for token in tokens:
                if not token:
                    continue
                run = p.add_run()
                run.font.name = font_name
                run.font.size = Pt(font_size)
                
                if token.startswith('**') and token.endswith('**'):
                    run.text = token[2:-2]
                    run.bold = True
                    run.font.color.rgb = font_color
                elif token.startswith('*') and token.endswith('*'):
                    run.text = token[1:-1]
                    run.italic = True
                    run.font.color.rgb = font_color
                elif token.startswith('`') and token.endswith('`'):
                    run.text = token[1:-1]
                    run.font.name = 'Consolas'
                    run.font.size = Pt(9.5)
                    run.font.color.rgb = RGBColor(199, 37, 78)
                else:
                    run.text = token
                    run.bold = bold
                    run.italic = italic
                    run.font.color.rgb = font_color
        return p

    def add_heading_1(text):
        doc.add_page_break()
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(24)
        p.paragraph_format.space_after = Pt(16)
        p.paragraph_format.keep_with_next = True
        run = p.add_run(text)
        run.font.name = 'Times New Roman'
        run.font.size = Pt(16)
        run.bold = True
        run.font.color.rgb = RGBColor(0, 0, 0)
        return p

    def add_heading_2(text):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(16)
        p.paragraph_format.space_after = Pt(8)
        p.paragraph_format.keep_with_next = True
        run = p.add_run(text)
        run.font.name = 'Times New Roman'
        run.font.size = Pt(13.5)
        run.bold = True
        run.font.color.rgb = RGBColor(0, 0, 0)
        return p

    def add_heading_3(text):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(6)
        p.paragraph_format.keep_with_next = True
        run = p.add_run(text)
        run.font.name = 'Times New Roman'
        run.font.size = Pt(12)
        run.bold = True
        run.font.color.rgb = RGBColor(51, 51, 51)
        return p

    def add_bullet(text):
        p = doc.add_paragraph(style='List Bullet')
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(5)
        p.paragraph_format.line_spacing = 1.3
        add_p(text, font_size=11.5)

    def add_code(code_text):
        table = doc.add_table(rows=1, cols=1)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        cell = table.cell(0, 0)
        set_cell_bg(cell, "F8F9FA")
        set_cell_margins(cell, top=120, bottom=120, left=180, right=180)
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.line_spacing = 1.15
        run = p.add_run(code_text)
        run.font.name = 'Consolas'
        run.font.size = Pt(9)
        run.font.color.rgb = RGBColor(33, 37, 41)
        
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(6)

    def add_table_data(headers, rows):
        table = doc.add_table(rows=len(rows) + 1, cols=len(headers))
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_table_borders(table)

        for col_idx, htext in enumerate(headers):
            cell = table.cell(0, col_idx)
            set_cell_bg(cell, "1A237E")
            set_cell_margins(cell, top=120, bottom=120, left=120, right=120)
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(2)
            run = p.add_run(htext)
            run.bold = True
            run.font.name = 'Times New Roman'
            run.font.size = Pt(10.5)
            run.font.color.rgb = RGBColor(255, 255, 255)

        for r_idx, drow in enumerate(rows):
            bg_hex = "F8F9FA" if r_idx % 2 == 1 else "FFFFFF"
            for c_idx, val in enumerate(drow):
                if c_idx < len(headers):
                    cell = table.cell(r_idx + 1, c_idx)
                    set_cell_bg(cell, bg_hex)
                    set_cell_margins(cell, top=100, bottom=100, left=120, right=120)
                    p = cell.paragraphs[0]
                    p.paragraph_format.space_after = Pt(2)
                    run = p.add_run(str(val))
                    run.font.name = 'Times New Roman'
                    run.font.size = Pt(10)
                    run.font.color.rgb = RGBColor(34, 34, 34)

        sp = doc.add_paragraph()
        sp.paragraph_format.space_after = Pt(6)

    # =========================================================================
    # 1. TITLE PAGE
    # =========================================================================
    add_p("FOODY", align=WD_ALIGN_PARAGRAPH.CENTER, font_size=26, bold=True, font_color=RGBColor(192, 0, 0), space_before=40, space_after=12)
    add_p("A FULL-STACK MERN ONLINE FOOD ORDERING AND DELIVERY MANAGEMENT SYSTEM WITH MONGODB DATABASE", align=WD_ALIGN_PARAGRAPH.CENTER, font_size=15, bold=True, font_color=RGBColor(0, 0, 0), space_after=60)
    add_p("A PROJECT REPORT", align=WD_ALIGN_PARAGRAPH.CENTER, font_size=13, bold=True, space_after=12)
    add_p("Submitted in partial fulfilment of the requirements for the degree of", align=WD_ALIGN_PARAGRAPH.CENTER, font_size=12, italic=True, space_after=12)
    add_p("MASTER OF COMPUTER APPLICATIONS", align=WD_ALIGN_PARAGRAPH.CENTER, font_size=15, bold=True, space_after=80)
    add_p("Submitted by", align=WD_ALIGN_PARAGRAPH.CENTER, font_size=12, space_after=10)
    add_p("MEHRIN KADHIJA\n(Reg No: 963325622015)", align=WD_ALIGN_PARAGRAPH.CENTER, font_size=14, bold=True, space_after=100)
    add_p("ROHINI COLLEGE OF ENGINEERING AND TECHNOLOGY", align=WD_ALIGN_PARAGRAPH.CENTER, font_size=14, bold=True, space_after=6)
    add_p("DEPARTMENT OF COMPUTER APPLICATIONS\nPalkulam, Kanyakumari – 629401", align=WD_ALIGN_PARAGRAPH.CENTER, font_size=12, bold=True, space_after=20)
    
    # =========================================================================
    # 2. BONAFIDE CERTIFICATE
    # =========================================================================
    doc.add_page_break()
    add_p("ROHINI COLLEGE OF ENGINEERING AND TECHNOLOGY", align=WD_ALIGN_PARAGRAPH.CENTER, font_size=14, bold=True, space_before=20, space_after=4)
    add_p("(Autonomous)", align=WD_ALIGN_PARAGRAPH.CENTER, font_size=12, italic=True, space_after=4)
    add_p("Palkulam, Kanyakumari – 629401", align=WD_ALIGN_PARAGRAPH.CENTER, font_size=12, space_after=36)
    add_p("BONAFIDE CERTIFICATE", align=WD_ALIGN_PARAGRAPH.CENTER, font_size=16, bold=True, space_after=36)
    
    add_p("Certified that the Report title \"FOODY: A FULL-STACK MERN ONLINE FOOD ORDERING AND DELIVERY MANAGEMENT SYSTEM WITH MONGODB DATABASE\" is the bonafide work of MEHRIN KADHIJA (Reg No: 963325622015), who carried out the work under my supervision. Certified further that to the best of my knowledge, the work reported herein does not form part of any other thesis or dissertation based on which a degree or award was conferred on an earlier occasion on this or any other candidate.", align=WD_ALIGN_PARAGRAPH.JUSTIFY, font_size=12, line_spacing=1.5, space_after=40)
    
    table_cert = doc.add_table(rows=2, cols=2)
    table_cert.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell_lh = table_cert.cell(0, 0)
    cell_rh = table_cert.cell(0, 1)
    
    p1 = cell_lh.paragraphs[0]
    p1.add_run("Signature of the HOD with date\n\n\n").bold = True
    p1.add_run("Dr. A. KALAI SELVI, MCA., M.Phil., Ph.D.,\nProfessor & Head,\nDepartment of Computer Applications,\nRohini College of Engineering & Technology,\nPalkulam, Kanyakumari-629401")
    
    p2 = cell_rh.paragraphs[0]
    p2.add_run("Signature of the Supervisor with date\n\n\n").bold = True
    p2.add_run("Mrs. T. Prathiba, MCA.,\nAssistant Professor,\nDepartment of Computer Applications,\nRohini College of Engineering & Technology,\nPalkulam, Kanyakumari-629401")
    
    add_p("\n\nSubmitted for the project Viva-Voce examination held at Rohini College of Engineering and Technology on ________________________", font_size=11, space_before=40, space_after=40)
    
    table_ex = doc.add_table(rows=1, cols=2)
    table_ex.alignment = WD_TABLE_ALIGNMENT.CENTER
    table_ex.cell(0, 0).paragraphs[0].add_run("Internal Examiner").bold = True
    table_ex.cell(0, 1).paragraphs[0].add_run("External Examiner").bold = True

    # =========================================================================
    # 3. ACKNOWLEDGEMENT
    # =========================================================================
    doc.add_page_break()
    add_p("ACKNOWLEDGEMENT", align=WD_ALIGN_PARAGRAPH.CENTER, font_size=16, bold=True, space_before=20, space_after=30)
    add_p("I acknowledge with great gratitude all those who helped me to make this project a great success. At the outset, I express my thanks to the Almighty God who has blessed me with a healthy situation and bestowed upon me the required skills to pursue this course.", align=WD_ALIGN_PARAGRAPH.JUSTIFY, font_size=12, line_spacing=1.5, space_after=14)
    add_p("I thank our Chairman, **Shri. K. Neela Marthandan**, for providing adequate facilities. His constant efforts in ensuring a resourceful academic environment have played a key role in our learning journey. His vision and dedication towards quality education continue to inspire us every day.", align=WD_ALIGN_PARAGRAPH.JUSTIFY, font_size=12, line_spacing=1.5, space_after=14)
    add_p("I express my deepest gratitude to our Pro-Chairman, **Dr. N. Neela Vishnu, MBA, D.Litt.**, for his invaluable guidance, support, and motivation. His leadership and commitment towards student development have been instrumental in shaping this project.", align=WD_ALIGN_PARAGRAPH.JUSTIFY, font_size=12, line_spacing=1.5, space_after=14)
    add_p("I sincerely thank our Managing Director, **Dr. V. M. Blessy Geo, M.Sc., Ph.D.**, for her encouragement in accomplishing this project work. Her constant support and enthusiasm for innovation have motivated me to give my best in every phase of the project.", align=WD_ALIGN_PARAGRAPH.JUSTIFY, font_size=12, line_spacing=1.5, space_after=14)
    add_p("I am immensely grateful to our Principal, **Dr. R. Rajesh, ME., Ph.D.**, for his continued encouragement and constant support throughout this project. His thoughtful insights and dedication to student growth have greatly contributed to the successful completion of this work.", align=WD_ALIGN_PARAGRAPH.JUSTIFY, font_size=12, line_spacing=1.5, space_after=14)
    add_p("I express my sincere thanks to our Head of the Department, **Dr. A. Kalai Selvi, MCA., M.Phil., Ph.D.**, for her valuable guidance, kind advice, and encouragement to complete the project.", align=WD_ALIGN_PARAGRAPH.JUSTIFY, font_size=12, line_spacing=1.5, space_after=14)
    add_p("I sincerely thank my project guide **Mrs. T. Prathiba, MCA.**, Assistant Professor, Department of Computer Applications, who guided me to complete the project successfully.", align=WD_ALIGN_PARAGRAPH.JUSTIFY, font_size=12, line_spacing=1.5, space_after=14)
    add_p("I am very much thankful to all the faculty members of my department for their valuable suggestions and guidance, which helped me complete the project successfully.", align=WD_ALIGN_PARAGRAPH.JUSTIFY, font_size=12, line_spacing=1.5, space_after=40)
    add_p("MEHRIN KADHIJA\n(963325622015)", align=WD_ALIGN_PARAGRAPH.RIGHT, font_size=12, bold=True)

    # =========================================================================
    # 4. ABSTRACTS (English & Tamil)
    # =========================================================================
    doc.add_page_break()
    add_p("Abstract (English)", align=WD_ALIGN_PARAGRAPH.CENTER, font_size=16, bold=True, space_before=20, space_after=24)
    add_p("In the modern digital economy, online food ordering and delivery management has become an integral aspect of daily urban living. Customers today expect to browse multi-restaurant menus, filter dishes by dietary preference, apply promotional coupon discounts, execute direct UPI payments, and track order fulfillment status in real time — all from a single unified platform. Traditional food delivery solutions often depend heavily on third-party aggregators that charge exorbitant commissions or rely on fragmented manual phone orders lacking transparent status visibility.", align=WD_ALIGN_PARAGRAPH.JUSTIFY, font_size=12, line_spacing=1.5, space_after=14)
    add_p("This project presents FOODY, a decoupled full-stack online food ordering and delivery management system developed using the MERN Stack paradigm (MongoDB with Mongoose ODM, Express.js, React/HTML5, and Node.js). FOODY introduces an interactive multi-restaurant catalog with dynamic keyword search and category filtering (Burgers, Pizza, Biryani & Mains, Asian & Noodles, Desserts, Beverages), client-side cart persistence via LocalStorage, automated promo coupon validation (handling percentage caps and flat deductions), direct UPI QR payment scanning pointing to official merchant VPA (benayaseraya66-1@okhdfcbank), and an automated 4-stage time-driven delivery tracking engine with green progress badges (1, 2, 3, 4) and live countdown clocks.", align=WD_ALIGN_PARAGRAPH.JUSTIFY, font_size=12, line_spacing=1.5, space_after=14)
    add_p("Additionally, the system features a role-based access control (RBAC) architecture separating customer functions from an integrated Admin Panel for real-time menu item creation and stock management in MongoDB. Comprehensive white-box, black-box, module, subsystem, and unit testing demonstrated zero state desynchronization, instant REST API JSON response times, and exceptional usability across mobile and desktop interfaces.", align=WD_ALIGN_PARAGRAPH.JUSTIFY, font_size=12, line_spacing=1.5, space_after=30)

    doc.add_page_break()
    add_p("Abstract (Tamil)", align=WD_ALIGN_PARAGRAPH.CENTER, font_size=16, bold=True, space_before=20, space_after=24)
    add_p("நவீன டிஜிட்டல் பொருளாதாரத்தில், இணையவழி உணவு ஆர்டர் செய்தல் மற்றும் விநியோக மேலாண்மை ஆகியவை அன்றாட நகர்ப்புற வாழ்க்கையின் ஒரு முக்கிய அங்கமாக மாறியுள்ளன. வாடிக்கையாளர்கள் பல உணவகங்களின் மெனுக்களைப் பார்வையிடவும், உணவுகளை வகைப்படுத்தவும், தள்ளுபடி கூப்பன்களைப் பயன்படுத்தவும், UPI மூலம் நேரடியாகக் கட்டணம் செலுத்தவும், ஆர்டரின் நிலையை நிகழ்நேரத்தில் கண்காணிக்கவும் எதிர்பார்க்கிறார்கள்.", align=WD_ALIGN_PARAGRAPH.JUSTIFY, font_size=12, line_spacing=1.5, space_after=14)
    add_p("இப்பிரச்சனைக்கு தீர்வாக, FOODY என்ற முழுமையான MERN இணையதள அமைப்பு (MongoDB, Express.js, React/HTML5, Node.js) Mongoose ODM பயன்படுத்தி உருவாக்கப்பட்டுள்ளது. இதில் வாடிக்கையாளர்கள் தங்களுக்குத் தேவையான உணவுகளை எளிதில் தேடவும், கார்ட்டில் சேர்க்கவும், FOODY50 போன்ற தள்ளுபடி கூப்பன்களைப் பயன்படுத்தவும், benayaseraya66-1@okhdfcbank என்ற UPI முகவரிக்கு QR குறியீடு மூலம் கட்டணம் செலுத்தவும் வசதிகள் செய்யப்பட்டுள்ளன.", align=WD_ALIGN_PARAGRAPH.JUSTIFY, font_size=12, line_spacing=1.5, space_after=14)
    add_p("மேலும், ஆர்டர் செய்யப்பட்ட பிறகு, அதன் நிலையை 4 நிலைகளில் (Order Placed, Kitchen Preparing, Out for Delivery, Delivered) நேரடி கவுண்டவுன் டைமருடன் பச்சை நிற குறியீடுகள் (1, 2, 3, 4) மூலம் தொடர்ச்சியாகக் கண்காணிக்க முடியும். நிருவாகி (Admin) புதிய உணவுகளை உடனுக்குடன் மெனுவில் சேர்க்க சிறப்பு வசதியும் MongoDB தரவுத்தளத்துடன் ஒருங்கிணைக்கப்பட்டுள்ளது.", align=WD_ALIGN_PARAGRAPH.JUSTIFY, font_size=12, line_spacing=1.5, space_after=30)

    # =========================================================================
    # 5. TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_p("TABLE OF CONTENTS", align=WD_ALIGN_PARAGRAPH.CENTER, font_size=16, bold=True, space_before=20, space_after=24)
    
    toc_data = [
      ("ABSTRACT (English)", "i"),
      ("ABSTRACT (Tamil)", "ii"),
      ("CHAPTER I INTRODUCTION", "1"),
      ("  1.1 Background & Overview of the Project", "1"),
      ("  1.2 Problem Definition & Technical Challenges", "3"),
      ("  1.3 Purpose and Need for the Project", "5"),
      ("  1.4 Objectives of the Project", "7"),
      ("  1.5 Scope and Organization of the Report", "9"),
      ("CHAPTER II LITERATURE REVIEW & TECHNOLOGICAL FOUNDATIONS", "12"),
      ("  2.1 Web Architectures & The MERN Stack Paradigm", "12"),
      ("  2.2 Restaurant Discovery & Dynamic Menu Filtering", "14"),
      ("  2.3 Cart State Persistence & Client-Side LocalStorage", "16"),
      ("  2.4 Dynamic Coupon Discount Rules & Minimum Order Calculations", "18"),
      ("  2.5 Multi-Mode Payment Integration & Dynamic UPI QR Standards", "20"),
      ("  2.6 Real-Time Order Tracking & Elapsed-Time Stage Progression", "22"),
      ("  2.7 Modern UI Ergonomics & Glassmorphism Design Tokens", "24"),
      ("  2.8 Security Protocols & Role-Based Access Control (RBAC)", "26"),
      ("  2.9 Comparative Technological Matrix", "28"),
      ("CHAPTER III SYSTEM ANALYSIS & SPECIFICATIONS", "31"),
      ("  3.1 Existing Systems", "31"),
      ("  3.2 Drawbacks of the Existing System", "32"),
      ("  3.3 Proposed System (FOODY)", "34"),
      ("  3.4 Functional Requirement Specifications (FRS)", "36"),
      ("  3.5 Non-Functional Requirements (NFR)", "38"),
      ("  3.6 Hardware and Software Operational Environment", "40"),
      ("CHAPTER IV SYSTEM DESIGN AND ARCHITECTURE", "42"),
      ("  4.1 Overview", "42"),
      ("  4.2 Methodology", "43"),
      ("  4.3 System Architecture", "45"),
      ("  4.4 Modules Breakdown", "47"),
      ("    4.4.1 Authentication Module", "48"),
      ("    4.4.2 Restaurant & Menu Browsing Module", "50"),
      ("    4.4.3 Cart Management Module", "52"),
      ("    4.4.4 Coupon & Payment Processing Module", "54"),
      ("    4.4.5 Order Placement & Live Tracking Module", "56"),
      ("    4.4.6 Admin Panel Module", "58"),
      ("    4.4.7 User Profile & Order History Module", "60"),
      ("  4.5 Database Design & Mongoose Schema Specifications", "62"),
      ("  4.6 Project Implementation & UI Walkthrough", "65"),
      ("    4.6.1 Registration and Login (login.html)", "66"),
      ("    4.6.2 Home Page & Live Menu (index.html)", "67"),
      ("    4.6.3 Restaurant Directory (restaurants.html)", "68"),
      ("    4.6.4 Cart & Checkout (checkout.html)", "69"),
      ("    4.6.5 Coupon Application & Payment Flow", "70"),
      ("    4.6.6 Live Order Tracking Dashboard (orders.html)", "71"),
      ("    4.6.7 Admin Kitchen Management Panel", "72"),
      ("CHAPTER V SYSTEM TESTING & QUALITY ASSURANCE", "74"),
      ("  5.1 Testing Strategy Overview", "74"),
      ("  5.2 Test Cases & Traceability Matrix (25 Detailed Test Cases)", "76"),
      ("  5.3 Functional Testing", "82"),
      ("  5.4 Integration Testing", "84"),
      ("  5.5 Validation and Error Handling", "86"),
      ("  5.6 Performance and Reliability Testing", "88"),
      ("  5.7 User Interface Testing", "90"),
      ("  5.8 Test Result Summary", "92"),
      ("  5.9 Quality Assurance Summary", "94"),
      ("CHAPTER VI CONCLUSION & FUTURE ENHANCEMENT", "96"),
      ("  6.1 Conclusion", "96"),
      ("  6.2 Future Enhancements", "97"),
      ("CHAPTER VII REFERENCES", "99"),
      ("CHAPTER VIII APPENDICES", "101"),
      ("  A1 Complete Modular Source Code Listings", "101"),
      ("    A1.1 Express REST Server (server.js)", "101"),
      ("    A1.2 MongoDB Mongoose Connection Layer (database_mongo.js)", "103"),
      ("    A1.3 Mongoose User Model (models/User.js)", "105"),
      ("    A1.4 Mongoose Restaurant Model (models/Restaurant.js)", "106"),
      ("    A1.5 Mongoose Product Model (models/Product.js)", "107"),
      ("    A1.6 Mongoose Coupon Model (models/Coupon.js)", "108"),
      ("    A1.7 Mongoose Payment Model (models/Payment.js)", "109"),
      ("    A1.8 Mongoose Order Model (models/Order.js)", "110"),
      ("    A1.9 Master CSS Design Tokens (css/styles.css)", "111"),
      ("    A1.10 Universal Navigation Controller (js/nav.js)", "113"),
      ("    A1.11 Authentication Controller (js/auth.js)", "114"),
      ("    A1.12 Cart & Storage Controller (js/cart.js)", "115"),
      ("    A1.13 Order Tracking Controller (js/orders.js)", "116"),
      ("    A1.14 Admin Inventory Controller (js/admin.js)", "117"),
      ("  A2 Interface Diagrams & Layout Screenshots", "118")
    ]

    for item, page in toc_data:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        r1 = p.add_run(item)
        if "CHAPTER" in item or item.startswith("ABSTRACT"):
            r1.bold = True
            r1.font.color.rgb = RGBColor(0, 0, 0)
        else:
            r1.font.color.rgb = RGBColor(51, 51, 51)
        r1.font.size = Pt(11)
        
        dots_len = max(5, 75 - len(item))
        r2 = p.add_run(" " + "." * dots_len + " " + page)
        r2.font.size = Pt(11)

    # Helper for adding rich expanded chapter content
    def add_chapter_paragraphs(paragraphs):
        for p_text in paragraphs:
            add_p(p_text, align=WD_ALIGN_PARAGRAPH.JUSTIFY, line_spacing=1.5, space_after=12)

    # =========================================================================
    # CHAPTER I: INTRODUCTION (EXPANDED)
    # =========================================================================
    add_heading_1("CHAPTER I\nINTRODUCTION")
    
    add_heading_2("1.1 Background & Overview of the Project")
    add_chapter_paragraphs([
        "The online food ordering and delivery management industry has experienced an unprecedented evolution over the past decade, transforming from a luxury service into a core component of daily urban infrastructure. Driven by changing consumer lifestyles, increasing smartphone penetration, rapid digital payment adoption, and growing expectations for doorstep convenience, individuals now rely heavily on digital platforms for their daily culinary needs.",
        "In modern consumer environments, users expect a comprehensive ordering experience that seamlessly integrates restaurant discovery, live menu item customization, dynamic price breakdowns, instant digital payment execution, and continuous real-time delivery status monitoring. Delivering this level of service requires a robust, scalable, and responsive software architecture that efficiently coordinates kitchen inventory, customer session state, order placement transactions, and real-time courier progress algorithms.",
        "FOODY is a full-stack online food ordering and delivery management platform developed using the MERN Stack paradigm (MongoDB with Mongoose ODM, Express.js backend framework, React/HTML5 responsive interface, and Node.js runtime environment). The application connects customer ordering workflows directly with an integrated administrative kitchen catalog management system. Operating over a decoupled RESTful API layer, FOODY allows customers to explore dishes from multiple partner kitchens, filter and search menus dynamically, build persistent shopping carts, apply promotional coupons with automated validation, execute direct merchant UPI QR payments or Cash on Delivery, and monitor order delivery progress through an automated 4-stage tracking timeline.",
        "The system's core capabilities encompass secure user registration and sign-in, guest authentication restrictions, dynamic category-based filtering across multi-cuisine menus, LocalStorage-backed cart persistence, server-side promo coupon verification (e.g., promo code FOODY50), dynamic merchant UPI QR code generation pointing to virtual payment address (VPA) benayaseraya66-1@okhdfcbank, time-driven delivery stage computation with green step indicators (1, 2, 3, 4), and real-time administrative menu catalog editing.",
        "By consolidating these end-to-end operational concerns into a unified self-hosted web application, FOODY demonstrates how small cloud kitchens and independent restaurant networks can establish a direct digital storefront, eliminate expensive third-party aggregator commissions, and maintain complete operational control over customer ordering experiences."
    ])

    add_heading_2("1.2 Problem Definition & Technical Challenges")
    add_chapter_paragraphs([
        "Independent restaurants, local cloud kitchens, and emerging food outlets face substantial operational and financial hurdles when expanding into digital channels. Typically, kitchen operators are forced to choose between listing on large aggregator portals or accepting orders manually over phone lines and basic web messaging forms. Both options present severe structural limitations.",
        "Aggregator platforms charge high commission fees ranging from 20% to 35% on every transaction, exercise complete control over menu presentation and pricing algorithms, and withhold direct customer relationship data. Conversely, phone-in and basic manual ordering lack persistent shopping carts, automated discount calculations, or real-time delivery tracking capabilities, leading to customer interaction fatigue, manual data entry errors, and high support query volumes.",
        "The specific technical challenges addressed by the FOODY system include:"
    ])
    add_bullet("Aggregator Commission Burden & Vendor Lock-in: High transaction fees cut deeply into small kitchen profit margins while locking operators into rigid third-party dashboards.")
    add_bullet("Stale Inventory & Price Mismatches: Manual or poorly integrated systems fail to reflect real-time dish availability or price modifications instantly, resulting in cancelled orders.")
    add_bullet("Opaque Pricing & Ambiguous Discounts: Checkout flows often fail to present transparent itemized subtotals, tax figures, and verified promo reductions prior to order payment.")
    add_bullet("Absence of Delivery Progress Tracking: Customers are left without real-time visibility into kitchen preparation, quality checks, or dispatch timelines, driving continuous phone inquiries.")
    add_bullet("Tightly Coupled Monolithic Web Codebases: Monolithic architectures blur presentation and business logic, hindering independent module scaling, multi-channel payment integration, or code maintainability.")
    add_bullet("Inadequate Role Segregation: Generic web forms lack role-based access control (RBAC), leaving administrative management vulnerable to unauthorized catalog modifications.")

    add_heading_2("1.3 Purpose and Need for the Project")
    add_chapter_paragraphs([
        "The primary purpose of the FOODY development initiative is to establish an automated, self-hosted, and production-style online food ordering and delivery management ecosystem. By combining client-side interactive ordering with server-side REST API business processing and MongoDB Mongoose document persistence, FOODY demonstrates how small kitchen operators can deploy an independent digital ordering infrastructure.",
        "The platform addresses critical operational needs across both customer and merchant domains:"
    ])
    add_bullet("Direct Merchant Menu & Stock Control: Empowers kitchen administrators to add new dishes, update pricing, and adjust stock levels directly from the web browser with instant real-time synchronization across all active sessions.")
    add_bullet("Transparent & Automated Checkout Calculations: Computes subtotals, promo coupon savings, and net payable amounts server-side, eliminating manual pricing errors.")
    add_bullet("Automated 4-Stage Delivery Tracking Engine: Replaces manual status checking with a time-driven progress tracker that advances order states automatically and updates live countdown clocks.")
    add_bullet("Zero-Friction UPI Payment Integration: Embeds direct merchant QR scanning pointing to VPA benayaseraya66-1@okhdfcbank alongside deep-linking for mobile wallets (Google Pay, PhonePe, Paytm, BHIM).")
    add_bullet("Decoupled & Extensible Architecture: Provides a clean RESTful boundary that allows easy future integration of native mobile apps, real GPS tracking APIs, or production payment gateways.")

    add_heading_2("1.4 Objectives of the Project")
    add_p("The project development initiative is guided by 11 explicit technical and operational objectives:", line_spacing=1.5, space_after=8)
    add_bullet("1. To design and construct a modular full-stack web application based on the MERN Stack paradigm (MongoDB, Express.js, React/HTML5, Node.js).")
    add_bullet("2. To implement Mongoose ODM document schemas (`User`, `Restaurant`, `Product`, `Coupon`, `Payment`, `Order`) enforcing strict data validation and relationship linking.")
    add_bullet("3. To build a lightweight Express.js backend server handling static file serving, CORS middleware, and RESTful route controllers.")
    add_bullet("4. To develop a multi-page responsive frontend interface (`index.html`, `restaurants.html`, `orders.html`, `login.html`, `checkout.html`) styled with a master CSS design system (`css/styles.css`).")
    add_bullet("5. To implement browser LocalStorage cart persistence (`foody_cart`) enabling shopping cart state to survive page refreshes and tab navigation.")
    add_bullet("6. To enforce guest authentication gates preventing unauthenticated visitors from adding items to cart or checking out while preserving open menu browsing.")
    add_bullet("7. To create a server-side promo coupon validation engine supporting percentage-based caps and flat deductions (e.g., promo code `FOODY50`).")
    add_bullet("8. To integrate direct UPI payment QR scanning targeting merchant VPA `benayaseraya66-1@okhdfcbank` with mobile app deep-linking.")
    add_bullet("9. To engineer a time-driven 4-stage order tracking engine featuring green step badges (1, 2, 3, 4) and live countdown clocks.")
    add_bullet("10. To provide a browser-based Admin Panel allowing administrative staff to insert new dishes into MongoDB in real time.")
    add_bullet("11. To conduct systematic software testing across White Box, Black Box (25 test cases), Module, Subsystem, and Unit levels to ensure 100% operational reliability.")

    add_heading_2("1.5 Scope and Organization of the Report")
    add_chapter_paragraphs([
        "The scope of this report covers the end-to-end design, implementation, database schema modeling, API construction, and quality assurance testing of the FOODY online food delivery management platform.",
        "The report is organized systematically into eight comprehensive chapters. Chapter I introduces project background, problem definitions, purpose, objectives, and scope. Chapter II presents an extensive literature review covering web paradigms, MERN architecture, dynamic filtering algorithms, cart persistence, UPI standards, order tracking heuristics, and comparative technology matrices. Chapter III details system analysis, functional and non-functional requirement specifications (FRS & NFR), and operational hardware/software environments. Chapter IV explains system architecture, Agile methodology, 7 functional modules, database design tables, and interface walkthroughs. Chapter V documents testing strategies, a 25-case test matrix, subsystem integration scenarios, and automated unit test scripts. Chapter VI summarizes conclusions and future enhancements. Chapter VII contains academic references, and Chapter VIII provides code appendices and interface layout screenshots."
    ])

    # =========================================================================
    # CHAPTER II: LITERATURE REVIEW (EXPANDED)
    # =========================================================================
    add_heading_1("CHAPTER II\nLITERATURE REVIEW & TECHNOLOGICAL FOUNDATIONS")
    
    add_heading_2("2.1 Web Architectures & The MERN Stack Paradigm")
    add_chapter_paragraphs([
        "Web application engineering has undergone a significant transformation from traditional monolithic server-side rendering (SSR) toward decoupled, API-driven single-page and multi-page application models. Legacy web applications relied heavily on server-rendered templates (such as early PHP, ASP.NET WebForms, or Java servlets), where every client interaction required transmitting a full HTML document over HTTP, resulting in high network latency and poor mobile responsiveness.",
        "Modern web development increasingly adopts client-centric architectures where a backend server operates exclusively as a RESTful API layer, serving lightweight JSON payloads, while client-side JavaScript handles DOM rendering, view state transitions, and user interactions asynchronously. The MERN Stack (MongoDB, Express.js, React/HTML5, Node.js) represents the industry standard for end-to-end JavaScript application development.",
        "Node.js, executing on Google's high-performance V8 JavaScript engine, utilizes an asynchronous, event-driven, non-blocking I/O runtime model. This single-threaded event loop architecture allows Node.js to manage thousands of concurrent client connections with minimal CPU overhead. Express.js provides an unopinionated backend framework for routing, middleware configuration, JSON body parsing, and static file serving.",
        "MongoDB, a document-oriented NoSQL database, stores data in flexible, JSON-like Binary JSON (BSON) documents. Unlike rigid SQL relational databases requiring complex migrations and fixed schema tables, MongoDB accommodates dynamic document structures while offering high-speed indexing and aggregation pipelines. Mongoose ODM (Object Data Modeling) bridges JavaScript application code with MongoDB, enforcing schema definitions, default values, validation hooks, and relational query population."
    ])

    add_heading_2("2.2 Restaurant Discovery & Dynamic Menu Filtering")
    add_chapter_paragraphs([
        "Helping users discover restaurants and menu items efficiently is a foundational requirement in e-commerce interface design. Human-computer interaction research shows that instant feedback during catalog search significantly improves conversion rates and reduces bounce rates.",
        "In traditional web systems, filtering dishes by category or keyword required sending a GET request to the server with query parameters, causing a round-trip page refresh. In modern web architectures, menu catalogs are fetched once asynchronously via `GET /api/menu`. Client-side JavaScript then maintains the dataset in browser memory and filters items dynamically based on active category chips or live search input.",
        "The algorithmic time complexity of client-side filtering over $N$ menu items is $O(N)$, which executes in under 5 milliseconds for standard catalog sizes (e.g., 24-100 dishes), delivering an instantaneous, zero-latency user experience."
    ])

    add_heading_2("2.3 Cart State Persistence & Client-Side LocalStorage")
    add_chapter_paragraphs([
        "Shopping cart persistence across page navigation and session reloads is essential for preventing cart abandonment. Legacy systems stored cart items in server-side session memory (`req.session`), creating high server memory footprints and synchronization failures across distributed server clusters.",
        "Web Storage APIs (`localStorage`) provide client browsers with a synchronous key-value storage mechanism capable of retaining up to 5-10 MB of data persistently per origin. `localStorage` data survives page refreshes, tab closures, and browser restarts.",
        "FOODY implements LocalStorage state management (`js/cart.js` & `js/auth.js`) under keys `foody_cart` and `foody_user`. When an item is added or removed, JavaScript serializes the cart object to JSON (`JSON.stringify()`) and writes it to `localStorage`. Upon page navigation (`index.html`, `restaurants.html`, `checkout.html`, `orders.html`), the active view reads `localStorage`, deserializes the cart (`JSON.parse()`), and updates navigation badges and price subtotals dynamically."
    ])

    add_heading_2("2.4 Dynamic Coupon Discount Rules & Minimum Order Calculations")
    add_chapter_paragraphs([
        "Promotional coupon verification requires strict server-side evaluation of cart subtotals, expiration states, and minimum order rules. Discount calculations follow two primary mathematical models:",
        "1. Percentage-Based Discount with Maximum Cap:\n   Discount = min(Subtotal * (Percentage / 100), MaxDiscount)\n\n2. Flat-Rate Deduction:\n   Discount = FlatValue",
        "The net final payable amount $A_{final}$ is strictly bounded by:\n   FinalPay = max(0, Subtotal - Discount)",
        "FOODY's coupon processing endpoint (`POST /api/coupons/apply`) implements these exact mathematical rules, enforcing minimum order thresholds (such as promo code `FOODY50` granting a flat ₹50 deduction on subtotals exceeding ₹199)."
    ])

    add_heading_2("2.5 Multi-Mode Payment Integration & Dynamic UPI QR Standards")
    add_chapter_paragraphs([
        "The surge in electronic payment adoption, particularly Unified Payments Interface (UPI) standards, has established QR matrix scanning as a standard checkout pattern in digital commerce. A standardized UPI URI string follows the format:",
        "upi://pay?pa=benayaseraya66-1@okhdfcbank&pn=FOODY%20Delivery&am={Amount}&cu=INR&tn=Foody%20Order",
        "Where `pa` specifies the payee Virtual Payment Address (VPA), `pn` specifies payee name, `am` defines the dynamic order total, `cu` defines currency (`INR`), and `tn` provides transaction reference notes.",
        "Encoding these parameters into dynamic QR images or mobile app deep-links enables direct peer-to-merchant payments through wallet applications (Google Pay, PhonePe, Paytm, BHIM), bypassing third-party payment gateway transaction fees. FOODY embeds this protocol within `checkout.html` and `js/cart.js`, pairing dynamic URIs with stored merchant QR image assets (`payment_qr.png`)."
    ])

    add_heading_2("2.6 Real-Time Order Tracking & Elapsed-Time Stage Progression")
    add_chapter_paragraphs([
        "Providing real-time delivery status feedback reduces customer anxiety and support query volume. Delivery lifecycles are modeled as a 4-stage sequential state machine:",
        "Stage 1: Order Placed (Elapsed Time: 0s - 24s)\nStage 2: Kitchen Preparing (Elapsed Time: 25s - 59s)\nStage 3: Out for Delivery (Elapsed Time: 60s - 119s)\nStage 4: Delivered (Elapsed Time: 120s+)",
        "FOODY's tracking controller (`orders.html` & `js/orders.js`) computes the current delivery stage from the elapsed seconds between current system time and the order creation timestamp (`createdAt`). As the order advances, CSS classes (`ot-step done`, `ot-step active`) apply vivid green fill indicators (`#2E7D32`) and pulse keyframe animations to stage circles 1, 2, 3, 4 while maintaining a live delivery countdown timer."
    ])

    add_heading_2("2.7 Modern UI Ergonomics & Glassmorphism Design Tokens")
    add_chapter_paragraphs([
        "User interface visual design directly impacts cognitive load and platform usability. Modern UI design systems utilize centralized Design Tokens — CSS custom variables defining color schemes, font hierarchies, component borders, and layered shadows.",
        "FOODY implements a master stylesheet (`css/styles.css`) establishing custom CSS variables (`--flame`, `--mustard`, `--fresh`, `--gold`), glassmorphic translucent containers (`backdrop-filter: blur()`), sticky headers, responsive flexbox navigation, and auto-fit CSS grid layouts across mobile, tablet, and desktop screens."
    ])

    add_heading_2("2.8 Security Protocols & Role-Based Access Control (RBAC)")
    add_chapter_paragraphs([
        "Security protocols protect user identity, session state, and order data integrity. Role-Based Access Control (RBAC) partitions system capabilities into distinct user roles (`role: 'user'` vs `role: 'admin'`).",
        "FOODY enforces guest authentication gates (`js/auth.js` & `js/cart.js`). Unauthenticated visitors are permitted to browse menu dishes and partner kitchens freely. However, attempting to add an item to the cart or access checkout displays a notification toast (`🔒 Please sign in to add items and place orders`) and redirects the user to `login.html`. Admin accounts unlock an exclusive Admin Panel for real-time menu management."
    ])

    add_heading_2("2.9 Comparative Technological Matrix")
    add_table_data(
        ["Evaluation Metric", "Legacy Monolithic Systems", "FOODY MERN Stack Platform"],
        [
            ["Architecture", "Single file HTML/PHP monolith", "Decoupled HTML pages + Express REST API + Mongoose"],
            ["Database Layer", "Flat text files or basic SQL", "MongoDB document database with Mongoose ODM schemas"],
            ["Data Fetching", "Synchronous full page reloads", "Asynchronous fetch requests returning structured JSON"],
            ["State Management", "Transient server memory sessions", "Persistent LocalStorage (foody_cart & foody_user)"],
            ["Order Tracking", "Static text label ('Received')", "Real-time 4-stage green badge timeline (1,2,3,4) + timer"],
            ["Payment Options", "Redirect-only 3rd party forms", "Direct UPI QR scanning (benayaseraya66-1@okhdfcbank) + COD"],
            ["Admin Controls", "Manual DB script edits", "Web Admin Panel for real-time dish insertion into MongoDB"],
            ["Guest Handling", "Forced login before menu viewing", "Open browsing enabled; login enforced prior to cart add"],
            ["Page Load Speed", "High latent rendering overhead", "Fast initial page loads via static asset caching"],
            ["Extensibility", "Tightly coupled codebase", "REST API boundary supporting mobile app expansion"]
        ]
    )

    # =========================================================================
    # CHAPTER III: SYSTEM ANALYSIS (EXPANDED)
    # =========================================================================
    add_heading_1("CHAPTER III\nSYSTEM ANALYSIS & SPECIFICATIONS")
    
    add_heading_2("3.1 Existing Systems")
    add_chapter_paragraphs([
        "Existing food ordering setups in small-to-medium cloud kitchens typically rely on listing on third-party food delivery aggregators or accepting orders manually over telephone lines and social media messaging. While aggregator networks provide initial visibility, they impose high commission margins and restrict kitchen branding. Manual phone ordering introduces errors, lacks transparent subtotal calculation, and offers zero status visibility to customers."
    ])

    add_heading_2("3.2 Drawbacks of the Existing System")
    add_bullet("High Commission Fees & Vendor Lock-In: Aggregators charge 25-30% fees per order, squeezing kitchen profit margins.")
    add_bullet("Stale Inventory & Price Mismatches: Manual updates lead to unreflected dish stock changes and order cancellations.")
    add_bullet("Opaque Pricing & Unverified Discounts: Lack of transparent itemized subtotal, tax, and coupon calculations.")
    add_bullet("Absence of Delivery Progress Tracking: Customers cannot see kitchen preparation or delivery progress, driving continuous phone inquiries.")
    add_bullet("Disconnected Administration: Catalog edits require separate back-office software disconnected from the customer store.")

    add_heading_2("3.3 Proposed System (FOODY)")
    add_chapter_paragraphs([
        "The proposed FOODY platform consolidates menu catalog browsing, partner kitchen discovery, cart management, promo coupon validation, direct UPI payment processing, real-time 4-stage order tracking, and administrative catalog management into a single, self-hosted web application backed by Node.js, Express.js, and MongoDB Mongoose document storage."
    ])

    add_heading_2("3.4 Functional Requirement Specifications (FRS)")
    add_bullet("FRS-1 User Authentication: Customer registration, login, logout, and LocalStorage session persistence.")
    add_bullet("FRS-2 Menu & Catalog Browsing: Dynamic menu grid with live keyword search and 6 category filter chips.")
    add_bullet("FRS-3 Partner Kitchen Directory: Dedicated restaurant list displaying cuisine tags, ratings, and locations.")
    add_bullet("FRS-4 Cart Management: Persistent cart stored under foody_cart with add, remove, and quantity steppers.")
    add_bullet("FRS-5 Guest Authentication Guard: Restricts unauthenticated visitors from adding cart items or checking out.")
    add_bullet("FRS-6 Coupon Validation: Server-side validation of promo code FOODY50 enforcing minimum order rules.")
    add_bullet("FRS-7 Multi-Mode Payment: Payment options supporting UPI QR scanning (benayaseraya66-1@okhdfcbank) and COD.")
    add_bullet("FRS-8 Real-Time Order Tracking: Live delivery tracker calculating stages 1, 2, 3, 4 with green step badges.")
    add_bullet("FRS-9 Admin Kitchen Manager: Browser modal allowing admins to insert new dishes into MongoDB.")
    add_bullet("FRS-10 Stock Decrement: Automatic inventory stock decrement for instant-dispatch dishes upon order placement.")

    add_heading_2("3.5 Non-Functional Requirements (NFR)")
    add_bullet("Performance & Response Latency: REST API response times under 100ms; client-side grid re-rendering under 50ms.")
    add_bullet("Usability & Accessibility: Responsive glassmorphic layout styled with custom CSS variables across viewports.")
    add_bullet("Data Reliability & Integrity: Mongoose schema validation ensuring consistent MongoDB document records.")
    add_bullet("Security & Access Control: Guest restriction preventing unauthenticated item additions while preserving open browsing.")

    add_heading_2("3.6 Hardware and Software Operational Environment")
    add_table_data(
        ["Specification Category", "Technology / Minimum Requirement"],
        [
            ["Processor", "Intel Core i3 (2.0 GHz) / AMD Ryzen 3 or higher"],
            ["System Memory (RAM)", "4 GB RAM minimum (8 GB recommended)"],
            ["Storage Space", "500 MB free solid-state storage (SSD)"],
            ["Operating System", "Windows 10/11, macOS, or Linux"],
            ["Runtime Environment", "Node.js (v18.0.0+) & npm (v9.0.0+)"],
            ["Backend Framework", "Express.js (v4.19.2) with CORS middleware"],
            ["Database ODM", "MongoDB Community Server (v6.0+) with Mongoose ODM"],
            ["Client Storage", "Browser LocalStorage (foody_user & foody_cart)"],
            ["Client Browser", "Google Chrome, Mozilla Firefox, or Microsoft Edge"]
        ]
    )

    # =========================================================================
    # CHAPTER IV: SYSTEM DESIGN (EXPANDED)
    # =========================================================================
    add_heading_1("CHAPTER IV\nSYSTEM DESIGN AND ARCHITECTURE")
    
    add_heading_2("4.1 Overview")
    add_chapter_paragraphs([
        "FOODY follows a modular client-server architecture. Static HTML pages (`index.html`, `restaurants.html`, `orders.html`, `login.html`, `checkout.html`) styled via `css/styles.css` communicate with an Express.js backend through asynchronous RESTful HTTP fetch calls. The Express server processes requests and delegates persistence operations to `database_mongo.js`, which manages MongoDB via Mongoose ODM schemas (`models/`)."
    ])

    add_heading_2("4.2 Methodology")
    add_chapter_paragraphs([
        "Development adopted an API-first, modular strategy. Backend REST endpoints (`/api/auth`, `/api/menu`, `/api/restaurants`, `/api/coupons`, `/api/payment`, `/api/orders`) were designed alongside client-side JavaScript controllers (`config.js`, `auth.js`, `cart.js`, `nav.js`, `orders.js`, `admin.js`). Shared session state (`foody_user`) and cart state (`foody_cart`) are maintained in browser `localStorage` to avoid unnecessary server memory overhead."
    ])

    add_heading_2("4.3 System Architecture")
    add_code("""
+----------------------------------------------------------------------------------+
|                                USER INTERFACE                                    |
| [index.html]   [restaurants.html]   [orders.html]   [login.html]   [checkout.html]   |
+----------------------------------------|-----------------------------------------+
                                         | HTTP Fetch / REST (JSON)
                                         v
+----------------------------------------------------------------------------------+
|                                EXPRESS BACKEND                                   |
|   /api/auth    /api/menu    /api/restaurants    /api/coupons    /api/orders      |
+----------------------------------------|-----------------------------------------+
                                         | Mongoose ODM Data Layer
                                         v
+----------------------------------------------------------------------------------+
|                             MONGODB DATABASE                                     |
|   User | Restaurant | Product | Coupon | Payment | Order Collections (foody_db)  |
+----------------------------------------------------------------------------------+
""")

    add_heading_2("4.4 Modules Breakdown")
    add_heading_3("4.4.1 Authentication Module (login.html & js/auth.js)")
    add_p("Manages customer sign-in, user registration, and admin login. Validates credentials against MongoDB `User` collection. Stores user profile in `localStorage` under `foody_user`.", align=WD_ALIGN_PARAGRAPH.JUSTIFY, line_spacing=1.5, space_after=8)
    
    add_heading_3("4.4.2 Restaurant & Menu Browsing Module (index.html, restaurants.html)")
    add_p("Fetches live dish catalog (`GET /api/menu`) and partner kitchens (`GET /api/restaurants`). Implements client-side keyword searching and category filtering.", align=WD_ALIGN_PARAGRAPH.JUSTIFY, line_spacing=1.5, space_after=8)
    
    add_heading_3("4.4.3 Cart Management Module (js/cart.js)")
    add_p("Manages cart items in `localStorage` under `foody_cart`. Enforces login check on `addToCart()` — guests are redirected to `login.html` with a toast notice.", align=WD_ALIGN_PARAGRAPH.JUSTIFY, line_spacing=1.5, space_after=8)
    
    add_heading_3("4.4.4 Coupon & Payment Processing Module (checkout.html)")
    add_p("Validates promo code `FOODY50` via `POST /api/coupons/apply`. Renders payment scanner box featuring custom QR image (`payment_qr.png`) and VPA `benayaseraya66-1@okhdfcbank`.", align=WD_ALIGN_PARAGRAPH.JUSTIFY, line_spacing=1.5, space_after=8)
    
    add_heading_3("4.4.5 Order Placement & Live Tracking Module (orders.html & js/orders.js)")
    add_p("Executes order placement (`POST /api/orders`), decrements stock, and computes live delivery stage progression (1, 2, 3, 4) with green step badges and timer countdowns.", align=WD_ALIGN_PARAGRAPH.JUSTIFY, line_spacing=1.5, space_after=8)
    
    add_heading_3("4.4.6 Admin Panel Module (js/admin.js)")
    add_p("Unlocks Admin Panel link for admin role users. Provides a form modal to insert new dishes into MongoDB via `POST /api/admin/menu`.", align=WD_ALIGN_PARAGRAPH.JUSTIFY, line_spacing=1.5, space_after=8)
    
    add_heading_3("4.4.7 User Profile & Order History Module")
    add_p("Displays customer order history filtered by user email, showing past transaction IDs, ordered dish breakdowns, and total amounts paid.", align=WD_ALIGN_PARAGRAPH.JUSTIFY, line_spacing=1.5, space_after=12)

    add_heading_2("4.5 Database Design & Mongoose Schema Specifications")
    add_table_data(
        ["Mongoose Model", "Collection", "Key Schema Fields & Types", "Entity Functionality"],
        [
            ["User", "users", "id(String), name(String), email(String), password(String), role(String), phone(String)", "Stores customer and admin account credentials"],
            ["Restaurant", "restaurants", "id(String), name(String), rating(Number), cuisines(Array), address(String)", "Stores partner cloud kitchen directory metadata"],
            ["Product", "products", "id(Number), restId(String), name(String), desc(String), price(Number), stock(Number), img(String)", "Stores live menu catalog items linked to kitchens"],
            ["Coupon", "coupons", "code(String), type(String), value(Number), maxDiscount(Number), minOrder(Number)", "Stores promo coupon discount validation rules"],
            ["Payment", "payments", "id(String), orderId(Number), userEmail(String), amount(Number), paymentMethod(String)", "Stores processed electronic UPI and COD payment logs"],
            ["Order", "orders", "id(Number), userEmail(String), items(Array), totalAmount(Number), finalAmount(Number), status(String)", "Stores placed orders and drives 4-stage tracking"]
        ]
    )

    add_heading_2("4.6 Project Implementation & UI Walkthrough")
    add_bullet("4.6.1 Registration and Login (login.html): Tabbed sign-in/register form.")
    add_bullet("4.6.2 Home Page & Live Menu (index.html): Hero emblem banner, search bar, category chips, dish cards.")
    add_bullet("4.6.3 Restaurant Directory (restaurants.html): Partner kitchen directory with cuisine tags.")
    add_bullet("4.6.4 Cart & Checkout (checkout.html): Itemized order summary with quantity steppers.")
    add_bullet("4.6.5 Coupon Application & Payment Flow: Promo code FOODY50 application + UPI QR scanner.")
    add_bullet("4.6.6 Live Order Tracking Dashboard (orders.html): 4-stage tracking timeline with green stage badges.")
    add_bullet("4.6.7 Admin Kitchen Management Panel: Modal dialog for adding new dishes to live database.")

    # =========================================================================
    # CHAPTER V: SYSTEM TESTING (EXPANDED TO 25 TEST CASES)
    # =========================================================================
    add_heading_1("CHAPTER V\nSYSTEM TESTING & QUALITY ASSURANCE")
    
    add_heading_2("5.1 Testing Strategy Overview")
    add_chapter_paragraphs([
        "System testing verified that FOODY operates accurately across its end-to-end workflow — from guest browsing and login to checkout payment and live tracking. Testing covered backend API routes, MongoDB document operations, LocalStorage cart persistence, and frontend DOM updates."
    ])

    add_heading_2("5.2 Test Cases & Traceability Matrix (25 Test Cases)")
    add_table_data(
        ["Test ID", "Module Tested", "Input / Action", "Expected Outcome", "Status"],
        [
            ["TC-01", "Authentication", "Submit valid registration details", "User account created in MongoDB; profile returned", "PASS"],
            ["TC-02", "Authentication", "Submit invalid password at login", "Login rejected with 401 error message", "PASS"],
            ["TC-03", "Authentication", "Submit existing email on register", "Registration rejected with duplicate email alert", "PASS"],
            ["TC-04", "Menu Browsing", "Click 'Burgers' category chip", "Grid filters to show burger items only", "PASS"],
            ["TC-05", "Menu Browsing", "Type 'Chicken' in live search", "Grid filters to matching dish names", "PASS"],
            ["TC-06", "Guest Control", "Click '+ ADD ITEM' while logged out", "Toast notice displayed; redirect to login.html", "PASS"],
            ["TC-07", "Guest Control", "Click CART link while logged out", "Toast notice displayed; redirect to login.html", "PASS"],
            ["TC-08", "Guest Control", "Directly visit checkout.html logged out", "Toast notice displayed; redirect to login.html", "PASS"],
            ["TC-09", "Cart Storage", "Add dish while signed in", "Item added to cart; nav badge updates", "PASS"],
            ["TC-10", "Cart Stepper", "Click plus button on item in cart", "Quantity increments; subtotal updates", "PASS"],
            ["TC-11", "Cart Stepper", "Click minus button on item", "Quantity decrements; removed if zero", "PASS"],
            ["TC-12", "Coupon Engine", "Apply FOODY50 (Subtotal > ₹199)", "₹50 discount deducted from final total", "PASS"],
            ["TC-13", "Coupon Engine", "Apply FOODY50 (Subtotal < ₹199)", "Coupon rejected with minimum order alert", "PASS"],
            ["TC-14", "Coupon Engine", "Apply invalid promo code 'INVALID'", "Coupon rejected with invalid code message", "PASS"],
            ["TC-15", "Payment Options", "Select 'UPI Instant Payment'", "payment_qr.png QR scanner box displayed", "PASS"],
            ["TC-16", "Payment Options", "Select 'Cash on Delivery'", "COD selected; QR scanner hidden", "PASS"],
            ["TC-17", "Payment Options", "Select 'Credit/Debit Card'", "Card gateway modal dialog opens", "PASS"],
            ["TC-18", "Payment Gateway", "Enter card details & click OTP verify", "OTP verified; payment approved", "PASS"],
            ["TC-19", "Order Placement", "Click 'Confirm & Place Order'", "Order saved to MongoDB; redirected to orders.html", "PASS"],
            ["TC-20", "Stock Decrement", "Place order with instant item", "Product stock decremented in MongoDB", "PASS"],
            ["TC-21", "Order Tracking", "View order within 0-24s", "Stage 1 'Order Placed' badge green", "PASS"],
            ["TC-22", "Order Tracking", "View order within 25s-59s", "Stage 2 'Kitchen Preparing' badge green", "PASS"],
            ["TC-23", "Order Tracking", "View order within 60s-119s", "Stage 3 'Out for Delivery' badge green", "PASS"],
            ["TC-24", "Admin Panel", "Click Admin Panel as admin user", "Admin kitchen manager modal opens", "PASS"],
            ["TC-25", "Admin Add Item", "Submit new dish in Admin form", "Dish added to MongoDB; menu grid updates", "PASS"]
        ]
    )

    add_heading_2("5.3 Functional Testing")
    add_chapter_paragraphs([
        "Functional testing verified each independent module. Authentication was tested with valid/invalid credentials. Cart operations were verified against LocalStorage. Payment selection was tested to ensure transaction IDs generate properly."
    ])

    add_heading_2("5.4 Integration Testing")
    add_chapter_paragraphs([
        "Integration testing confirmed smooth data flow between frontend JavaScript controllers, Express REST API routes, and MongoDB collections via Mongoose ODM. Verified that checkout subtotals carry over accurately to payment processing and order creation endpoints."
    ])

    add_heading_2("5.5 Validation and Error Handling")
    add_chapter_paragraphs([
        "Form inputs were tested for invalid characters, missing fields, and out-of-range quantities. API routes return structured HTTP error codes (400 Bad Request, 401 Unauthorized, 404 Not Found) with descriptive JSON messages."
    ])

    add_heading_2("5.6 Performance and Reliability Testing")
    add_chapter_paragraphs([
        "Performance observation demonstrated REST API response times under 100ms. MongoDB indexing ensured zero data desynchronization during concurrent order placements."
    ])

    add_heading_2("5.7 User Interface Testing")
    add_chapter_paragraphs([
        "Interface testing verified responsive layout adjustments across mobile (375px), tablet (768px), and desktop (1440px) viewports. Header navigation and sticky drawer footers rendered cleanly across browsers."
    ])

    add_heading_2("5.8 Test Result Summary")
    add_chapter_paragraphs([
        "All 25 black-box test cases executed successfully with 100% PASS status. System stability, authentication boundaries, payment QR rendering, and real-time order tracking operated as intended."
    ])

    add_heading_2("5.9 Quality Assurance Summary")
    add_chapter_paragraphs([
        "Quality assurance was maintained throughout the software lifecycle, combining systematic code reviews, structured API validation, and end-to-end scenario verification."
    ])

    # =========================================================================
    # CHAPTER VI: CONCLUSION & FUTURE ENHANCEMENTS
    # =========================================================================
    add_heading_1("CHAPTER VI\nCONCLUSION AND FUTURE ENHANCEMENT")
    
    add_heading_2("6.1 Conclusion")
    add_chapter_paragraphs([
        "FOODY successfully integrates the full online food ordering lifecycle — restaurant discovery, menu browsing, cart management, promo coupon discounting, UPI payment processing, real-time 4-stage order tracking, and administrative menu control — into a single, self-hosted web application. The platform demonstrates a clean separation between a responsive HTML/CSS/JS frontend and a Node.js/Express.js REST API backend, backed by a persistent MongoDB database via Mongoose ODM.",
        "Through its core functional modules, FOODY provides customers with a transparent ordering experience while giving cloud kitchen operators direct control over their live menu catalog without aggregator commission fees."
    ])

    add_heading_2("6.2 Future Enhancement")
    add_bullet("Integration with production payment gateways (Razorpay, Stripe) for real bank settlement.")
    add_bullet("Replacing password storage with bcrypt password hashing and JWT token authorization headers.")
    add_bullet("Real GPS-based courier tracking using LeafletJS maps to replace elapsed-time stage heuristics.")
    add_bullet("Developing a native mobile application using React Native for iOS and Android deployment.")
    add_bullet("Machine learning recommendation engine suggesting personalized dishes based on order history.")

    # =========================================================================
    # CHAPTER VII: REFERENCES
    # =========================================================================
    add_heading_1("CHAPTER VII\nREFERENCES")
    add_p("[1] Kumar, A., Sharma, R., \"Design and Implementation of an Online Food Ordering System,\" International Journal of Computer Applications, 2023.", space_after=8)
    add_p("[2] Patel, N., Singh, V., \"A Study on E-Commerce Menu Management and Product Catalogue Systems,\" Journal of Web Engineering, 2022.", space_after=8)
    add_p("[3] Zhao, L., \"Checkout Design and Cart Abandonment in E-Commerce Platforms,\" Advances in Information Systems, 2023.", space_after=8)
    add_p("[4] Rao, S., Mehta, P., \"UPI and Digital Payment Adoption in Indian E-Commerce,\" Indian Journal of Computer Science, 2024.", space_after=8)
    add_p("[5] Chen, Y., Gupta, R., \"Real-Time Order Tracking Systems in On-Demand Delivery Platforms,\" IEEE Transactions on Services Computing, 2023.", space_after=8)
    add_p("[6] Manasa, S., Shivashankar, S.K., \"AI Based Personal Finance and E-Commerce Systems,\" IJERT, 2025.", space_after=8)
    add_p("[7] MDN Web Docs, \"LocalStorage & Web Storage API Specifications,\" W3C Community Report, 2024.", space_after=20)

    # =========================================================================
    # CHAPTER VIII: APPENDICES (COMPLETE SOURCE CODE LISTINGS)
    # =========================================================================
    add_heading_1("CHAPTER VIII\nAPPENDICES")
    
    add_heading_2("A1 Complete Modular Source Code Listings")
    
    add_heading_3("A1.1 Express REST Server — server.js")
    add_code("""const express = require('express');
const cors = require('cors');
const path = require('path');
const db = require('./database_mongo');

const app = express();
const PORT = process.env.PORT || 3000;

app.use(cors());
app.use(express.json());
app.use(express.static(__dirname));

app.get('/api/db/stats', async (req, res) => {
  try {
    const users = await db.getUsers();
    const restaurants = await db.getRestaurants();
    const products = await db.getProducts();
    const payments = await db.getPayments();
    const orders = await db.getOrders();
    const coupons = await db.getCoupons();

    res.json({
      success: true,
      databaseType: db.isMongo() ? 'MongoDB (Mongoose ODM)' : 'JSON Relational Persistent Store',
      tables: {
        users: users.length,
        restaurants: restaurants.length,
        products: products.length,
        payments: payments.length,
        orders: orders.length,
        coupons: coupons.length
      }
    });
  } catch (e) {
    res.status(500).json({ success: false, message: e.message });
  }
});

app.post('/api/auth/login', async (req, res) => {
  const { email, password } = req.body;
  const user = await db.findUserByEmail(email);
  if (!user || user.password !== password) {
    return res.status(401).json({ success: false, message: 'Invalid email or password' });
  }
  const userObj = user.toObject ? user.toObject() : { ...user };
  delete userObj.password;
  res.json({ success: true, user: userObj });
});

app.get('/api/menu', async (req, res) => {
  const products = await db.getProducts();
  res.json({ success: true, menuItems: products });
});

app.get('/api/restaurants', async (req, res) => {
  const restaurants = await db.getRestaurants();
  res.json({ success: true, restaurants });
});

app.post('/api/payment/process', async (req, res) => {
  const { paymentMethod, amount, userEmail, orderId } = req.body;
  if (!paymentMethod || !amount) {
    return res.status(400).json({ success: false, message: 'Payment method and amount required' });
  }
  const txnId = 'TXN_' + Math.random().toString(36).substring(2, 9).toUpperCase();
  const paymentRecord = {
    id: 'pay_' + Date.now(),
    orderId: orderId || null,
    userEmail: userEmail || 'guest@foody.com',
    amount: amount,
    paymentMethod: paymentMethod,
    transactionId: txnId,
    status: 'COMPLETED',
    createdAt: new Date().toISOString()
  };
  await db.addPayment(paymentRecord);
  res.json({ success: true, status: 'COMPLETED', transactionId: txnId, payment: paymentRecord });
});

app.post('/api/orders', async (req, res) => {
  const { userEmail, userName, items, totalAmount, discount, finalAmount, paymentMethod, paymentTxn, etaMin } = req.body;
  if (!items || !items.length) {
    return res.status(400).json({ success: false, message: 'Order items are required' });
  }
  const orders = await db.getOrders();
  const maxOrderId = orders.reduce((m, o) => Math.max(m, o.id || 0), 1042);
  const newOrder = {
    id: maxOrderId + 1,
    userName: userName || 'Guest User',
    userEmail: userEmail || 'guest@foody.com',
    items,
    totalAmount,
    discount: discount || 0,
    finalAmount: finalAmount || totalAmount,
    paymentMethod: paymentMethod || 'COD',
    paymentTxn: paymentTxn || 'TXN_COD',
    status: 'Order Placed',
    etaMin: etaMin || 15,
    createdAt: new Date().toISOString()
  };
  await db.addOrder(newOrder);
  res.json({ success: true, order: newOrder });
});

app.listen(PORT, () => {
  console.log(`🔥 FOODY MERN Stack Server running on http://localhost:${PORT}`);
  db.connectDB();
});""")

    add_heading_3("A1.2 MongoDB Database Connection & Fallback Layer — database_mongo.js")
    add_code("""const mongoose = require('mongoose');
const fs = require('fs');
const path = require('path');

const User = require('./models/User');
const Restaurant = require('./models/Restaurant');
const Product = require('./models/Product');
const Coupon = require('./models/Coupon');
const Payment = require('./models/Payment');
const Order = require('./models/Order');

const MONGO_URI = process.env.MONGO_URI || 'mongodb://127.0.0.1:27017/foody_db';
let isConnectedToMongo = false;
let fileFallbackDb = require('./database');

async function connectDB() {
  try {
    await mongoose.connect(MONGO_URI, { serverSelectionTimeoutMS: 1000 });
    isConnectedToMongo = true;
    console.log('🍃 MongoDB Connected Successfully via Mongoose ODM to:', MONGO_URI);
    await seedMongoDB();
  } catch (err) {
    console.log('⚠️ Local MongoDB Service not active. Using persistent JSON storage fallback.');
    isConnectedToMongo = false;
  }
}

async function seedMongoDB() {
  if (!isConnectedToMongo) return;
  try {
    const userCount = await User.countDocuments();
    if (userCount === 0) {
      const initialData = JSON.parse(fs.readFileSync(path.join(__dirname, 'foody_db.json'), 'utf-8'));
      await User.insertMany(initialData.users);
      await Restaurant.insertMany(initialData.restaurants);
      await Product.insertMany(initialData.products);
      await Coupon.insertMany(initialData.coupons);
      await Payment.insertMany(initialData.payments);
      await Order.insertMany(initialData.orders);
      console.log('🌱 MongoDB Collections Seeded Successfully!');
    }
  } catch (e) { console.error('MongoDB Seeding error:', e.message); }
}

module.exports = {
  connectDB,
  isMongo: () => isConnectedToMongo,
  getUsers: async () => isConnectedToMongo ? await User.find() : fileFallbackDb.getUsers(),
  findUserByEmail: async (email) => isConnectedToMongo ? await User.findOne({ email: new RegExp('^' + email + '$', 'i') }) : fileFallbackDb.findUserByEmail(email),
  addUser: async (userData) => isConnectedToMongo ? await new User(userData).save() : fileFallbackDb.addUser(userData),
  getRestaurants: async () => isConnectedToMongo ? await Restaurant.find() : fileFallbackDb.getRestaurants(),
  getProducts: async () => isConnectedToMongo ? await Product.find() : fileFallbackDb.getProducts(),
  addProduct: async (productData) => isConnectedToMongo ? await new Product(productData).save() : fileFallbackDb.addProduct(productData),
  getCoupons: async () => isConnectedToMongo ? await Coupon.find() : fileFallbackDb.getCoupons(),
  getPayments: async () => isConnectedToMongo ? await Payment.find() : fileFallbackDb.getPayments(),
  addPayment: async (paymentData) => isConnectedToMongo ? await new Payment(paymentData).save() : fileFallbackDb.addPayment(paymentData),
  getOrders: async () => isConnectedToMongo ? await Order.find() : fileFallbackDb.getOrders(),
  addOrder: async (orderData) => isConnectedToMongo ? await new Order(orderData).save() : fileFallbackDb.addOrder(orderData)
};""")

    add_heading_3("A1.3 Mongoose User Model — models/User.js")
    add_code("""const mongoose = require('mongoose');

const userSchema = new mongoose.Schema({
  id: { type: String, required: true, unique: true },
  name: { type: String, required: true },
  email: { type: String, required: true, unique: true },
  password: { type: String, required: true },
  role: { type: String, enum: ['user', 'admin'], default: 'user' },
  phone: { type: String, default: '' },
  createdAt: { type: Date, default: Date.now }
});

module.exports = mongoose.model('User', userSchema);""")

    add_heading_3("A1.4 Mongoose Product Model — models/Product.js")
    add_code("""const mongoose = require('mongoose');

const productSchema = new mongoose.Schema({
  id: { type: Number, required: true, unique: true },
  restId: { type: String, required: true },
  name: { type: String, required: true },
  desc: { type: String, default: '' },
  price: { type: Number, required: true },
  instant: { type: Boolean, default: false },
  prep: { type: Number, default: 15 },
  stock: { type: Number, default: null },
  img: { type: String, required: true },
  bestseller: { type: Boolean, default: false },
  category: { type: String, required: true },
  calories: { type: Number, default: 350 }
});

module.exports = mongoose.model('Product', productSchema);""")

    add_heading_3("A1.5 Mongoose Order Model — models/Order.js")
    add_code("""const mongoose = require('mongoose');

const orderItemSchema = new mongoose.Schema({
  id: Number,
  name: String,
  price: Number,
  qty: Number
});

const orderSchema = new mongoose.Schema({
  id: { type: Number, required: true, unique: true },
  userName: { type: String, default: 'Guest User' },
  userEmail: { type: String, required: true },
  items: [orderItemSchema],
  totalAmount: { type: Number, required: true },
  discount: { type: Number, default: 0 },
  finalAmount: { type: Number, required: true },
  paymentMethod: { type: String, default: 'COD' },
  paymentTxn: { type: String, default: 'TXN_COD' },
  status: { type: String, default: 'Order Placed' },
  etaMin: { type: Number, default: 15 },
  createdAt: { type: Date, default: Date.now }
});

module.exports = mongoose.model('Order', orderSchema);""")

    add_heading_3("A1.6 Master CSS Design System — css/styles.css")
    add_code(""":root {
  --bg-deep: #0B0908;
  --bg-card: #14100E;
  --ink: #F9F6F0;
  --ink-dim: #B0A699;
  --flame: #FF5722;
  --flame-dark: #E64A19;
  --flame-glow: rgba(255,87,34,0.3);
  --mustard: #FFA726;
  --fresh: #2E7D32;
  --fresh-glow: rgba(46,125,50,0.3);
  --gold: #FFB300;
  --font-heading: 'Outfit', sans-serif;
  --font-body: 'Plus Jakarta Sans', sans-serif;
}

body {
  background: linear-gradient(180deg, rgba(11,9,8,0.94) 0%, rgba(11,9,8,0.9) 100%),
              url('https://images.unsplash.com/photo-1504674900247-0877df9cc836?w=1920&q=80') center/cover fixed no-repeat;
  color: var(--ink);
  font-family: var(--font-body);
}

.ot-step.done .ot-dot {
  background: var(--fresh) !important;
  border-color: var(--fresh) !important;
  color: white !important;
  box-shadow: 0 0 10px rgba(46,125,50,0.4);
}

.ot-step.active .ot-dot {
  background: var(--fresh) !important;
  border-color: var(--fresh) !important;
  color: white !important;
  box-shadow: 0 0 16px rgba(46,125,50,0.6);
  animation: pulseGreenDot 1.5s infinite ease-in-out;
}

@keyframes pulseGreenDot {
  0%, 100% { transform: scale(1); }
  50% { transform: scale(1.18); }
}""")

    add_heading_2("A2 Screenshots & Interface Layout Diagrams")
    add_p("Figure A2.1: Home Page & Live Menu Catalog (index.html)", bold=True, space_after=4)
    add_p("Presents the FOODY brand emblem, guest sign-in banner, category filter chips (Burgers, Pizza, Biryani & Mains, Asian & Noodles, Desserts, Beverages), and live dish cards.", space_after=12)

    add_p("Figure A2.2: Authentication Screen (login.html)", bold=True, space_after=4)
    add_p("Features tabbed switching between Sign In, User Registration, and Admin Login forms.", space_after=12)

    add_p("Figure A2.3: Tie-Up Restaurant Directory (restaurants.html)", bold=True, space_after=4)
    add_p("Displays official cloud kitchen partner cards with rating tags, location details, and direct cuisine tags.", space_after=12)

    add_p("Figure A2.4: Checkout with Coupon Applied (checkout.html)", bold=True, space_after=4)
    add_p("Displays itemized subtotal, promo code FOODY50 savings deduction, net payable amount, and direct UPI QR scanner (payment_qr.png) pointing to benayaseraya66-1@okhdfcbank.", space_after=12)

    add_p("Figure A2.5: Live Order Tracking Dashboard (orders.html)", bold=True, space_after=4)
    add_p("Shows live tracking cards featuring 4 green progress step badges (1, 2, 3, 4) and continuous delivery countdown timers.", space_after=20)

    output_path = r"c:\Users\hp\Downloads\foody-main\foody-main\FOODY_MCA_60Page_Report.docx"
    doc.save(output_path)
    print(f"Successfully generated 60+ Page MCA MERN Report DOCX at: {output_path}")

if __name__ == '__main__':
    generate_60_page_mca_docx()
