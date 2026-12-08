
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.enum.style import WD_STYLE_TYPE

# ----------------------------------
# PROJECT CONFIGURATION
# ----------------------------------

PROJECT_TITLE = "E-Governance Digital Service Management System"
OUTPUT_FILE = "SAP_ABAP_E_Governance_Project_Plan.docx"

doc = Document()

# Page setup
section = doc.sections[0]
section.top_margin = Inches(0.7)
section.bottom_margin = Inches(0.7)
section.left_margin = Inches(0.8)
section.right_margin = Inches(0.8)

# Default font
styles = doc.styles
styles["Normal"].font.name = "Calibri"
styles["Normal"].font.size = Pt(11)

styles["Title"].font.name = "Calibri"
styles["Title"].font.size = Pt(24)
styles["Title"].font.bold = True
styles["Title"].font.color.rgb = RGBColor(31, 78, 121)

# ----------------------------------
# HELPER FUNCTIONS
# ----------------------------------

def add_heading(text, level=1):
    doc.add_heading(text, level=level)

def add_paragraph(text):
    doc.add_paragraph(text)

def add_bullets(items):
    for item in items:
        doc.add_paragraph(item, style="List Bullet")

def add_numbered(items):
    for item in items:
        doc.add_paragraph(item, style="List Number")

def add_table(headers, rows):
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    for i, header in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = header

        shading = OxmlElement("w:shd")
        shading.set(qn("w:fill"), "1F4E79")
        cell._tc.get_or_add_tcPr().append(shading)

        for paragraph in cell.paragraphs:
            for run in paragraph.runs:
                run.font.bold = True
                run.font.color.rgb = RGBColor(255, 255, 255)

    for row in rows:
        cells = table.add_row().cells
        for i, value in enumerate(row):
            cells[i].text = str(value)

    doc.add_paragraph()

def add_page_break():
    doc.add_page_break()

# ----------------------------------
# COVER PAGE
# ----------------------------------

title = doc.add_paragraph()
title.alignment = WD_ALIGN_PARAGRAPH.CENTER

run = title.add_run(PROJECT_TITLE)
run.bold = True
run.font.size = Pt(24)
run.font.color.rgb = RGBColor(31, 78, 121)

subtitle = doc.add_paragraph()
subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
subtitle.add_run(
    "\nComprehensive Project Plan and Requirements Analysis\n"
    "Using SAP ABAP, SAP HANA, and SAP Fiori"
).font.size = Pt(15)

doc.add_paragraph("\n\n")

cover = doc.add_paragraph()
cover.alignment = WD_ALIGN_PARAGRAPH.CENTER
cover.add_run(
    "Prepared for: Academic Project / MTech CSE\n"
    "Project Domain: Electronic Governance\n"
    "Duration: 5 Weeks\n"
    "Estimated Effort: 30–35 Hours\n"
    "Document Type: Project Blueprint"
).font.size = Pt(12)

add_page_break()

# ----------------------------------
# 1. EXECUTIVE SUMMARY
# ----------------------------------

add_heading("1. Executive Summary")

add_paragraph(
    "The E-Governance Digital Service Management System is a proposed "
    "SAP ABAP-based application designed to improve the delivery of "
    "government services to citizens. The system provides an online "
    "platform for service requests, application tracking, document "
    "management, grievance registration, and administrative processing."
)

add_paragraph(
    "The solution aims to improve transparency, accessibility, "
    "efficiency, accountability, and service delivery. SAP ABAP is "
    "proposed for backend business logic, SAP HANA for data management, "
    "and SAP Fiori for a responsive user interface. The architecture "
    "will be finalized after confirming the SAP system version and "
    "available development environment."
)

# ----------------------------------
# 2. PROJECT OBJECTIVES
# ----------------------------------

add_heading("2. Project Objectives")

add_bullets([
    "Develop a centralized digital platform for citizen services.",
    "Enable citizens to submit service applications online.",
    "Provide application status tracking.",
    "Reduce manual paperwork and administrative delays.",
    "Support secure document submission and management.",
    "Enable government officers to process applications.",
    "Provide grievance registration and resolution tracking.",
    "Improve transparency through audit logs and notifications.",
    "Generate reports for service performance monitoring."
])

# ----------------------------------
# 3. PROJECT SCOPE
# ----------------------------------

add_heading("3. Project Scope")

add_heading("3.1 In-Scope Functionalities", 2)

add_bullets([
    "Citizen registration and login.",
    "Citizen profile management.",
    "Online service request submission.",
    "Document upload and verification.",
    "Application status tracking.",
    "Officer dashboard.",
    "Application approval and rejection.",
    "Grievance registration.",
    "Notifications and reminders.",
    "Administrative reports."
])

add_heading("3.2 Out-of-Scope Functionalities", 2)

add_bullets([
    "Actual government identity verification integration.",
    "Production financial transactions.",
    "Live integration with government databases.",
    "Deployment to a real government production system.",
    "Legal certification of submitted documents."
])

# ----------------------------------
# 4. STAKEHOLDER ANALYSIS
# ----------------------------------

add_heading("4. Stakeholder Analysis")

stakeholders = [
    ("Citizens", "Submit applications, upload documents, track status"),
    ("Government Officers", "Review, verify, approve or reject applications"),
    ("Department Administrators", "Manage services, users, and workflows"),
    ("System Administrators", "Manage access, configuration, and security"),
    ("Project Manager", "Manage timeline, resources, and deliverables"),
    ("ABAP Developers", "Develop backend business logic and services"),
    ("Testers", "Validate functionality, security, and performance")
]

add_table(
    ["Stakeholder", "Primary Requirement"],
    stakeholders
)

# ----------------------------------
# 5. TARGET USERS
# ----------------------------------

add_heading("5. Target User Segments")

add_bullets([
    "Citizens applying for public services.",
    "Government employees handling citizen requests.",
    "Department supervisors responsible for approvals.",
    "Administrative staff managing service information.",
    "Technical staff maintaining the system."
])

# ----------------------------------
# 6. FUNCTIONAL REQUIREMENTS
# ----------------------------------

add_heading("6. Functional Requirements")

requirements = [
    ("FR-01", "User Authentication",
     "The system shall allow authorized users to log in securely."),
    ("FR-02", "Citizen Registration",
     "The system shall support citizen account registration."),
    ("FR-03", "Service Catalogue",
     "The system shall display available government services."),
    ("FR-04", "Application Submission",
     "The system shall accept service applications."),
    ("FR-05", "Document Management",
     "The system shall allow authorized document upload and review."),
    ("FR-06", "Application Tracking",
     "Citizens shall be able to track application status."),
    ("FR-07", "Officer Processing",
     "Officers shall review and process assigned applications."),
    ("FR-08", "Approval Workflow",
     "The system shall support approval and rejection."),
    ("FR-09", "Grievance Management",
     "Citizens shall be able to register grievances."),
    ("FR-10", "Notifications",
     "The system shall generate status notifications."),
    ("FR-11", "Reporting",
     "Administrators shall generate service performance reports."),
    ("FR-12", "Audit Trail",
     "The system shall record important application activities.")
]

add_table(
    ["ID", "Requirement", "Description"],
    requirements
)

# ----------------------------------
# 7. NON-FUNCTIONAL REQUIREMENTS
# ----------------------------------

add_heading("7. Non-Functional Requirements")

nfrs = [
    ("Security", "Role-based authorization and secure authentication."),
    ("Performance", "Common requests should respond within an agreed target."),
    ("Availability", "System availability should meet department requirements."),
    ("Usability", "Simple and responsive interface."),
    ("Accessibility", "Accessible design for users with disabilities."),
    ("Scalability", "Support future expansion of services and users."),
    ("Maintainability", "Modular ABAP code and clear documentation."),
    ("Reliability", "Consistent processing and controlled error handling."),
    ("Privacy", "Collect only necessary citizen data."),
    ("Auditability", "Record significant changes and approvals.")
]

add_table(["Requirement", "Description"], nfrs)

# ----------------------------------
# 8. SAP ABAP TECHNOLOGY STACK
# ----------------------------------

add_heading("8. Proposed SAP Technology Stack")

stack = [
    ("Frontend", "SAP Fiori / SAPUI5"),
    ("Backend", "SAP ABAP"),
    ("Data Model", "ABAP Dictionary and CDS Views"),
    ("Service Layer", "OData / RAP where supported"),
    ("Database", "SAP HANA"),
    ("Workflow", "SAP workflow capabilities, subject to system availability"),
    ("Authorization", "SAP role-based authorization"),
    ("Development Tools", "ABAP Development Tools (ADT)"),
    ("Testing", "ABAP Unit and manual functional testing")
]

add_table(["Component", "Technology"], stack)

add_paragraph(
    "Note: RAP is a suitable modern development approach for supported "
    "SAP systems. For older SAP NetWeaver systems, classical ABAP, "
    "SAP Gateway, and compatible UI technologies may be required."
)

# ----------------------------------
# 9. SYSTEM ARCHITECTURE
# ----------------------------------

add_heading("9. Proposed System Architecture")

architecture = """
+----------------------------------------------+
|              CITIZEN / OFFICER               |
|          Desktop / Mobile Browser            |
+----------------------+-----------------------+
                       |
                       v
+----------------------------------------------+
|              SAP FIORI / SAPUI5              |
|        User Interface and Dashboards         |
+----------------------+-----------------------+
                       |
                       v
+----------------------------------------------+
|          ODATA / RAP SERVICE LAYER           |
|       Service Definition and Binding         |
+----------------------+-----------------------+
                       |
                       v
+----------------------------------------------+
|                 SAP ABAP                     |
| Business Logic | Validation | Workflow       |
| Authorization  | Notifications | Audit       |
+----------------------+-----------------------+
                       |
                       v
+----------------------------------------------+
|                 SAP HANA                     |
| Applications | Users | Documents Metadata    |
| Services | Grievances | Audit Records        |
+----------------------------------------------+
"""

doc.add_paragraph(architecture)

add_paragraph(
    "Architecture explanation: The user interacts with SAP Fiori. "
    "The UI communicates with backend services through OData. "
    "ABAP performs validation, authorization, workflow processing, "
    "and business operations. SAP HANA stores structured data."
)

# ----------------------------------
# 10. DATA FLOW
# ----------------------------------

add_heading("10. Data Flow Diagram")

data_flow = """
Citizen
   |
   v
Login / Authentication
   |
   v
Select Government Service
   |
   v
Fill Application Form
   |
   v
Upload Required Documents
   |
   v
ABAP Validation
   |
   v
Store Application in SAP HANA
   |
   v
Officer Review
   |
   +----------------------+
   |                      |
   v                      v
Approve                 Reject
   |                      |
   v                      v
Update Status        Record Reason
   |                      |
   +----------+-----------+
              |
              v
       Citizen Notification
              |
              v
       Application Tracking
"""

doc.add_paragraph(data_flow)

# ----------------------------------
# 11. DATABASE DESIGN
# ----------------------------------

add_heading("11. Proposed Data Model")

entities = [
    ("Citizen", "Citizen_ID, Name, Email, Phone"),
    ("Service", "Service_ID, Service_Name, Department"),
    ("Application", "Application_ID, Citizen_ID, Service_ID, Status"),
    ("Document", "Document_ID, Application_ID, File_Metadata"),
    ("Officer", "Officer_ID, Name, Department, Role"),
    ("Grievance", "Grievance_ID, Citizen_ID, Description, Status"),
    ("Audit_Log", "Log_ID, User_ID, Action, Timestamp")
]

add_table(["Entity", "Proposed Attributes"], entities)

add_paragraph(
    "The listed entities represent logical data structures. "
    "Actual SAP Dictionary table names and field definitions must "
    "follow the selected SAP system's naming standards and design."
)

# ----------------------------------
# 12. WORKFLOW
# ----------------------------------

add_heading("12. Application Processing Workflow")

workflow = [
    "Citizen logs into the portal.",
    "Citizen selects a required government service.",
    "Citizen completes the application form.",
    "Citizen submits supporting documents.",
    "System validates mandatory fields.",
    "Application receives a unique reference number.",
    "Application is assigned to an authorized officer.",
    "Officer reviews the submitted information.",
    "Officer approves or rejects the application.",
    "System updates the application status.",
    "Citizen receives a notification.",
    "Citizen views the final status."
]

add_numbered(workflow)

# ----------------------------------
# 13. PROJECT TIMELINE
# ----------------------------------

add_heading("13. Project Timeline (30–35 Hours)")

timeline = [
    ("Week 1", "Research and problem definition", "6 hours"),
    ("Week 1", "Stakeholder identification", "3 hours"),
    ("Week 2", "Requirements analysis", "6 hours"),
    ("Week 2", "Architecture and data flow design", "4 hours"),
    ("Week 3", "SAP ABAP technical design", "4 hours"),
    ("Week 4", "Prototype and workflow planning", "4 hours"),
    ("Week 5", "Testing strategy and risk analysis", "3 hours"),
    ("Week 5", "Documentation and final review", "4 hours")
]

add_table(["Week", "Activity", "Estimated Effort"], timeline)

# ----------------------------------
# 14. IMPLEMENTATION PLAN
# ----------------------------------

add_heading("14. Implementation Plan")

phases = [
    ("Phase 1: Planning",
     "Define the problem, scope, objectives, and stakeholders."),
    ("Phase 2: Requirements",
     "Collect and document functional and non-functional requirements."),
    ("Phase 3: Design",
     "Design architecture, logical data model, workflows, and UI wireframes."),
    ("Phase 4: Development",
     "Develop ABAP business logic, data structures, and service interfaces."),
    ("Phase 5: UI Development",
     "Create citizen and officer dashboards using supported Fiori tools."),
    ("Phase 6: Testing",
     "Perform unit, integration, security, and user acceptance testing."),
    ("Phase 7: Deployment Planning",
     "Prepare transport, configuration, documentation, and support plan.")
]

add_table(["Phase", "Activities"], phases)

# ----------------------------------
# 15. CONSTRAINTS AND SOLUTIONS
# ----------------------------------

add_heading("15. Technical Constraints and Proposed Solutions")

constraints = [
    ("SAP system access",
     "A licensed or authorized development environment may be unavailable.",
     "Use an approved SAP learning or sandbox environment."),
    ("SAP version compatibility",
     "RAP and Fiori capabilities depend on system release.",
     "Confirm the release and select compatible development tools."),
    ("Security and privacy",
     "Citizen data is sensitive.",
     "Use least-privilege access, secure authentication, and data minimization."),
    ("Integration complexity",
     "External government systems may not expose APIs.",
     "Use documented and authorized interfaces only."),
    ("Performance",
     "Large application volumes may affect response time.",
     "Optimize CDS queries, indexing, and application logic."),
    ("Accessibility",
     "Some users may face digital accessibility barriers.",
     "Use accessible UI design and assisted service channels."),
    ("Document storage",
     "Files may require secure storage and retention controls.",
     "Use approved document management services."),
    ("Budget",
     "SAP licensing and infrastructure may be costly.",
     "Build an academic prototype using available authorized resources.")
]

add_table(
    ["Constraint", "Impact", "Proposed Solution"],
    constraints
)

# ----------------------------------
# 16. RISK ANALYSIS
# ----------------------------------

add_heading("16. Risk Analysis")

risks = [
    ("Insufficient SAP access", "High", "Confirm environment early."),
    ("Requirement changes", "Medium", "Maintain requirement traceability."),
    ("Security vulnerabilities", "High", "Conduct security testing."),
    ("Integration delays", "High", "Use mock interfaces for prototype."),
    ("Data quality problems", "Medium", "Apply validation rules."),
    ("Schedule delays", "Medium", "Review milestones weekly.")
]

add_table(["Risk", "Priority", "Mitigation"], risks)

# ----------------------------------
# 17. TESTING PLAN
# ----------------------------------

add_heading("17. Testing Plan")

testing = [
    ("Unit Testing", "Test individual ABAP methods and validations."),
    ("Integration Testing", "Test interaction between UI, services, and database."),
    ("Functional Testing", "Verify application submission and processing."),
    ("Authorization Testing", "Ensure users can access only permitted functions."),
    ("Performance Testing", "Measure response time under expected load."),
    ("User Acceptance Testing", "Collect feedback from representative users."),
    ("Regression Testing", "Verify existing functions after changes.")
]

add_table(["Test Type", "Purpose"], testing)

# ----------------------------------
# 18. EXPECTED OUTCOMES
# ----------------------------------

add_heading("18. Expected Outcomes")

add_bullets([
    "Centralized citizen service management.",
    "Improved transparency in application processing.",
    "Reduced paperwork.",
    "Clear application status visibility.",
    "Structured officer workflows.",
    "Improved administrative reporting.",
    "A reusable blueprint for future SAP ABAP development."
])

# ----------------------------------
# 19. FUTURE ENHANCEMENTS
# ----------------------------------

add_heading("19. Future Enhancements")

add_bullets([
    "Integration with authorized digital identity services.",
    "Integration with approved payment gateways.",
    "Multilingual citizen interface.",
    "Mobile-friendly service portal.",
    "SMS and email notifications.",
    "Analytics dashboards.",
    "AI-assisted classification of citizen grievances, "
    "subject to privacy and governance review."
])

# ----------------------------------
# 20. REFERENCES
# ----------------------------------

add_heading("20. References")

references = [
    "SAP Help Portal - ABAP RESTful Application Programming Model (RAP)",
    "https://help.sap.com/docs/ABAP_PLATFORM_NEW/",
    "SAP Developers - RAP Tutorials",
    "https://developers.sap.com/",
    "SAP Learning - Building Transactional Apps with RAP",
    "https://learning.sap.com/",
    "SAP Public Sector Case Study - RAK Digital",
    "https://www.sap.com/",
    "National e-Governance Service Delivery Assessment (NeSDA)",
    "https://www.darpg.gov.in/",
    "Digital India Programme",
    "https://www.digitalindia.gov.in/"
]

add_bullets(references)

add_paragraph(
    "References should be reviewed during project execution. "
    "Public case studies provide examples of digital service delivery; "
    "they do not imply that the proposed prototype is an official "
    "government system or an existing SAP implementation."
)

# ----------------------------------
# DOCUMENT FOOTER
# ----------------------------------

for section in doc.sections:
    footer = section.footer
    paragraph = footer.paragraphs[0]
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.add_run(
        "SAP ABAP E-Governance Digital Service Management System"
    ).font.size = Pt(9)

# ----------------------------------
# SAVE DOCUMENT
# ----------------------------------

doc.save(OUTPUT_FILE)

print("Project document generated successfully!")
print("File:", OUTPUT_FILE)
