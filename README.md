from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT

doc = Document()

# Title
title = doc.add_heading('AquaShield: Smart Community Health Monitoring System', 0)
title.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

doc.add_paragraph('Team Contributions & Viva Voce Preparation Guide', style='Subtitle')

# Introduction
doc.add_heading('Project Overview', level=1)
doc.add_paragraph(
    "AquaShield is a comprehensive Smart Community Health Monitoring and Early Warning System designed for rural "
    "Northeast India. It monitors water-borne diseases, tracks water quality, manages community reports, and "
    "facilitates interventions. The system includes role-based access for Admins, Analysts, Field Officers, and the Public."
)

# Team Member 1
doc.add_heading('Member 1: System Architect & Backend Lead', level=1)
doc.add_paragraph(
    "Key Responsibilities:", style='Heading 3'
)
doc.add_paragraph(
    "• Architecture & Setup: Configured the Flask REST API environment, routing, and CORS policies.\n"
    "• Authentication & Security: Implemented the Role-Based Access Control (RBAC) wrapper (@requires_role) to restrict access to Admin, Analyst, Officer, and Public views.\n"
    "• Core Data Structures: Designed the in-memory databases (alerts_store, reports_store, interventions_store, users_store) to act as a robust state manager.\n"
    "• API Development: Built the core API endpoints that serve data to the various dashboards (e.g., /api/summary, /api/districts)."
)
doc.add_paragraph(
    "Viva Talking Points:", style='Heading 3'
)
doc.add_paragraph(
    "If asked about backend security, explain how the custom decorator intercepts requests, checks session roles, and prevents unauthorized data access. "
    "If asked about scalability, explain how the current in-memory structures can be seamlessly swapped out for a SQL/NoSQL database like PostgreSQL or MongoDB."
)

# Team Member 2
doc.add_heading('Member 2: Frontend Developer (Dashboards & UX)', level=1)
doc.add_paragraph(
    "Key Responsibilities:", style='Heading 3'
)
doc.add_paragraph(
    "• Dashboard UI/UX: Developed the HTML/CSS/JS for the Admin, Analyst, and Field Officer dashboards.\n"
    "• Data Visualization: Integrated frontend chart libraries (like Chart.js) to consume backend APIs and display real-time analytics (e.g., district risk scores, case trends).\n"
    "• Dynamic Content Rendering: Implemented asynchronous JavaScript (Fetch API) to dynamically load alerts, resources, and intervention logs without page reloads.\n"
    "• Responsive Design: Ensured the system is usable on mobile devices, which is critical for field officers operating in rural areas."
)
doc.add_paragraph(
    "Viva Talking Points:", style='Heading 3'
)
doc.add_paragraph(
    "Be prepared to explain how the asynchronous Fetch API works to decouple the frontend from the backend. "
    "Discuss how you ensure UI consistency across different user roles while hiding unauthorized components."
)

# Team Member 3
doc.add_heading('Member 3: System Logic & IoT Data Simulation', level=1)
doc.add_paragraph(
    "Key Responsibilities:", style='Heading 3'
)
doc.add_paragraph(
    "• Sensor Data Simulation: Wrote the complex stochastic algorithms (generate_sensor_reading) to simulate real-world IoT sensor data (pH, turbidity, TDS, coliform, nitrate, DO).\n"
    "• WHO Threshold Integration: Mapped the generated data against World Health Organization (WHO) safety thresholds to determine water safety.\n"
    "• Risk Scoring Algorithm: Developed the risk_score mathematical model that weighs different contaminants to calculate an aggregate out-of-100 risk score.\n"
    "• Automated Alerts & Escalation: Built the threshold scanner and the background Python thread (escalation_worker) that auto-escalates unresolved critical alerts up the chain of command."
)
doc.add_paragraph(
    "Viva Talking Points:", style='Heading 3'
)
doc.add_paragraph(
    "Explain the 'risk_score' logic and why certain parameters (like coliform) carry heavier penalty weights than others. "
    "Discuss how the multithreading works in Python (the background daemon thread) to process escalations without blocking the main web server."
)

# Team Member 4
doc.add_heading('Member 4: Data Analytics & ML Predictor Integration', level=1)
doc.add_paragraph(
    "Key Responsibilities:", style='Heading 3'
)
doc.add_paragraph(
    "• ML-Lite Predictor: Implemented a logistic-style mathematical model (predict_outbreak_probability) to estimate outbreak probabilities based on risk scores, rainfall, population density, and previous cases.\n"
    "• Synthetic Disease Case Generation: Created the logic to generate realistic historical disease data (Cholera, Typhoid, etc.) for trend analysis.\n"
    "• Analytics APIs: Developed the /api/disease-trends and /api/compare endpoints to allow the Analyst dashboard to compare historical data across different districts.\n"
    "• Health Recommendations: Wrote the rule-based recommendation engine (get_recommendations) that advises actions based on specific contaminant levels."
)
doc.add_paragraph(
    "Viva Talking Points:", style='Heading 3'
)
doc.add_paragraph(
    "Explain the logistic function used in your predictor. While it's lightweight (to avoid heavy ML libraries like sklearn), it mimics how actual logistic regression calculates probabilities. "
    "Discuss the challenges of correlating water quality with delayed disease outbreaks."
)

# Team Member 5
doc.add_heading('Member 5: Public Engagement & Response Management', level=1)
doc.add_paragraph(
    "Key Responsibilities:", style='Heading 3'
)
doc.add_paragraph(
    "• Public Safety Board: Built the public-facing (/public/safety) portal, ensuring it is zero-JS for high compatibility and speed in low-bandwidth areas.\n"
    "• Citizen Reporting Module: Handled the backend logic (/api/report) for receiving community reports, including multipart/form-data for photo evidence uploads.\n"
    "• Intervention Management: Developed the API routes (/api/interventions) to track actions taken by health officers (e.g., chlorination, boil notices, medical camps).\n"
    "• Resource Inventory Tracking: Created the resources API to monitor medical kits and water purification tablets, calculating usage ratios and low-stock warnings."
)
doc.add_paragraph(
    "Viva Talking Points:", style='Heading 3'
)
doc.add_paragraph(
    "Highlight the importance of the citizen feedback loop. Explain how file uploads are handled securely (using secure_filename) and stored in the static directory. "
    "Discuss why the public safety board was intentionally designed without heavy JavaScript (accessibility)."
)

doc.save('Team_Contributions_AquaShield.docx')
