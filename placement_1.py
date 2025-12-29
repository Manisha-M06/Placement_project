import smtplib
from email.mime.text import MIMEText
from openpyxl import load_workbook
import os
import subprocess  # To open files
from openpyxl import load_workbook, Workbook
import os

# Paths for student and company Excel files
student_file_path = "C:/Users/LOQ/OneDrive/Desktop/Placement_Management/student_details.xlsx"
company_file_path = "C:/Users/LOQ/OneDrive/Desktop/Placement_Management/company_details.xlsx"
resume_directory = "C:/Users/LOQ/OneDrive/Desktop/Placement_Management/resumes" # Directory to save resumes

# Ensure the resume directory exists
os.makedirs(resume_directory, exist_ok=True)

# Load the Excel workbook and sheet
'''def load_excel_file(filename, sheet_name):
    wb = load_workbook(filename)
    ws = wb[sheet_name]
    return wb, ws
'''

def load_excel_file(file_path, sheet_name):
    if os.path.exists(file_path):
        wb = load_workbook(file_path)
        if sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
        else:
            ws = wb.create_sheet(title=sheet_name)
            wb.save(file_path)
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = sheet_name
        wb.save(file_path)

    return wb, ws

# Function to send email to eligible students
def send_email(to_email, job_title, company_name):
    sender_email = "manishabharath8152@gmail.com"  # Replace with your email
    sender_password = "fxwy rymb rowi jqqq"  # Replace with your password
    subject = f"Job Opportunity: {job_title} at {company_name}"
    body = (f"Dear Student,\n\nYou are eligible to apply for the job: {job_title} at {company_name}.\n\nBest regards,\nPlacement Office")

    msg = MIMEText(body)
    msg['Subject'] = subject
    msg['From'] = sender_email
    msg['To'] = to_email

    try:
        with smtplib.SMTP_SSL("smtp.gmail.com", 465) as server:
            server.login(sender_email, sender_password)
            server.sendmail(sender_email, to_email, msg.as_string())
        print(f"Email sent to {to_email} regarding the job: {job_title}.")
    except Exception as e:
        print(f"Failed to send email to {to_email}. Error: {e}")

# Student Functions
def insert_student_details():
    sheet_name = 'Students'
    name = input("Enter student name: ")
    roll_no = input("Enter roll number: ")
    branch = input("Enter branch: ")
    cgpa = float(input("Enter CGPA: "))
    email = input("Enter email: ")
    domain = input("Enter domain: ")
    arrears=input("Enter arrears criteria (No Standing arrears,No history of arrears,Minimum 2 arrears,More than 2 rrears:")
    

    # Load the Excel file and sheet
    wb, ws = load_excel_file(student_file_path, sheet_name)

    # Append new student details
    new_student = [name, roll_no, branch, cgpa, email, domain,arrears]
    ws.append(new_student)
    wb.save(student_file_path)

    print(f"Student {name} with roll number {roll_no} added successfully.")

def update_student_details():
    sheet_name = 'Students'
    roll_no = input("Enter roll number of the student to update: ")

    # Load the workbook and worksheet
    wb, ws = load_excel_file(student_file_path, sheet_name)
    updated = False

    # Iterate over rows and update student details
    for row in ws.iter_rows(min_row=2):
        if row[1].value == roll_no:
            print(f"Updating details for roll number {roll_no}...")
            row[0].value = input("Enter new student name: ")
            row[2].value = input("Enter new branch: ")
            row[3].value = float(input("Enter new CGPA: "))
            row[4].value = input("Enter new email: ")
            row[5].value = input("Enter new domain: ")
            row[6].value=input("Enter new arrears criteria:")
            updated = True
            break

    if updated:
        wb.save(student_file_path)
        print(f"Student with roll number {roll_no} updated.")
    else:
        print(f"No student found with roll number {roll_no}.")

def delete_student_details():
    sheet_name = 'Students'
    roll_no = input("Enter roll number of the student to delete: ")

    # Load the workbook and worksheet
    wb, ws = load_excel_file(student_file_path, sheet_name)
    row_to_delete = None

    # Find and delete the row
    for row in ws.iter_rows(min_row=2):
        if row[1].value == roll_no:
            row_to_delete = row[0].row
            break

    if row_to_delete:
        ws.delete_rows(row_to_delete)
        wb.save(student_file_path)
        print(f"Student with roll number {roll_no} deleted.")
    else:
        print(f"No student found with roll number {roll_no}.")

def upload_resume():
    roll_no = input("Enter your roll number: ")
    resume_file = input("Enter the full path of your resume file: ")

    # Check if the file exists
    if os.path.isfile(resume_file):
        # Move the resume to the resume directory
        destination = os.path.join(resume_directory, f"{roll_no}_resume.pdf")  # Change extension as necessary
        os.rename(resume_file, destination)
        print(f"Resume uploaded successfully: {destination}")
    else:
        print("File not found. Please check the path and try again.")

def display_uploaded_resumes():
    print("\n==== Uploaded Resumes ====")
    # List all files in the resume directory
    for filename in os.listdir(resume_directory):
        print(filename)

def view_resume():
    roll_no = input("Enter the roll number of the resume to view (without file extension): ")
    resume_file = os.path.join(resume_directory, f"{roll_no}_resume.pdf")  # Adjust file extension as needed

    # Check if the file exists
    if os.path.isfile(resume_file):
        print(f"Opening resume: {resume_file}")
        if os.name == 'nt':
            os.startfile(resume_file)  # For Windows
        else:
            subprocess.call(['open', resume_file])  # For macOS
    else:
        print("Resume not found.")

# Company Functions
def register_company():
    sheet_name = 'Companies'
    company_name = input("Enter company name: ")
    job_title = input("Enter job title: ")
    cgpa_criteria = float(input("Enter CGPA criteria for the job: "))
    required_domain = input("Enter required domain for the job: ")  # New domain field
    salary_package = float(input("Enter salary package for the job: "))
    arrears_criteria=input("Enter arrears criteria (No standing arrears,No history of arrears,Minimum 2 arrears,More than 2 arrears):")
    
    # Load the Excel file and sheet
    wb, ws = load_excel_file(company_file_path, sheet_name)

    # Append new company details
    new_company = [job_title, company_name, cgpa_criteria, required_domain, salary_package]
    ws.append(new_company)
    wb.save(company_file_path)

    print(f"\nNew company registered: {company_name} for the job '{job_title}'.")

def update_company_details():
    sheet_name = 'Companies'
    company_name = input("Enter company name to update: ")

    # Load the workbook and worksheet
    wb, ws = load_excel_file(company_file_path, sheet_name)
    updated = False

    # Iterate over rows and update company details
    for row in ws.iter_rows(min_row=2):
        if row[1].value == company_name:
            print(f"Updating details for company: {company_name}...")
            row[0].value = input("Enter new job title: ")
            row[2].value = float(input("Enter new CGPA criteria: "))
            row[3].value = input("Enter new required domain: ")
            row[4].value = float(input("Enter new salary package: "))
            updated = True
            break

    if updated:
        wb.save(company_file_path)
        print(f"Company '{company_name}' updated.")
    else:
        print(f"No company found with the name '{company_name}'.")

def delete_company_details():
    sheet_name = 'Companies'
    company_name = input("Enter company name to delete: ")

    # Load the workbook and worksheet
    wb, ws = load_excel_file(company_file_path, sheet_name)
    row_to_delete = None

    # Find and delete the row
    for row in ws.iter_rows(min_row=2):
        if row[1].value == company_name:
            row_to_delete = row[0].row
            break

    if row_to_delete:
        ws.delete_rows(row_to_delete)
        wb.save(company_file_path)
        print(f"Company '{company_name}' deleted.")
    else:
        print(f"No company found with the name '{company_name}'.")

def count_total_companies():
    sheet_name = 'Companies'
    
    # Load the workbook and worksheet
    wb, ws = load_excel_file(company_file_path, sheet_name)
    
    total_companies = ws.max_row - 1  # Subtract 1 to exclude header row
    print(f"Total registered companies: {total_companies}")
    return total_companies

# Function to check eligibility and display requirements and eligible students
def check_eligibility_and_display():
    sheet_name_companies = 'Companies'
    sheet_name_students = 'Students'
    
    # Load the Excel files
    wb_companies, ws_companies = load_excel_file(company_file_path, sheet_name_companies)
    wb_students, ws_students = load_excel_file(student_file_path, sheet_name_students)
    
    # Get user input for job title and company name
    job_title = input("Enter the job title: ")
    company_name = input("Enter the company name: ")
    
    # Find the company details in the Companies sheet
    company_found = False
    for row in ws_companies.iter_rows(min_row=2):
        if (str(row[0].value).strip().lower() == job_title.strip().lower()
        and str(row[1].value).strip().lower() == company_name.strip().lower()):
            cgpa_criteria = row[2].value
            required_domain = row[3].value
            company_found = True
            break

    
    if not company_found:
        print(f"No company found with the name '{company_name}' and job title '{job_title}'.")
        return
    
    print(f"\n=== Company Requirements for '{job_title}' at '{company_name}' ===")
    print(f"CGPA Requirement: {cgpa_criteria}")
    print(f"Domain Requirement: {required_domain}")
    
    # Iterate over the students and check eligibility
    eligible_students = []
    for student_row in ws_students.iter_rows(min_row=2):
        student_cgpa = student_row[3].value
        student_domain = student_row[5].value

        # Check if student meets CGPA and domain criteria
        if student_cgpa >= cgpa_criteria and student_domain == required_domain:
            eligible_students.append({
                'name': student_row[0].value,
                'email': student_row[4].value
            })
    
    # Display the number of eligible students
    print(f"Total eligible students: {len(eligible_students)}")
    if eligible_students:
        print("\nEligible Students:")
        for student in eligible_students:
            print(f"Name: {student['name']}, Email: {student['email']}")
            # Send email to eligible students
            send_email(student['email'], job_title, company_name)
    else:
        print("No students found eligible for this job.")

# Function to count total eligible students for all registered companies
def count_eligible_students():
    sheet_name_companies = 'Companies'
    sheet_name_students = 'Students'

    # Load the Excel files
    wb_companies, ws_companies = load_excel_file(company_file_path, sheet_name_companies)
    wb_students, ws_students = load_excel_file(student_file_path, sheet_name_students)

    total_eligible_students = 0

    for company_row in ws_companies.iter_rows(min_row=2):
        job_title = company_row[0].value
        company_name = company_row[1].value
        cgpa_criteria = company_row[2].value
        required_domain = company_row[3].value

        # Check each student for eligibility
        for student_row in ws_students.iter_rows(min_row=2):
            student_cgpa = student_row[3].value
            student_domain = student_row[5].value

            if student_cgpa >= cgpa_criteria and student_domain == required_domain:
                total_eligible_students += 1

    print(f"Total eligible students across all companies: {total_eligible_students}")

# Menu Functions
def student_menu():
    while True:
        print("\n==== Student Menu ====")
        print("1. Insert Student Details")
        print("2. Update Student Details")
        print("3. Delete Student Details")
        print("4. Upload Resume")
        print("5. Display Uploaded Resumes")
        print("6. View Resume")
        print("0. Back to Main Menu")

        choice = input("Enter your choice: ")

        if choice == '1':
            insert_student_details()
        elif choice == '2':
            update_student_details()
        elif choice == '3':
            delete_student_details()
        elif choice == '4':
            upload_resume()
        elif choice == '5':
            display_uploaded_resumes()
        elif choice == '6':
            view_resume()
        elif choice == '0':
            break
        else:
            print("Invalid choice. Please try again.")

def company_menu():
    while True:
        print("\n==== Company Menu ====")
        print("1. Register Company")
        print("2. Update Company Details")
        print("3. Delete Company Details")
        print("4. Check Eligibility and Display Results")
        print("5. Count Total Registered Companies")
        print("6. Count Total Eligible Students")
        print("0. Back to Main Menu")

        choice = input("Enter your choice: ")

        if choice == '1':
            register_company()
        elif choice == '2':
            update_company_details()
        elif choice == '3':
            delete_company_details()
        elif choice == '4':
            check_eligibility_and_display()
        elif choice == '5':
            count_total_companies()
        elif choice == '6':
            count_eligible_students()
        elif choice == '0':
            break
        else:
            print("Invalid choice. Please try again.")

def main_menu():
    while True:
        print("\n==== Main Menu ====")
        print("1. Student Menu")
        print("2. Company Menu")
        print("0. Exit")

        choice = input("Enter your choice: ")

        if choice == '1':
            student_menu()
        elif choice == '2':
            company_menu()
        elif choice == '0':
            print("Exiting program...")
            break
        else:
            print("Invalid choice. Please try again.")

# Run the main menu
main_menu()