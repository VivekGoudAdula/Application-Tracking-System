import gradio as gr
import psycopg2
from psycopg2 import sql, extras
import os
from datetime import datetime
import PyPDF2
import docx
import json
from typing import List, Optional, Tuple, Dict, Any
import re
from collections import Counter

# Database connection parameters
DB_NAME = "employee_db"
DB_USER = "postgres"  # replace with your username
DB_PASSWORD = ""  # replace with your password
DB_HOST = "localhost"
DB_PORT = "5432"

# Initialize database tables
def init_db():
    try:
        conn = get_db_connection()
        cur = conn.cursor()
        
        # Create job_descriptions table if not exists
        cur.execute("""
        CREATE TABLE IF NOT EXISTS job_descriptions (
            id SERIAL PRIMARY KEY,
            job_title VARCHAR(200) NOT NULL,
            job_description TEXT NOT NULL,
            skills TEXT[] NOT NULL,
            min_salary NUMERIC(10,2),
            max_salary NUMERIC(10,2),
            location VARCHAR(100) NOT NULL,
            created_by VARCHAR(100) NOT NULL,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );
        
        -- Add extracted_skills column to employees table if not exists
        DO $$
        BEGIN
            IF NOT EXISTS (SELECT 1 FROM information_schema.columns 
                          WHERE table_name='employees' AND column_name='extracted_skills') THEN
                ALTER TABLE employees ADD COLUMN extracted_skills TEXT[];
            END IF;
        END $$;
        """)
        conn.commit()
        print("Database tables initialized successfully")
    except Exception as e:
        print(f"Error initializing database: {str(e)}")
        raise
    finally:
        if 'conn' in locals():
            cur.close()
            conn.close()

def get_db_connection():
    return psycopg2.connect(
        dbname=DB_NAME,
        user=DB_USER,
        password=DB_PASSWORD,
        host=DB_HOST,
        port=DB_PORT
    )

def insert_employee(name, designation, experience, location, resume=None, resume_mime_type=None):
    conn = None
    try:
        conn = get_db_connection()
        cur = conn.cursor()
        
        # Prepare the SQL query
        query = """
        INSERT INTO employees (name, designation, experience, location, resume, resume_mime_type, created_at, updated_at)
        VALUES (%s, %s, %s, %s, %s, %s, %s, %s)
        RETURNING id;
        """
        
        # Get current timestamp
        now = datetime.now()
        
        # Execute the query
        cur.execute(query, (
            name,
            designation,
            experience,
            location,
            resume,
            resume_mime_type,
            now,
            now
        ))
        
        # Get the ID of the inserted record
        employee_id = cur.fetchone()[0]
        
        # Commit the transaction
        conn.commit()
        
        return f"Employee record created successfully with ID: {employee_id}"
        
    except Exception as e:
        if conn:
            conn.rollback()
        return f"An error occurred: {str(e)}"
    finally:
        if conn:
            cur.close()
            conn.close()

def extract_resume_text(file_path, file_extension):
    try:
        if file_extension.lower() == '.pdf':
            # Read PDF file
            with open(file_path, 'rb') as f:
                pdf_reader = PyPDF2.PdfReader(f)
                text = ""
                for page in pdf_reader.pages:
                    text += page.extract_text() + "\n\n"
                return text if text.strip() else "No text could be extracted from the PDF."
        
        elif file_extension.lower() in ['.doc', '.docx']:
            # Read DOC/DOCX file
            doc = docx.Document(file_path)
            text = ""
            for para in doc.paragraphs:
                if para.text.strip():
                    text += para.text + "\n\n"
            return text if text.strip() else "No text could be extracted from the document."
        
        else:
            return "Unsupported file type. Only PDF and DOC/DOCX are supported."
            
    except Exception as e:
        return f"Error processing file: {str(e)}"

def save_employee(name, designation, experience, location, resume):
    print("[DEBUG] Starting employee registration...")
    conn = None
    cur = None
    extracted_text = ""
    
    try:
        # First extract text from resume if provided
        if resume and os.path.exists(resume):
            try:
                print("[DEBUG] Extracting text from resume...")
                file_extension = os.path.splitext(resume)[1].lower()
                extracted_text = extract_resume_text(resume, file_extension)
                print(f"[DEBUG] Extracted {len(extracted_text)} characters from resume")
                
                # Extract details from resume text
                if extracted_text:
                    details = extract_employee_details(extracted_text)
                    print(f"[DEBUG] Extracted details: {details}")
                    
                    # Use extracted details if form fields are empty
                    if not name and details.get('name'):
                        name = details['name']
                    if not designation and details.get('designation'):
                        designation = details['designation']
                    if not experience and details.get('experience', 0) > 0:
                        experience = details['experience']
                    if not location and details.get('location'):
                        location = details['location']
            except Exception as e:
                print(f"[ERROR] Error processing resume: {str(e)}")
        
        # Set default values if still empty
        name = name or 'Not Specified'
        designation = designation or 'Not Specified'
        experience = int(experience) if experience else 0
        location = location or 'Not Specified'
        
        print("[DEBUG] Inserting employee into database...")
        conn = get_db_connection()
        cur = conn.cursor()
        
        # Prepare resume data
        resume_data = None
        mime_type = None
        
        if resume and os.path.exists(resume):
            with open(resume, 'rb') as f:
                resume_data = psycopg2.Binary(f.read())
            mime_type = f"application/{os.path.splitext(resume)[1][1:].lower()}"
        
        # Insert employee data
        cur.execute("""
            INSERT INTO employees 
            (name, designation, experience, location, resume, resume_mime_type, extracted_skills)
            VALUES (%s, %s, %s, %s, %s, %s, NULL)
            RETURNING id;
        """, (
            name,
            designation,
            experience,
            location,
            resume_data,
            mime_type,
        ))
        
        employee_id = cur.fetchone()[0]
        print(f"[DEBUG] Inserted employee with ID: {employee_id}")
        
        # Process resume and extract skills if available
        if resume:
            try:
                print(f"[DEBUG] Processing resume file: {resume}")
                extracted_text = extract_resume_text(resume, os.path.splitext(resume)[1])
                print(f"[DEBUG] Extracted {len(extracted_text)} characters from resume")
                
                if extracted_text:
                    print("[DEBUG] Extracting skills from resume text...")
                    skills = extract_skills_from_text(extracted_text)
                    print(f"[DEBUG] Extracted skills: {skills}")
                    
                    if skills:  # Only update if we found skills
                        print("[DEBUG] Updating employee skills in database...")
                        cur.execute("""
                            UPDATE employees 
                            SET extracted_skills = %s, 
                                updated_at = NOW() 
                            WHERE id = %s
                        """, (skills, employee_id))
                        conn.commit()
                        print("[DEBUG] Successfully updated employee skills in database")
                    
                    result = f"Employee registered successfully with ID: {employee_id}\n"
                    result += f"Extracted skills: {', '.join(skills) if skills else 'No skills found'}"
                    result += f"\n\n=== EXTRACTED RESUME TEXT ===\n{extracted_text[:500]}..."
                else:
                    result = f"Employee registered successfully with ID: {employee_id} (No text could be extracted from resume)"
                    
            except Exception as e:
                print(f"[ERROR] Error processing resume: {str(e)}")
                conn.rollback()
                result = f"Employee registered successfully with ID: {employee_id} (Error processing resume: {str(e)})"
        else:
            result = f"Employee registered successfully with ID: {employee_id} (No resume provided)"
            
        return result
        
    except Exception as e:
        print(f"[ERROR] Error in save_employee: {str(e)}")
        if conn:
            conn.rollback()
        return f"Error registering employee: {str(e)}"
    finally:
        if cur:
            cur.close()
        if conn:
            conn.close()

def create_employee_registration_ui():
    with gr.Blocks(css="""
        .gradio-container {
            max-width: 1200px;
            margin: 0 auto;
            padding: 2rem;
        }
        .gr-button.primary {
            background: linear-gradient(135deg, #4CAF50, #45a049);
            color: white;
        }
        .gr-button.secondary {
            background: #f44336;
            color: white;
        }
        .gr-file-upload {
            border: 2px dashed #ccc;
            border-radius: 8px;
            padding: 20px;
            text-align: center;
            background: #f5f5f5;
        }
        .gr-file-upload:hover {
            border-color: #4CAF50;
            background: #e8f5e9;
        }
        .form-section {
            background: #fff;
            padding: 1.5rem;
            border-radius: 8px;
            box-shadow: 0 2px 4px rgba(0,0,0,0.1);
            margin-bottom: 1.5rem;
        }
        .form-title {
            color: #2c3e50;
            margin-bottom: 1.5rem;
            font-size: 1.5rem;
            font-weight: 600;
        }
        .form-footer {
            display: flex;
            justify-content: space-between;
            margin-top: 1.5rem;
        }
        .status-box {
            background: #f8f9fa;
            border-radius: 8px;
            padding: 1rem;
            margin-top: 1rem;
        }
    """) as employee_ui:
        gr.Markdown("## Employee Registration")
        
        with gr.Row():
            with gr.Column(scale=2):
                with gr.Group():
                    name = gr.Textbox(label="Full Name", placeholder="Enter full name")
                    designation = gr.Textbox(label="Designation", placeholder="Current/Most recent job title")
                    experience = gr.Number(label="Years of Experience", minimum=0, step=0.5)
                    location = gr.Textbox(label="Current Location", placeholder="City, State")
                    resume = gr.File(label="Upload Resume (PDF only)", file_types=[".pdf"])
                
                with gr.Row():
                    submit_btn = gr.Button("Submit", variant="primary")
                    clear_btn = gr.Button("Clear", variant="secondary")
                
                output = gr.Textbox(label="Status", interactive=False)
        
        def clear_form():
            return ["", "", 0, "", None]
            
        def handle_resume_submission(name, designation, experience, location, resume):
            if not resume:
                return "Please upload a resume file first"
            try:
                result = save_employee(name, designation, experience, location, resume)
                return result
            except Exception as e:
                return f"Error: {str(e)}"
        
        submit_btn.click(
            fn=handle_resume_submission,
            inputs=[name, designation, experience, location, resume],
            outputs=output
        )
        
        clear_btn.click(
            fn=clear_form,
            outputs=[name, designation, experience, location, resume]
        )
    
    return employee_ui

# Job Description Management Functions
def create_job_description(
    job_title: str,
    job_description: str,
    skills: str,  # Comma-separated string
    min_salary: float,
    max_salary: float,
    location: str,
    created_by: str
) -> Tuple[bool, str]:
    """Create a new job description in the database."""
    conn = None
    try:
        conn = get_db_connection()
        cur = conn.cursor()
        
        # Convert skills string to array
        skills_list = [skill.strip() for skill in skills.split(',') if skill.strip()]
        
        query = """
        INSERT INTO job_descriptions 
        (job_title, job_description, skills, min_salary, max_salary, location, created_by)
        VALUES (%s, %s, %s, %s, %s, %s, %s)
        RETURNING id;
        """
        
        cur.execute(query, (
            job_title,
            job_description,
            skills_list,
            min_salary,
            max_salary,
            location,
            created_by
        ))
        
        job_id = cur.fetchone()[0]
        conn.commit()
        return True, f"Job description created successfully with ID: {job_id}"
        
    except Exception as e:
        if conn:
            conn.rollback()
        return False, f"Error creating job description: {str(e)}"
    finally:
        if conn:
            cur.close()
            conn.close()

def get_all_job_descriptions() -> List[dict]:
    """Retrieve all job descriptions from the database."""
    conn = None
    try:
        conn = get_db_connection()
        cur = conn.cursor(cursor_factory=extras.RealDictCursor)
        
        cur.execute("""
            SELECT id, job_title, job_description, skills, 
                   min_salary, max_salary, location, created_by, created_at
            FROM job_descriptions
            ORDER BY created_at DESC;
        """)
        
        return cur.fetchall()
    except Exception as e:
        print(f"Error fetching job descriptions: {str(e)}")
        return []
    finally:
        if conn:
            cur.close()
            conn.close()

# Gradio Interface for Job Description Creation
def create_jd_ui():
    with gr.Blocks(css="""
        .gradio-container {
            max-width: 1200px;
            margin: 0 auto;
            padding: 2rem;
        }
        .gr-button.primary {
            background: linear-gradient(135deg, #2196F3, #1976D2);
            color: white;
        }
        .gr-button.secondary {
            background: #f44336;
            color: white;
        }
        .form-section {
            background: #fff;
            padding: 1.5rem;
            border-radius: 8px;
            box-shadow: 0 2px 4px rgba(0,0,0,0.1);
            margin-bottom: 1.5rem;
        }
        .section-header {
            color: #333;
            margin-bottom: 1rem;
            padding-bottom: 0.5rem;
            border-bottom: 2px solid #2196F3;
        }
        .status-box {
            background: #f8f9fa;
            border-radius: 8px;
            padding: 1rem;
            margin-top: 1rem;
        }
    """) as jd_interface:
        gr.Markdown("""
        # Talent Acquisition System
        ## Create Job Description
        
        <div class="section-header">Job Details</div>
        """)
        
        with gr.Row():
            with gr.Column():
                with gr.Group(elem_classes=["form-section"]):
                    job_title = gr.Textbox(
                        label="Job Title",
                        placeholder="e.g., Senior Software Engineer",
                        container=True,
                        interactive=True
                    )
                    job_description = gr.Textbox(
                        label="Job Description",
                        lines=5,
                        placeholder="Enter detailed job description...",
                        container=True,
                        interactive=True
                    )
                    skills = gr.Textbox(
                        label="Required Skills (comma-separated)",
                        placeholder="e.g., Python, SQL, Machine Learning",
                        container=True,
                        interactive=True
                    )
                    
                with gr.Group(elem_classes=["form-section"]):
                    with gr.Row():
                        min_salary = gr.Number(
                            label="Minimum Salary (INR)",
                            minimum=0,
                            step=10000,
                            container=True,
                            interactive=True
                        )
                        max_salary = gr.Number(
                            label="Maximum Salary (INR)",
                            minimum=0,
                            step=10000,
                            container=True,
                            interactive=True
                        )
                    
                    location = gr.Textbox(
                        label="Job Location",
                        container=True,
                        interactive=True
                    )
                    created_by = gr.Textbox(
                        label="Your Name/ID",
                        placeholder="Recruiter's name or ID",
                        container=True,
                        interactive=True
                    )
                
                submit_btn = gr.Button("Create Job Description", variant="primary", scale=2)
                status_output = gr.Textbox(
                    label="Status",
                    interactive=False,
                    elem_classes=["status-box"]
                )
        
        def create_jd(
            job_title, job_description, skills, min_salary, max_salary, location, created_by
        ):
            if not all([job_title, job_description, skills, min_salary, max_salary, location, created_by]):
                return "Please fill in all required fields"
            
            success, message = create_job_description(
                job_title=job_title,
                job_description=job_description,
                skills=skills,
                min_salary=min_salary,
                max_salary=max_salary,
                location=location,
                created_by=created_by
            )
            return message
        
        submit_btn.click(
            fn=create_jd,
            inputs=[job_title, job_description, skills, min_salary, max_salary, location, created_by],
            outputs=status_output
        )
    
    return jd_interface

# View All Job Descriptions
def extract_employee_details(resume_text: str) -> dict:
    """
    Extract employee details from resume text.
    Returns a dictionary with name, designation, experience, and location.
    """
    if not resume_text or not resume_text.strip():
        return {}
    
    details = {
        'name': '',
        'designation': '',
        'experience': 0,
        'location': ''
    }
    
    # Convert to lowercase for case-insensitive matching
    text_lower = resume_text.lower()
    
    try:
        # Extract name (usually at the top of the resume)
        # First try to find the largest text which is likely the name
        lines = [line.strip() for line in resume_text.split('\n') if line.strip()]
        if lines:
            # The name is often the first significant line
            for line in lines[:5]:  # Check first 5 lines to find the name
                line = line.strip()
                # Match names in all caps or title case
                if re.match(r'^[A-Z][A-Z\s\.-]+$', line):  # All caps with spaces/dots/hyphens
                    details['name'] = line.title()
                    break
                elif re.match(r'^[A-Z][a-z]+(?:\s+[A-Z][a-z\.]+)*$', line):  # Title case
                    details['name'] = line
                    break
            
            # If no name found with patterns, use the first non-empty line
            if not details['name'] and lines:
                details['name'] = lines[0].strip()
        
        # Extract designation (look for common title patterns)
        title_patterns = [
            r'(?:\b(?:senior|junior|lead|principal|staff)?\s*)?'
            r'(?:software|front[- ]?end|back[- ]?end|full[- ]?stack|devops|data|ml|ai|python|java|javascript|web|mobile|ui/ux|product|project|qa|test|automation)?\s*'
            r'(?:engineer|developer|architect|scientist|analyst|designer|manager|specialist|tester|lead|consultant|intern)'
            r'(?:\s*(?:i{1,3}|iv|v|vi{0,3})?\b)?',
            
            # Common alternative patterns
            r'\b(?:software|web|mobile|data|ml|ai|devops|cloud|security|embedded|game|blockchain|full stack|front end|back end)',
            r'\b(?:engineer|developer|architect|scientist|analyst|designer|manager|specialist|tester|lead|consultant|intern)\b',
            r'\b(?:sr\.?|jr\.?|lead|senior|junior|principal|staff)\b',
        ]
        
        for pattern in title_patterns:
            match = re.search(pattern, text_lower, re.IGNORECASE)
            if match:
                details['designation'] = match.group(0).strip().title()
                break
        
        # Extract experience (look for years of experience)
        exp_patterns = [
            r'(\d+)(?:\s*\+)?\s*(?:years?|yrs?|y\.?e\.?)\s*(?:of)?\s*(?:experience|exp\.?)',
            r'(?:experience|exp\.?)(?:\s*\w+){0,5}?\s*(\d+)(?:\s*\+)?\s*(?:years?|yrs?|y\.?e\.?)',
            r'(\d+)(?:\s*\+)?\s*(?:years?|yrs?|y\.?e\.?)(?:\s*\w+){0,5}?(?:experience|exp\.?)'
        ]
        
        for pattern in exp_patterns:
            match = re.search(pattern, text_lower)
            if match:
                try:
                    details['experience'] = int(match.group(1))
                    break
                except (ValueError, IndexError):
                    continue
        
        # Extract location (look for common location patterns)
        # First try to find location in the header section (first few lines)
        header_section = '\n'.join(lines[:10])
        location_patterns = [
            # Pattern for 'Location: City, State'
            r'(?i)(?:location|address|based in|lives in)[:\s]([^\n,]+(?:\s,\s*[^\n,]+)*)',
            # Pattern for city names (case sensitive to avoid false positives)
            r'\b(?:Hyderabad|Bangalore|Bengaluru|Mumbai|Delhi|Pune|Chennai|Kolkata|Ahmedabad|Gurgaon|Noida)\b',
            # Pattern for international locations
            r'\b(?:India|United States|USA|UK|United Kingdom|Canada|Australia|Singapore|Germany|France|Japan|China|UAE|Dubai|Qatar|Saudi Arabia|South Africa|Brazil|Russia|Mexico|Spain|Italy|Netherlands|Sweden|Switzerland|New Zealand)\b',
            # Pattern for postal codes
            r'\b\d{5,6}\b'
        ]
        
        # Look for location in the header section first
        for pattern in location_patterns:
            match = re.search(pattern, header_section)
            if match:
                loc = match.group(1).strip().title() if match.lastindex else match.group(0).strip()
                details['location'] = loc
                break
        
        # If still no location found, try the entire document
        if not details['location']:
            for pattern in location_patterns:
                match = re.search(pattern, resume_text)
                if match:
                    loc = match.group(1).strip().title() if match.lastindex else match.group(0).strip()
                    details['location'] = loc
                    break
    
    except Exception as e:
        print(f"[WARNING] Error extracting employee details: {str(e)}")
    
    return details

def extract_skills_from_text(text: str) -> List[str]:
    """Extract skills from text using simple keyword matching."""
    if not text or not text.strip():
        print("[DEBUG] No text provided for skill extraction")
        return []
    
    # Common skills to look for (expanded list)
    common_skills = [
        # Programming Languages
        'python', 'java', 'javascript', 'typescript', 'c++', 'c#', 'c ', 'c,', 'ruby', 'php', 
        'swift', 'kotlin', 'go', 'rust', 'scala', 'r ', 'r,', 'r\n', 'perl', 'haskell',
        'matlab', 'objective-c', 'shell script', 'bash', 'powershell', 'dart', 'elixir', 'erlang',
        
        # Web Development
        'html', 'css', 'sass', 'scss', 'less', 'bootstrap', 'tailwind', 'jquery', 'd3.js', 'three.js',
        'node.js', 'express', 'django', 'flask', 'fastapi', 'spring', 'laravel', 'ruby on rails', 'asp.net',
        'react', 'angular', 'vue', 'svelte', 'next.js', 'nuxt.js', 'gatsby', 'graphql', 'rest api',
        'webpack', 'babel', 'vite', 'rollup', 'parcel', 'npm', 'yarn', 'pnpm',
        
        # AI/ML/Data Science
        'machine learning', 'deep learning', 'neural networks', 'nlp', 'natural language processing',
        'computer vision', 'opencv', 'tensorflow', 'pytorch', 'keras', 'scikit-learn', 'spark', 'hadoop',
        'pandas', 'numpy', 'scipy', 'matplotlib', 'seaborn', 'plotly', 'tableau', 'power bi',
        'data analysis', 'data science', 'data visualization', 'data engineering', 'etl', 'big data',
        'artificial intelligence', 'ai', 'ml', 'llm', 'large language models', 'gpt', 'bert', 'transformers',
        
        # Databases
        'sql', 'mysql', 'postgresql', 'postgres', 'sqlite', 'oracle', 'sql server', 'microsoft sql',
        'mongodb', 'dynamodb', 'cassandra', 'redis', 'elasticsearch', 'splunk', 'neo4j', 'firebase', 'firestore',
        'hbase', 'hive', 'hdfs', 'bigquery', 'snowflake', 'redshift', 'dynamodb', 'cosmosdb',
        
        # DevOps & Cloud
        'aws', 'amazon web services', 'azure', 'google cloud', 'gcp', 'heroku', 'digitalocean', 'linode',
        'docker', 'kubernetes', 'k8s', 'terraform', 'ansible', 'puppet', 'chef', 'jenkins', 'github actions',
        'gitlab ci/cd', 'circleci', 'travis ci', 'argo cd', 'helm', 'istio', 'linkerd', 'prometheus', 'grafana',
        'linux', 'unix', 'ubuntu', 'centos', 'red hat', 'debian', 'fedora', 'windows server', 'iis',
        
        # Tools & Methodologies
        'git', 'github', 'gitlab', 'bitbucket', 'jira', 'confluence', 'trello', 'asana', 'monday.com',
        'agile', 'scrum', 'kanban', 'lean', 'saas', 'paas', 'iaas', 'ci/cd', 'tdd', 'bdd', 'ddd',
        'microservices', 'serverless', 'api', 'rest', 'soap', 'grpc', 'graphql', 'oauth', 'jwt',
        'oop', 'functional programming', 'design patterns', 'clean code', 'solid principles', 'tdd', 'bdd'
    ]
    
    try:
        # Convert text to lowercase for case-insensitive matching
        text_lower = text.lower()
        
        # Find matching skills (using word boundaries for better matching)
        found_skills = []
        for skill in common_skills:
            try:
                # Handle special characters in skills (like C++, C#)
                skill_pattern = r'(?:^|\s|\W)' + re.escape(skill.lower()) + r'(?:$|\s|\W)'
                if re.search(skill_pattern, text_lower, re.IGNORECASE):
                    # Format the skill nicely (capitalize first letter, handle special cases)
                    formatted_skill = skill.strip()
                    if formatted_skill and formatted_skill not in found_skills:
                        found_skills.append(formatted_skill)
            except Exception as e:
                print(f"[WARNING] Error processing skill '{skill}': {str(e)}")
                continue
        
        # Remove duplicates while preserving order
        seen = set()
        unique_skills = []
        for skill in found_skills:
            if skill and skill not in seen:
                seen.add(skill)
                unique_skills.append(skill)
        
        print(f"[DEBUG] Extracted {len(unique_skills)} skills: {unique_skills}")
        return unique_skills
        
    except Exception as e:
        print(f"[ERROR] Error in extract_skills_from_text: {str(e)}")
        return []

def update_employee_skills(employee_id: int, resume_text: str):
    """Update employee's extracted skills in the database."""
    skills = extract_skills_from_text(resume_text)
    if not skills:
        return
    
    conn = None
    try:
        conn = get_db_connection()
        cur = conn.cursor()
        
        cur.execute(
            "UPDATE employees SET extracted_skills = %s, updated_at = NOW() WHERE id = %s",
            (skills, employee_id)
        )
        conn.commit()
    except Exception as e:
        print(f"Error updating employee skills: {e}")
        if conn:
            conn.rollback()
    finally:
        if conn:
            cur.close()
            conn.close()

def get_matching_candidates(job_id: int) -> List[Dict[str, Any]]:
    """Find candidates matching a specific job description."""
    print(f"[DEBUG] Getting matching candidates for job ID: {job_id}")
    conn = None
    try:
        conn = get_db_connection()
        cur = conn.cursor(cursor_factory=extras.RealDictCursor)
        
        # Get job details
        print("[DEBUG] Fetching job details...")
        cur.execute("""
            SELECT id, job_title, skills, location, min_salary, max_salary 
            FROM job_descriptions WHERE id = %s
        """, (job_id,))
        job = cur.fetchone()
        
        if not job:
            print(f"[ERROR] No job found with ID: {job_id}")
            return []
            
        print(f"[DEBUG] Found job: {job['job_title']} with skills: {job['skills']}")
        
        # Get all candidates with extracted skills
        print("[DEBUG] Fetching candidates...")
        cur.execute("""
            SELECT id, name, designation, experience, location, extracted_skills
            FROM employees 
            WHERE extracted_skills IS NOT NULL AND array_length(extracted_skills, 1) > 0
        """)
        candidates = cur.fetchall()
        print(f"[DEBUG] Found {len(candidates)} candidates with skills")
        
        # Calculate match scores
        job_skills = set(skill.lower() for skill in job['skills'])
        
        results = []
        for candidate in candidates:
            if not candidate['extracted_skills']:
                continue
                
            candidate_skills = set(skill.lower() for skill in candidate['extracted_skills'])
            
            # Calculate skill match percentage
            if not job_skills:
                match_percent = 0
            else:
                common_skills = job_skills.intersection(candidate_skills)
                match_percent = (len(common_skills) / len(job_skills)) * 100
            
            # Check location match
            location_match = job['location'].lower() == candidate['location'].lower()
            
            # Check experience (if job has min experience)
            experience_met = True
            if job.get('min_experience'):
                experience_met = candidate['experience'] >= job['min_experience']
            
            results.append({
                'id': candidate['id'],
                'name': candidate['name'],
                'designation': candidate['designation'],
                'experience': candidate['experience'],
                'location': candidate['location'],
                'match_percent': round(match_percent, 1),
                'location_match': location_match,
                'experience_met': experience_met,
                'skills': list(candidate_skills)
            })
        
        # Filter out candidates with 0% match and sort by match percentage (highest first)
        filtered_results = [r for r in results if r['match_percent'] > 0]
        filtered_results.sort(key=lambda x: x['match_percent'], reverse=True)
        print(f"[DEBUG] Found {len(filtered_results)} candidates with match > 0% (out of {len(results)} total)")
        return filtered_results
        
    except Exception as e:
        print(f"Error finding matching candidates: {e}")
        return []
    finally:
        if conn:
            cur.close()
            conn.close()

def view_matched_candidates_ui():
    with gr.Blocks() as matched_candidates_ui:
        gr.Markdown("## Find Matching Candidates")
        
        with gr.Row():
            # Job selection
            conn = None
            try:
                conn = get_db_connection()
                cur = conn.cursor()
                cur.execute("SELECT id, job_title FROM job_descriptions ORDER BY created_at DESC")
                job_options = ["Select a job description..."] + [
                    f"{row[0]} - {row[1]}" for row in cur.fetchall()
                ]
            except Exception as e:
                print(f"Error fetching job descriptions: {e}")
                job_options = ["Error loading jobs"]
            finally:
                if conn:
                    cur.close()
                    conn.close()
            
            job_dropdown = gr.Dropdown(
                label="Select Job Description",
                choices=job_options,
                value=job_options[0] if job_options else None
            )
            
            refresh_btn = gr.Button("🔄", size="sm")
        
        # Results table with PDF view
        with gr.Row():
            # Left column for results table
            with gr.Column(scale=1):
                results_table = gr.Dataframe(
                    headers=["ID", "Name", "Match %", "Experience", "Location"],
                    datatype=["str", "str", "str", "str", "str"]
                )
            
            # Right column for PDF viewer
            with gr.Column(scale=2):
                pdf_viewer = gr.HTML(
                    "<div style='border: 1px solid #ddd; padding: 10px; height: 500px; display: flex; "
                    "align-items: center; justify-content: center;'>Select a candidate to view their resume</div>"
                )
        
        # Hidden component to store all candidates data
        all_candidates = gr.State([])
        
        def find_matches(job_option):
            if not job_option or job_option.startswith("Select") or job_option.startswith("Error"):
                return [], []
            
            try:
                job_id = int(job_option.split(" - ")[0])
                print(f"[DEBUG] Finding matches for job ID: {job_id}")
                candidates = get_matching_candidates(job_id)
                print(f"[DEBUG] Found {len(candidates)} matching candidates")
                
                # Format results for the table
                formatted_results = []
                for cand in candidates:
                    formatted_results.append([
                        cand['id'],
                        cand['name'],
                        f"{cand['match_percent']:.1f}%",
                        f"{cand['experience']} yrs",
                        cand['location']
                    ])
                
                return formatted_results, formatted_results
                
            except Exception as e:
                print(f"Error finding matches: {e}")
                return [], []
        
        def show_resume(evt: gr.SelectData, candidates):
            if not candidates or evt.index[0] >= len(candidates):
                return "<div style='border: 1px solid #ddd; padding: 10px; height: 500px; display: flex; align-items: center; justify-content: center;'>No resume available</div>"
            
            try:
                candidate_id = candidates[evt.index[0]][0]  # Get ID from selected row
                conn = get_db_connection()
                cur = conn.cursor()
                
                # Get the resume data
                cur.execute("SELECT resume, resume_mime_type FROM employees WHERE id = %s", (candidate_id,))
                result = cur.fetchone()
                
                if not result or not result[0]:
                    return "<div style='border: 1px solid #ddd; padding: 10px; height: 500px; display: flex; align-items: center; justify-content: center;'>No resume available</div>"
                
                # Save the PDF to a temporary file and create a data URL
                import base64
                import tempfile
                
                resume_data = result[0]
                mime_type = result[1] or 'application/pdf'
                
                # Create a data URL for the PDF
                pdf_b64 = base64.b64encode(resume_data).decode('utf-8')
                pdf_url = f"data:{mime_type};base64,{pdf_b64}"
                
                # Create an iframe to display the PDF
                return f"""
                <div style='width: 100%; height: 500px;'>
                    <iframe 
                        src="{pdf_url}" 
                        width="100%" 
                        height="100%" 
                        style="border: 1px solid #ddd;"
                        type="{mime_type}">
                    </iframe>
                </div>
                """
                
            except Exception as e:
                print(f"Error displaying resume: {e}")
                return f"<div style='border: 1px solid #ddd; padding: 10px; height: 500px; display: flex; align-items: center; justify-content: center;'>Error loading resume: {str(e)}</div>"
            finally:
                if conn:
                    cur.close()
                    conn.close()
        
        def refresh_job_list():
            try:
                conn = get_db_connection()
                cur = conn.cursor()
                cur.execute("SELECT id, job_title FROM job_descriptions ORDER BY created_at DESC")
                job_options = ["Select a job description..."] + [
                    f"{row[0]} - {row[1]}" for row in cur.fetchall()
                ]
                return {
                    job_dropdown: gr.update(choices=job_options, value=job_options[0] if job_options else None)
                }
            except Exception as e:
                print(f"[ERROR] Error refreshing job list: {e}")
                return {
                    job_dropdown: gr.update(choices=["Error loading jobs"], value="Error loading jobs")
                }
            finally:
                if conn:
                    cur.close()
                    conn.close()
        
        # Event handlers
        job_dropdown.change(
            fn=find_matches,
            inputs=job_dropdown,
            outputs=[results_table, all_candidates]
        )
        
        results_table.select(
            fn=show_resume,
            inputs=[all_candidates],
            outputs=pdf_viewer
        )
        
        refresh_btn.click(
            fn=refresh_job_list,
            outputs=[job_dropdown]
        )
        
        # Initial load
        matched_candidates_ui.load(
            fn=refresh_job_list,
            outputs=[job_dropdown]
        )
    
    return matched_candidates_ui
    


def view_jds_ui():
    with gr.Blocks() as view_jds_interface:
        gr.Markdown("## View All Job Descriptions")
        
        def load_jds():
            jds = get_all_job_descriptions()
            if not jds:
                return "No job descriptions found."
            
            # Use a set to track seen job IDs
            seen_ids = set()
            result = []
            
            # Add a header
            result.append("| ID  | Job Title | Location | Salary Range | Posted On |")
            result.append("|----|-----------|----------|--------------|------------|")
            
            for jd in jds:
                # Skip duplicates based on job ID
                if jd['id'] in seen_ids:
                    continue
                seen_ids.add(jd['id'])
                
                # Format the row
                row = f"| {jd['id']} | {jd['job_title']} | {jd['location']} | "
                row += f"₹{jd['min_salary']:,.0f} - ₹{jd['max_salary']:,.0f} | "
                row += f"{jd['created_at'].strftime('%Y-%m-%d')} |"
                result.append(row)
            
            return "\n".join(result)
        
        # Create components
        refresh_btn = gr.Button("Refresh List")
        jd_output = gr.Markdown()
        
        # Load initial data
        jd_output.value = load_jds()
        
        # Set up refresh button
        refresh_btn.click(
            fn=load_jds,
            inputs=None,
            outputs=jd_output
        )
    
    return view_jds_interface

# Main Application
if __name__ == "__main__":
    # Initialize database tables
    init_db()
    
    # Create the main interface with tabs
    with gr.Blocks(title="ATS - Applicant Tracking System") as main_interface:
        gr.Markdown("# Applicant Tracking System")
        
        with gr.Tabs():
            with gr.Tab("Employee Registration"):
                employee_ui = create_employee_registration_ui()
            with gr.Tab("Create Job Description"):
                jd_ui = create_jd_ui()
            with gr.Tab("View Job Descriptions"):
                view_jds = view_jds_ui()
            with gr.Tab("Find Matching Candidates"):
                matched_candidates = view_matched_candidates_ui()
    
    main_interface.launch(server_name="localhost", server_port=7860, share=False)