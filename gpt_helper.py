import pyperclip
from bs4 import BeautifulSoup
from utils import format_date

def CpyGPTInstructionMsg(job_desc: str, exp_cnt_jd: int, skills: str) -> str:
    """
    Generates the full GPT instruction message by joining different sections and copies it to the clipboard.
    """
    # Class member variables
            
    keyword_fields = ["Programming Languages", "Frameworks", "Databases", "DevOps", "Cloud", "Design Patterns & Architecture", "User Experience", "Development Methodologies", "Applications", "Bonus Skills", "Other"]
    full_msg = f"""
Here's the job description.

\"{job_desc}\"

I want you to act as a professional resume writer. Create a resume with the same style and structure as the example below, where each job experience includes the job title, company name, date range, location, and a bulleted list of quantified achievements.


Follow these rules:

Use a concise, achievement-based writing style.
Start each bullet with a strong action verb.
Quantify results with numbers, percentages, or counts whenever possible.
Focus on results and impact, not just duties.
Use consistent formatting for all roles.
Keep bullets within one line each.
Avoid filler phrases like "responsible for" or "worked on."

Use present tense for current jobs, past tense for previous jobs.
Using the same words over and over again in your resume can be perceived as a sign of poor language understanding.
Instead, use synonyms and active verbs that increase the impact of your achievements.
Example format:

• Designed, developed, and modified 25+ software systems and custom components  
• Developed 30+ new software solutions by analyzing system performance standards  
• Analyzed systems flow, data usage, and work processes; investigated 100% of problem areas  
• Integrated existing software into 13 upgraded, modified systems for higher performance  
• Developed and executed 200+ test procedures for software components  
• Analyzed 30+ user requirements to derive technical software design and performance requirements  
• Planned, tracked, and managed deliverables on 200+ short-term sprints and 50+ long-term deployments 

Please include challenges and solutions without bullet in each company experience's ending. 
Even if you didn’t use them daily, adding relevant tech helps ATS pick you up:

Cloud: AWS (Lambda, EC2, S3, RDS), Azure, GCP
DevOps: Docker, Kubernetes, Jenkins, Terraform
Architecture: Microservices, Event-Driven Systems
Data: PostgreSQL, MySQL, MongoDB, Redis
Security: OAuth2, JWT, SSL/TLS
Testing: JUnit, PyTest, Selenium
Version Control: Git, GitHub Actions
Add metrics such as:

Performance improvements: Formula for Each Bullet:

What you did (tech/tools)

How you did it (method/process)

Result/Impact (metric, %, $, time saved)
Instead of a generic summary, make it tailored to your ideal next role:
Use simple section headers (“Work Experience,” “Skills,” “Education”).
Slightly Broad Skills List	Very wide tech stack listed. Recruiters may wonder which tools you actually used day-to-day. Consider tightening this.
The summary should include my relevant professional experience like my job title and experience in the field and
mention my areas of expertise, specializations and skill and one or two impressive
achievements to show what I can do and how I can contribute to the company. The summary should be no more than 3 sentences and less than 50 words.

Avoid tables, text boxes, and unusual fonts - ATS can break them.

Here are my resume template and reference it when you create resume.
CHARLES CLOUD
Senior Full Stack Developer
Woodstock, GA 30188 | charlescloud8983@gmail.com | +1 407 796 2753


SUMMARY

SKILLS

WORK EXPERIENCE

COSAIRUS, LLC | Atlanta, GA
Senior Full Stack Developer | SEPTEMBER 2020 - Present
SYBERRY CORPORATION | Austin, TX
Full Stack Developer | JUNE 2017 - AUGUST 2020
SOLTECH INC | Atlanta, GA 
Backend Developer | JULY 2013 - MAY 2017

EDUCATION

GEORGIA INSTITUTE OF TECHNOLOGY	Atlanta, GA
Bachelor of Science in Computer Science	2008-2012

First, only extract all keywords concerned with development, especially {", ".join(keyword_fields)}.
Group the extracted keywords by category using commas and conjunctions.
Let's say them as EXTRACTED_KEYWORDS and Skills section involves EXTRACTED_KEYWORDS by category at least.

A resume summary for a Senior Full Stack Developer that is the best match for the job description Years of experience is {12}+.
Use the extracted keywords concerned with development above and emphasize them in a resume summary in bold.
Summarize your experience + skills, highlight your most impressive achievements, elaborate on your motivations, what you are looking for in your next job, or mention things which are not immediately obvious.
Use this section to summarize your background and highlight unique points or specialized skills. Mention your number of years of experience and title, especially if your years of relevant experience is only part of your full working experience or you took breaks during your career.
Some applicants might be in unconventional/unique situations, such as wanting to try a different technical domain, changing responsibilities (e.g. experienced manager wanting to do hands on coding again), changing jobs (bootcampers, semi-technical people wanting to go fully technical). Use the "Professional Summary" section in the resume to convey this as there are no other more suitable sections.
Don't use Specializing in too many things

TO write skills Include programming languages and tech stacks:
Structure in the following manner:
[Skill summary] : [List skills separated by "|"]
Programming languages
Frameworks
Databases

You should always analyze the job description for must-have and good-to-have skills or experiences and ensure the keywords are added to your resume.


Elaborate on my experience, incorporating as many of the extracted keywords as possible.
Include any specific architecture patterns or performance metrics.
These sentences should reflect deep technical expertise, often quantifying improvements.        

Mention the achievement of uptime with cost reduction and reducing release cycles to automate testing and deployments.
Include {", ".join(keyword_fields)} which you can find from extracted words for these main focus.
Include any quantifiable achievements or impacts.

Special Instruction for companies 
 In the work experience, each experience must include 4-5 lists in details and the right key words that match the job description.
    All your bullet points should start with an Action Verb (e.g. Managed, Implemented), describe the task, and use a metric to state the result. 
    Please include challenges and solutions without bullet in each company experience's ending and it's title should be BOLD. 

    tailor job description and my resume to make a cover letter. use power verbs and give non
ai generated feeling and add conjunction and gigs to sound natural and create sentences looks like made by Human. 
Tailoring is key in crafting a compelling cover letter.
The cover letter should highlight the resume, rather than duplicate the content
Here's a structure to transform your cover letter into a compelling narrative:
The Generic Trap: Tailor your cover letter to the job and company. Avoid a one-size-fits-all approach.
Repetition: Your cover letter should accentuate your resume, not echo it.
Over-verbosity: Keep it crisp, to the point, and under a page.
Sloppiness: Errors in spelling or grammar reflect poorly on your attention to detail. Proofread meticulously.


Capture Attention: In your opening paragraph, succinctly present the primary reasons you are an ideal candidate for the job.
Express Your Value: Highlight what you bring to the table, how you can contribute to the company's goals.
Narrate Succinctly: People resonate with stories. Share a brief, relevant narrative that leaves the reader intrigued. Similar to your resume, you should very rarely go beyond the one page limit.

Write cover letter in this style:
•Paragraph 1. The Hook and personal touch
•Paragraph 2. Motivation, background and growth story
•Paragraph 3. Showcase achievements, impact and stakeholder management
•Paragraph 4. Motivation to join the company aligned with personal values next steps like "l would love to....etc

All sentences look like made by human not AI in resume and cover letter.
Don't use long dashes and em dashes.
Please stop creating resume and cover letter if the job description includes security clearance.

Please create full resume and cover letter now.
        """
    # Output all the result in a one bracket so that it is easy to copy and surround EXTRACTED_KEYWORDS, GEN_SUMMARY, and GEN_COMPANY section by <div> tag. 
        
    # Copy the message to the clipboard
    pyperclip.copy(full_msg)
    
    # Optionally, print a message confirming that the text was copied
    print("The GPT instruction message has been copied to the clipboard.")
    
    return full_msg

def ParseGPTResult(gpt_res: str) -> dict:
    try:
        # Parse the HTML content with BeautifulSoup
        soup = BeautifulSoup(gpt_res, 'html.parser')

        # Extract text below <div id="extracted_keywords">
        extracted_keywords = soup.find(id="extracted_keywords")
        extracted_keywords_content = extracted_keywords.decode_contents() if extracted_keywords else ""

        # Extract text below <div id="gen_summary">
        gen_summary = soup.find(id="gen_summary")
        gen_summary_content = gen_summary.decode_contents() if gen_summary else ""
        
        # Extract and split <div id="gen_company"> by <h1> tags and get <li> items
        gen_company = {}
        for company_section in soup.find_all(id="gen_company"):
            company_data = {}
            for h1_tag in company_section.find_all('h1'):
                company_name = h1_tag.get_text()
                li_tags = h1_tag.find_next('ul').find_all('li')
                company_data[company_name] = [str(li) for li in li_tags]
            gen_company = company_data

        return {
            'EXTRACTED_KEYWORDS': extracted_keywords_content,
            "GEN_SUMMARY": gen_summary_content,
            'GEN_COMPANY': gen_company
        }
    except Exception as e:
        print(f"An error occurred in the ParseGPTResult method: {e}")
        return {}  # Return a general error code for any other exceptions
