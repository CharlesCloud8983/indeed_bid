from datetime import datetime
import os
import re
import shutil
from urllib.parse import urlparse
from exp_manage import ExpManage
from jd_extractor import IndeedJDExtractor, JDExtractor
from resume_creator import ResumeCreator
from bid_record import BidRecord
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager
import pyperclip
from utils import InitDriver, remove_specialchars
from resume_extractor import ResumeExtractor
from openpyxl import load_workbook
import random
import win32com.client
import csv

class JobBidder:
    def __init__(self, y_exp: int):
        self.y_exp = y_exp
        
        # Initialize and save the driver
        self.driver = InitDriver()

    def GenResume(self, base_resume: str, title: str, company: str, name: str, descripton: str, job_url: str) -> str:
        """
        Generates a resume by replacing placeholders in the base resume with the provided replacements.
        """
        # Call the ResumeCreator's Gen method using the DstResumePath() for the destination path
        dst_path = self.DstResumePath(title, company, name, descripton, job_url)
        ResumeCreator(base_resume, dst_path).Gen()
        shutil.copy2(dst_path, name + '.docx')
        
        return dst_path
    
    def GetJobDetail(self, url: str) -> dict:
        """
        Extract job details from Indeed if the URL contains 'indeed.com', otherwise return an empty dictionary.
        """

        try:
            # Check if the job already exists in the database
            BidRecord()
            extractor = JDExtractor(url, self.driver)
            if re.search(r'indeed\.com', url):
                extractor = IndeedJDExtractor(url, self.driver)  # Initialize Indeed job extractor
                
            # Collect the job details
            job_details = {
                "title": extractor.Title(),
                "company_name": extractor.Company(),
                "company_url": extractor.CompanyUrl(),
                "desc_simple": extractor.Desc()[:200],  # First 200 characters
                "desc": extractor.Desc(),
                "skills": " , ".join(extractor.Skills())
            }
            return job_details
        except Exception as e:
            print(f"An error occurred while extracting job details: {e}")
            return {}  # Return an empty dictionary in case of error
        
    def DstResumePath(self, title: str, company: str, name: str, description: str, job_url: str) -> str:
        """
        Creates a folder named {title}_{company}_{yyyymmdd} if it doesn't exist and returns the full path to the resume file.
        """
        # Format the folder name using title, company, and the current date
        current_date = datetime.now().strftime("%Y%m%d")
        current_time = datetime.now().strftime("%H%M%S")
        
        folder_name = f"F:/Bid/new/{current_date}_{current_time}_{remove_specialchars(title)}_{remove_specialchars(company)}"
        
        # Create the directory if it does not exist
        if not os.path.exists(folder_name):
            os.makedirs(folder_name)
            print(f"Folder '{folder_name}' created successfully!")

        # Return the full path to the file within the created folder

        # create cover letter.docx
        cover_path = os.path.join(folder_name, "CoverLetter.docx")
        shutil.copy2('CoverLetter.docx', cover_path)
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = True  # Makes the Word application visible
        # Open a specific document
        doc_path = f"{os.path.abspath(cover_path)}"  # Change this to your document's path
        word.Documents.Open(doc_path)

        # create job description txt file
        with open(os.path.join(folder_name, "JobDescription.txt"), "w", encoding="utf-8") as file:
            file.write(description)

        # Create CSV file
        full_csv_path = os.path.join(folder_name, "detail.CSV")
        rows = []
        rows.append({"Profile Name": "Charles Cloud", "Job URL": job_url, "Company": company})

        if not os.path.exists(full_csv_path):
            with open(full_csv_path, "w", newline="", encoding="utf-8") as f:
                writer = csv.DictWriter(f, fieldnames=["Profile Name", "Job URL", "Company"])
                writer.writeheader()
                writer.writerows(rows)
        
        return os.path.join(folder_name, name + ".docx")
    