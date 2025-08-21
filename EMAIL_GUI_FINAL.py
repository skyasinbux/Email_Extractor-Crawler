import tkinter as tk
from tkinter import *
from tkinter import ttk
from tkinter.scrolledtext import *
from tkinter import messagebox
import re
import requests
from urllib.parse import urlparse, urljoin
from urllib.robotparser import RobotFileParser
import pandas as pd
from datetime import datetime
import os
from pathlib import Path
from bs4 import BeautifulSoup
import time
from collections import deque

file_size = 0

# Regex patterns
email_regex = re.compile(r'([a-zA-Z0-9_.+%$-]+@[a-zA-Z0-9_.-]+\.[a-zA-Z]+)')
phone_num_regex = re.compile(r'\d{3}.\d{3}.\d{4}')
url_regex = re.compile(
    r"(?:https?://)?(?:www\.)?[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}(?:/[^\s]*)?"
)

# Create main window
window = Tk()
window.title("Email and URL Extractor")
window.geometry('900x700')
window.configure(bg='#f0f0f0')

# Style configuration
style = ttk.Style()
style.theme_use('clam')
style.configure('TNotebook', background='#f0f0f0')
style.configure('TNotebook.Tab', font=('Arial', 10, 'bold'), padding=[10, 5])
style.configure('TFrame', background='#f0f0f0')

tab_control = ttk.Notebook(window)

tab1 = ttk.Frame(tab_control)
tab2 = ttk.Frame(tab_control)
tab3 = ttk.Frame(tab_control)

tab_control.add(tab1, text="Text Extraction")
tab_control.add(tab2, text="URL Extraction")
tab_control.add(tab3, text="About")

tab_control.pack(expand=1, fill='both', padx=10, pady=10)

# Global variables to store extraction results
email_results = []
phone_results = []
url_results = []
web_email_results = []

# Function to get the best directory for saving files (Desktop or Downloads)
def get_save_directory():
    # Try to get the user's home directory
    home_dir = Path.home()
    
    # Check if Desktop exists
    desktop_dir = home_dir / "Desktop"
    if desktop_dir.exists() and desktop_dir.is_dir():
        return desktop_dir
    
    # Check if Downloads exists
    downloads_dir = home_dir / "Downloads"
    if downloads_dir.exists() and downloads_dir.is_dir():
        return downloads_dir
    
    # Fallback to home directory
    return home_dir

# Clear entry widget functions
def clear_text():
    entry1.delete('1.0', END)

def clear_text_url():
    entry.delete('1.0', END)

def clear_display_result():
    tab1_display.delete('1.0', END)

def clear_display_result_url():
    tab2_display.delete('1.0', END)

# Export functions
def export_to_excel_tab1():
    if not email_results and not phone_results:
        messagebox.showinfo("Info", "No data to export")
        return
    
    try:
        # Get the save directory
        save_dir = get_save_directory()
        
        # Create a Pandas Excel writer
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = save_dir / f"extraction_results_{timestamp}.xlsx"
        
        with pd.ExcelWriter(filename, engine='openpyxl') as writer:
            if email_results:
                email_df = pd.DataFrame(email_results, columns=['Emails'])
                email_df.to_excel(writer, sheet_name='Emails', index=False)
            
            if phone_results:
                phone_df = pd.DataFrame(phone_results, columns=['Phone Numbers'])
                phone_df.to_excel(writer, sheet_name='Phone Numbers', index=False)
        
        messagebox.showinfo("Success", f"Data exported to {filename}")
    except Exception as e:
        messagebox.showerror("Error", f"Failed to export data: {str(e)}")

def export_to_excel_tab2():
    if not url_results and not web_email_results:
        messagebox.showinfo("Info", "No data to export")
        return
    
    try:
        # Get the save directory
        save_dir = get_save_directory()
        
        # Create a Pandas Excel writer
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = save_dir / f"url_extraction_results_{timestamp}.xlsx"
        
        with pd.ExcelWriter(filename, engine='openpyxl') as writer:
            if url_results:
                url_df = pd.DataFrame(url_results, columns=['URLs'])
                url_df.to_excel(writer, sheet_name='URLs', index=False)
            
            if web_email_results:
                email_df = pd.DataFrame(web_email_results, columns=['Emails from Web'])
                email_df.to_excel(writer, sheet_name='Web Emails', index=False)
        
        messagebox.showinfo("Success", f"Data exported to {filename}")
    except Exception as e:
        messagebox.showerror("Error", f"Failed to export data: {str(e)}")

# Extraction functions
def extract_email():
    global email_results
    raw_text = str(entry1.get('1.0', tk.END))
    email_results = email_regex.findall(raw_text)
    num_of_results = len(email_results)
    result = f"Found {num_of_results} email(s):\n\n" + "\n".join(email_results)
    tab1_display.delete('1.0', END)
    tab1_display.insert(tk.END, result)

def extract_phonenumbers():
    global phone_results
    raw_text = str(entry1.get('1.0', tk.END))
    phone_results = phone_num_regex.findall(raw_text)
    num_of_results = len(phone_results)
    result = f"Found {num_of_results} phone number(s):\n\n" + "\n".join(phone_results)
    tab1_display.delete('1.0', END)
    tab1_display.insert(tk.END, result)

def extract_urls():
    global url_results
    raw_text = str(entry.get('1.0', tk.END))
    url_results = url_regex.findall(raw_text)
    num_of_results = len(url_results)
    result = f"Found {num_of_results} URL(s):\n\n" + "\n".join(url_results)
    tab2_display.delete('1.0', END)
    tab2_display.insert(tk.END, result)

def can_fetch(url, user_agent='*'):
    """Check if we're allowed to fetch this URL according to robots.txt"""
    try:
        parsed_url = urlparse(url)
        robots_url = f"{parsed_url.scheme}://{parsed_url.netloc}/robots.txt"
        
        rp = RobotFileParser()
        rp.set_url(robots_url)
        rp.read()
        
        return rp.can_fetch(user_agent, url)
    except:
        # If we can't read robots.txt, assume we can fetch
        return True

def crawl_website(base_url, max_pages=50):
    """Crawl a website and return all unique internal URLs"""
    headers = {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36'
    }
    
    # Normalize the base URL
    if not base_url.startswith(("http://", "https://")):
        base_url = "https://" + base_url
    
    parsed_base = urlparse(base_url)
    base_domain = parsed_base.netloc
    
    # Set to store visited URLs
    visited = set()
    # Queue for BFS crawling
    queue = deque([base_url])
    # Set to store all found URLs
    all_urls = set()
    
    try:
        while queue and len(visited) < max_pages:
            current_url = queue.popleft()
            
            if current_url in visited:
                continue
                
            # Check robots.txt
            if not can_fetch(current_url):
                continue
                
            try:
                tab2_display.delete('1.0', END)
                tab2_display.insert(tk.END, f"Crawling: {current_url}\n\nFound {len(all_urls)} pages so far...")
                window.update()
                
                response = requests.get(current_url, headers=headers, timeout=10)
                response.raise_for_status()
                
                # Add to visited
                visited.add(current_url)
                
                # Parse HTML
                soup = BeautifulSoup(response.text, 'html.parser')
                
                # Extract all links
                for link in soup.find_all('a', href=True):
                    href = link['href']
                    full_url = urljoin(current_url, href)
                    parsed_url = urlparse(full_url)
                    
                    # Only include URLs from the same domain
                    if parsed_url.netloc == base_domain:
                        # Normalize URL by removing fragments
                        normalized_url = full_url.split('#')[0]
                        
                        if normalized_url not in all_urls:
                            all_urls.add(normalized_url)
                            if normalized_url not in visited:
                                queue.append(normalized_url)
                
                # Small delay to be polite
                time.sleep(0.1)
                
            except Exception as e:
                print(f"Error crawling {current_url}: {e}")
                continue
                
    except Exception as e:
        print(f"Crawling error: {e}")
    
    return list(all_urls)

def extractEmailsFromUrlText():
    global web_email_results
    url = entry.get('1.0', tk.END).strip()
    
    if not url:
        messagebox.showerror("Error", "Please enter a URL first!")
        return
    
    if not url.startswith(("http://", "https://")):
        url = "https://" + url 
    
    # Validate URL format
    try:
        result = urlparse(url)
        if not all([result.scheme, result.netloc]):
            messagebox.showerror("Error", "Please enter a valid URL (include http:// or https://)")
            return
    except:
        messagebox.showerror("Error", "Please enter a valid URL")
        return
    
    try:
        # Show loading message
        tab2_display.delete('1.0', END)
        tab2_display.insert(tk.END, "Crawling website and extracting emails... Please wait.")
        window.update()
        
        # Crawl the website to get all pages
        all_urls = crawl_website(url, max_pages=100)
        
        if not all_urls:
            all_urls = [url]  # Fallback to just the provided URL if crawling fails
        
        headers = {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36'
        }
        
        all_emails = set()
        processed_count = 0
        
        for page_url in all_urls:
            try:
                processed_count += 1
                tab2_display.delete('1.0', END)
                tab2_display.insert(tk.END, f"Processing page {processed_count} of {len(all_urls)}: {page_url}\n\nFound {len(all_emails)} unique emails so far...")
                window.update()
                
                response = requests.get(page_url, headers=headers, timeout=10)
                response.raise_for_status()
                
                # Extract emails
                emails_found = email_regex.findall(response.text)
                all_emails.update(emails_found)
                
                # Small delay to be polite
                time.sleep(0.1)
                
            except Exception as e:
                continue  # Skip pages that can't be accessed
        
        # Convert to list
        web_email_results = list(all_emails)
        
        # Display results
        if web_email_results:
            result = f"Found {len(web_email_results)} unique email(s) from {len(all_urls)} page(s):\n\n" + "\n".join(web_email_results)
        else:
            result = f"No emails found on {len(all_urls)} pages of {url}"
            
        tab2_display.delete('1.0', END)
        tab2_display.insert(tk.END, result)
        
    except Exception as e:
        tab2_display.delete('1.0', END)
        tab2_display.insert(tk.END, f"An error occurred: {str(e)}")

def extract_from_multiple_urls():
    global web_email_results
    urls_text = entry.get('1.0', tk.END).strip()
    
    if not urls_text:
        messagebox.showerror("Error", "Please enter URLs first!")
        return
    
    # Extract URLs from text
    urls = url_regex.findall(urls_text)
    
    if not urls:
        messagebox.showerror("Error", "No valid URLs found in the text!")
        return

    # Remove duplicates while preserving order
    seen = set()
    unique_urls = []
    for u in urls:
        if u not in seen:
            seen.add(u)
            unique_urls.append(u)
    
    all_emails = set()
    failed_urls = []
    
    try:
        # Show loading message
        tab2_display.delete('1.0', END)
        tab2_display.insert(tk.END, f"Processing {len(unique_urls)} unique URLs... Please wait.")
        window.update()
        
        headers = {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) '
                          'AppleWebKit/537.36 (KHTML, like Gecko) '
                          'Chrome/91.0.4472.124 Safari/537.36'
        }
        
        for i, raw_url in enumerate(unique_urls):
            # Normalize URL (prepend https:// if missing)
            url = raw_url.strip()
            if not url.startswith(("http://", "https://")):
                url = "https://" + url
            
            try:
                tab2_display.delete('1.0', END)
                tab2_display.insert(tk.END, f"Processing URL {i+1} of {len(unique_urls)}: {url}\n\nFound {len(all_emails)} unique emails so far...")
                window.update()
                
                # Crawl the website to get all pages
                all_pages = crawl_website(url, max_pages=50)
                
                if not all_pages:
                    all_pages = [url]  # Fallback to just the provided URL if crawling fails
                
                for page_url in all_pages:
                    try:
                        response = requests.get(page_url, headers=headers, timeout=10)
                        response.raise_for_status()
                        
                        # Extract emails
                        emails_found = email_regex.findall(response.text)
                        all_emails.update(emails_found)
                        
                        # Small delay to be polite
                        time.sleep(0.1)
                        
                    except Exception as e:
                        continue  # Skip pages that can't be accessed
                
            except Exception as e:
                failed_urls.append(f"{url}: {str(e)}")
        
        # Convert to list
        web_email_results = list(all_emails)
        
        # Display results
        result = f"Processed {len(unique_urls)} unique URLs\n"
        result += f"Found {len(web_email_results)} unique email(s)\n"
        result += f"Failed to process {len(failed_urls)} URL(s)\n\n"
        
        if web_email_results:
            result += "Emails found:\n" + "\n".join(web_email_results) + "\n\n"
        
        if failed_urls:
            result += "Failed URLs:\n" + "\n".join(failed_urls)
            
        tab2_display.delete('1.0', END)
        tab2_display.insert(tk.END, result)
        
    except Exception as e:
        tab2_display.delete('1.0', END)
        tab2_display.insert(tk.END, f"An error occurred: {str(e)}")


# Configure tab1 (Text Extraction)
tab1.configure(padding=10)

# Header for tab1
header1 = Label(tab1, text="Text Extraction Tool", font=("Arial", 14, "bold"), 
                bg='#f0f0f0', fg='#2c3e50')
header1.grid(row=0, column=0, columnspan=2, pady=(0, 15))

instruction1 = Label(tab1, text="Paste text below to extract emails or phone numbers", 
                    font=("Arial", 10), bg='#f0f0f0', fg='#7f8c8d')
instruction1.grid(row=1, column=0, columnspan=2, pady=(0, 10))

entry1 = ScrolledText(tab1, height=10, wrap=WORD, font=("Arial", 10), 
                     bg='white', fg='#2c3e50', relief=tk.SOLID, bd=1)
entry1.grid(row=2, column=0, columnspan=2, padx=5, pady=5, sticky="nsew")

# Button frame for tab1
button_frame1 = Frame(tab1, bg='#f0f0f0')
button_frame1.grid(row=3, column=0, columnspan=2, pady=10)

button_1 = Button(button_frame1, text="Reset", command=clear_text, 
                 width=12, bg='#e74c3c', fg='white', font=("Arial", 10, "bold"),
                 relief=tk.RAISED, bd=2)
button_1.grid(row=0, column=0, padx=5, pady=5)

button_2 = Button(button_frame1, text="Extract Emails", command=extract_email, 
                 width=15, bg='#2ecc71', fg='white', font=("Arial", 10, "bold"),
                 relief=tk.RAISED, bd=2)
button_2.grid(row=0, column=1, padx=5, pady=5)

button_3 = Button(button_frame1, text="Extract Phone Numbers", command=extract_phonenumbers, 
                 width=18, bg='#3498db', fg='white', font=("Arial", 10, "bold"),
                 relief=tk.RAISED, bd=2)
button_3.grid(row=0, column=2, padx=5, pady=5)

button_4 = Button(button_frame1, text="Clear Results", command=clear_display_result,
                 width=12, bg='#f39c12', fg='white', font=("Arial", 10, "bold"),
                 relief=tk.RAISED, bd=2)
button_4.grid(row=0, column=3, padx=5, pady=5)

button_5 = Button(button_frame1, text="Export to Excel", command=export_to_excel_tab1,
                 width=15, bg='#9b59b6', fg='white', font=("Arial", 10, "bold"),
                 relief=tk.RAISED, bd=2)
button_5.grid(row=0, column=4, padx=5, pady=5)

# Results display for tab1
result_label1 = Label(tab1, text="Extraction Results:", font=("Arial", 11, "bold"), 
                     bg='#f0f0f0', fg='#2c3e50')
result_label1.grid(row=4, column=0, columnspan=2, pady=(15, 5), sticky="w")

tab1_display = ScrolledText(tab1, height=10, wrap=WORD, font=("Arial", 10), 
                           bg='#ecf0f1', fg='#2c3e50', relief=tk.SOLID, bd=1)
tab1_display.grid(row=5, column=0, columnspan=2, padx=5, pady=5, sticky="nsew")

# Configure tab2 (URL Extraction)
tab2.configure(padding=10)

# Header for tab2
header2 = Label(tab2, text="URL Extraction Tool", font=("Arial", 14, "bold"), 
                bg='#f0f0f0', fg='#2c3e50')
header2.grid(row=0, column=0, columnspan=2, pady=(0, 15))

instruction2 = Label(tab2, text="Enter a URL to extract emails or paste text containing URLs", 
                    font=("Arial", 10), bg='#f0f0f0', fg='#7f8c8d')
instruction2.grid(row=1, column=0, columnspan=2, pady=(0, 10))

entry = ScrolledText(tab2, height=5, wrap=WORD, font=("Arial", 10), 
                    bg='white', fg='#2c3e50', relief=tk.SOLID, bd=1)
entry.grid(row=2, column=0, columnspan=2, padx=5, pady=5, sticky="nsew")

# Button frame for tab2
button_frame2 = Frame(tab2, bg='#f0f0f0')
button_frame2.grid(row=3, column=0, columnspan=2, pady=10)

button1 = Button(button_frame2, text="Reset", command=clear_text_url, 
                width=12, bg='#e74c3c', fg='white', font=("Arial", 10, "bold"),
                relief=tk.RAISED, bd=2)
button1.grid(row=0, column=0, padx=5, pady=5)

button2 = Button(button_frame2, text="Extract URLs from Text", command=extract_urls, 
                width=20, bg='#3498db', fg='white', font=("Arial", 10, "bold"),
                relief=tk.RAISED, bd=2)
button2.grid(row=0, column=1, padx=5, pady=5)

button3 = Button(button_frame2, text="Extract Emails from URLs", command=extract_from_multiple_urls,
                width=20, bg='#e67e22', fg='white', font=("Arial", 10, "bold"),
                relief=tk.RAISED, bd=2)
button3.grid(row=0, column=2, padx=5, pady=5)

button4 = Button(button_frame2, text="Clear Results", command=clear_display_result_url,
                width=12, bg='#f39c12', fg='white', font=("Arial", 10, "bold"),
                relief=tk.RAISED, bd=2)
button4.grid(row=0, column=3, padx=5, pady=5)

button5 = Button(button_frame2, text="Export to Excel", command=export_to_excel_tab2,
                width=15, bg='#9b59b6', fg='white', font=("Arial", 10, "bold"),
                relief=tk.RAISED, bd=2)
button5.grid(row=0, column=4, padx=5, pady=5)

# Add a new button for single URL extraction with full site crawling
button6 = Button(button_frame2, text="Extract Emails from Entire Site", command=extractEmailsFromUrlText,
                width=22, bg='#27ae60', fg='white', font=("Arial", 10, "bold"),
                relief=tk.RAISED, bd=2)
button6.grid(row=1, column=0, columnspan=2, padx=5, pady=5)

# Results display for tab2
result_label2 = Label(tab2, text="Extraction Results:", font=("Arial", 11, "bold"), 
                     bg='#f0f0f0', fg='#2c3e50')
result_label2.grid(row=4, column=0, columnspan=2, pady=(15, 5), sticky="w")

tab2_display = ScrolledText(tab2, height=12, wrap=WORD, font=("Arial", 10), 
                           bg='#ecf0f1', fg='#2c3e50', relief=tk.SOLID, bd=1)
tab2_display.grid(row=5, column=0, columnspan=2, padx=5, pady=5, sticky="nsew")

# Configure tab3 (About)
tab3.configure(padding=20)

about_label = Label(tab3, text="Email and URL Extractor Tool", 
                   font=("Arial", 16, "bold"), bg='#f0f0f0', fg='#2c3e50')
about_label.pack(pady=(20, 10))

version_label = Label(tab3, text="Version 2.0", 
                     font=("Arial", 12), bg='#f0f0f0', fg='#7f8c8d')
version_label.pack(pady=(0, 20))

description_label = Label(tab3, 
                         text="This tool helps you extract:\n\n• Email addresses from text or web pages\n• Phone numbers from text\n• URLs from text\n\nSimply paste your content and click the appropriate extraction button.\n\nAll extraction results can be exported to Excel format.",
                         font=("Arial", 11), bg='#f0f0f0', fg='#2c3e50', justify=LEFT)
description_label.pack(pady=(0, 30))

author_label = Label(tab3, text="Created by Sk Yasin Bux", 
                    font=("Arial", 10, "italic"), bg='#f0f0f0', fg='#7f8c8d')
author_label.pack(pady=(20, 10))

# Configure grid weights for responsive layout
for i in range(2):
    tab1.columnconfigure(i, weight=1)
    tab1.rowconfigure(5, weight=1)
    tab2.columnconfigure(i, weight=1)
    tab2.rowconfigure(5, weight=1)

window.mainloop()