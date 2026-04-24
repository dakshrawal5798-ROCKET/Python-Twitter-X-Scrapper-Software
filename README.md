# Twitter/X Multi-Account Cyber Intelligence Report Generator

## Project Overview

This project is a Python-based report generation tool that collects recent public posts from multiple selected X/Twitter accounts related to cybersecurity, dark web monitoring, and threat intelligence. After collecting the data, it generates a structured Microsoft Word report in `.docx` format.

The main purpose of this project is to simplify the monitoring of multiple intelligence-focused accounts and present their posts in a clean, account-wise document that can be reviewed, stored, or used for academic and analytical purposes.

## Objective

The objective of this project is to automate the collection and organization of publicly available cyber intelligence posts from multiple X/Twitter accounts into a single readable Word document. It is designed to save time, reduce manual effort, and provide a practical example of Python-based scraping and report generation.

## Key Features

- Reads account handles from a local text file such as `User_DW.txt`
- Scrapes recent public posts from multiple accounts
- Groups tweets account-wise in the final report
- Includes full tweet text without unnecessary truncation
- Adds tweet timestamp and original X/Twitter link
- Includes media links and external links found in tweets
- Generates output as a `.docx` file
- Shows simple terminal progress while running
- Keeps advanced options like media embedding and link previews optional
- Removes unnecessary features such as email sending and scheduling

## Project Structure

```text
Daksh Project/
├── project.py
├── User_DW.txt
├── requirements.txt
└── README.md
```

## Technologies and Libraries Used

- Python
- `requests`
- `feedparser`
- `pandas`
- `beautifulsoup4`
- `python-docx`
- `nitter-scraper` (optional fallback based on Python version support)

## Input

The project takes account usernames from a text file named `User_DW.txt`. Each account should be written on a separate line. Example:

```text
@DarkWebInformer
@DailyDarkWeb
@Mandiant
```

## Output

The program generates a Microsoft Word document in `.docx` format. The report contains:

- Report title
- Date and time of generation
- Total number of accounts processed
- Total number of tweets collected
- Account-wise grouped tweet entries
- Timestamp for each tweet
- Original tweet link
- Full tweet text
- Media links
- External links

## How It Works

The script first loads the account handles from the input text file. It then scrapes recent public tweets for each account. After collecting the tweet data, it organizes the content into a tabular report-like structure inside a Word document. The final report is saved automatically in the project folder, usually with a date-based filename.

To make the project simpler and more practical, unnecessary features such as scheduling and email delivery were removed. The script is intended to run once and generate the report directly.

## Installation

Install the required dependencies using:

```powershell
pip install -r requirements.txt
```

## Usage

Basic run:

```powershell
python project.py
```

Run with demo output:

```powershell
python project.py --demo
```

Run with embedded media:

```powershell
python project.py --embed-media
```

Run with link previews:

```powershell
python project.py --fetch-link-previews
```

## Example Terminal Flow

```text
Loading accounts...
Starting scrape for 5 account(s)...
Scraping @DarkWebInformer...
Collected 20 tweet(s) from @DarkWebInformer
Building DOCX report...
Report created: C:\Users\mohit\Daksh Project\User_DW_2026-04-24.docx
```

## Practical File Description

This project can be described as a Python mini project that demonstrates real-world use of file handling, web data collection, text processing, and document generation. It is useful for students because it combines automation with report formatting and shows how Python can be used in cybersecurity-related monitoring tasks.

The project reads account names from a file, processes publicly available tweet data, and creates a clean report that can be reviewed later. Because the output is generated in Word format, it becomes easy to maintain documentation and present findings in a formal way.

## Advantages

- Saves manual effort in checking multiple accounts one by one
- Produces a readable and organized document automatically
- Simple command-based execution
- Useful for educational, analytical, and monitoring purposes
- Easy to modify and extend

## Limitations

- Depends on public data availability
- Output quality depends on accessible tweet content and links
- Embedded media and previews can make execution slower
- Platform structure changes may affect scraping behavior

## Ethical and Usage Note

This project is intended only for collecting publicly available information. It should be used ethically and in compliance with platform rules, local laws, and academic guidelines. It is not meant for misuse, unauthorized access, or privacy-violating activity.

## Future Scope

- Export reports in PDF format
- Add filtering by keyword or date range
- Improve formatting and styling of the generated document
- Add summary statistics and analytics
- Support more configurable report templates

## Conclusion

This project is a useful example of how Python can automate the collection and organization of cyber intelligence data from multiple public sources. By generating a structured DOCX report, it turns scattered social media updates into a single consolidated document. The project is simple, practical, and suitable for both learning purposes and academic project documentation.
