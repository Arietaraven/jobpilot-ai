# JobPilot AI

**End-to-end job matching, AI prep packet generator, and application pipeline tracker** built with **n8n**, **Google Gemini**, **Google Apps Script**, **Google Sheets**, **Google Docs**, **Google Drive**, and **Zapier**.

JobPilot AI automates the entire job application workflow—from capturing a job listing in one click via a browser bookmarklet to scoring role fit against a resume, generating tailored cover letters, resume bullets, and interview prep PDFs, tracking recruiter replies in Gmail, and rendering an executive analytics dashboard.

---

## Architecture Flow

```text
Browser Bookmarklet (POST job_url + page_text)
        │
        ▼
n8n Webhook ──► Google Sheets Lookup (Deduplication) ──► If New URL
                                                              │
                                                              ▼
                                                  HTTP Request (Fallback)
                                                              │
                                                              ▼
                                            Google Gemini LLM (Structured JSON)
                                              • Match Score (0–100)
                                              • Missing Skills & Resume Bullets
                                              • Tailored Cover Letter & Q&A
                                              • Salary, Work Mode & Location
                                                              │
                                                              ▼
                                            Google Sheets (JobPilot AI Tracker)
                                                              │
                    ┌─────────────────────────────────────────┴─────────────────────────────────────────┐
                    ▼                                                                                   ▼
     Google Apps Script (Module 2)                                                      Zapier Downstream Automation
       • Creates Company/Role Drive Folder                                                • Filters Status = "Packet Ready"
       • Populates Google Docs Template                                                   • Creates Gmail Application Draft
       • Exports Tailored Prep PDF                                                        • Schedules Calendar Follow-Up
       • Recovers Stuck Rows & Syncs Gmail Replies
       • Builds Executive Analytics Dashboard
