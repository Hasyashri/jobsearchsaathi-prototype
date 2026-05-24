# JobSearchSaathi Submit-Ready MVP v5 CONTEXT

A simple career-readiness checker for newcomers, new graduates, career changers, and job seekers.

The app answers four practical questions:

1. Am I ready to apply?
2. What is the main gap?
3. Why is that the gap?
4. What should I do next?

## What is new in v5

- Detects candidate situation:
  - International experience but no Canadian/local proof
  - New grad / limited work experience
  - Career changer
  - Canadian/local experience visible
- Shows different action recommendations based on the situation:
  - Skill gap -> certifications, diplomas, micro-credentials
  - International experience/no Canadian proof -> local volunteer and employment-service pathways
  - New grad/no experience -> internships, student jobs, volunteer roles
  - Career changer -> bridge roles and portfolio/project proof
  - Apply-ready/resume gap -> resume improvement resources
- Adds a local feedback form saved to `data/feedback.csv`

## Run

```powershell
cd jobsearchsaathi_submit_ready_mvp
python -m pip install -r requirements.txt
python -m streamlit run streamlit_app.py
```

## Important note

The opportunity links are live search/source pages. The app does not claim that every opportunity is currently open or that the user is eligible. Users should check date, location, eligibility, fees, and availability before applying.

## Live feedback collection

This version includes a visible Google Form feedback button:

https://forms.gle/nxQsaEc1t8RAvwyb8

Use the Google Form for real users testing the deployed Streamlit app because local CSV files on cloud deployments may reset after app restarts. The app still keeps the local in-app feedback form for demo and offline testing.

Recommended tester flow:
1. Open the prototype.
2. Paste a resume and target job description.
3. Review the decision: apply-ready, skill gap, experience/proof gap, local proof gap, or resume optimization gap.
4. Click “Share 1-minute feedback”.
5. Submit one written answer and quick ratings in Google Forms.
