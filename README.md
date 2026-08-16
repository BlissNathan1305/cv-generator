# Professional CV & Resume Generator (Streamlit)

A standard, ATS-friendly interactive CV and resume generator built with Python and Streamlit. It offers live visual previews and one-click exports to both **Word (.docx)** and **PDF (.pdf)** formats.

## Features
- 📋 **Intuitive Form Inputs**: Structured sections for Personal details, Professional Summary, Dynamic Experience listings, Education, Projects, Skills, and Certifications.
- ➕ **Dynamic Section Management**: Add or remove multiple jobs, degrees, projects, and certifications with ease.
- 👁️ **Live Visual Preview**: Instant formatted view corresponding to standard modern resume layouts.
- 📄 **DOCX Export**: Clean Word document formatted with standard heading styles, bullets, and margins.
- 📑 **PDF Export**: Vector-quality PDF output created with ReportLab with precise typography and column alignment.
- 🚀 **Streamlit Cloud Ready**: Contains standard `requirements.txt` ready for immediate deployment on Streamlit Community Cloud.

## Running Locally

1. Navigate to the project directory:
```bash
cd cv-generator
```

2. Run the Streamlit application:
```bash
streamlit run app.py
```

3. Open your browser at `http://localhost:8501`.

## Deploying to Streamlit Cloud
Since your Streamlit account is already active:
1. Push this folder to a GitHub repository.
2. Go to [share.streamlit.io](https://share.streamlit.io).
3. Select your repository, branch (`main`), and set the main file path to `app.py`.
4. Click **Deploy**.
