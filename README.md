# DMA AI Student Performance Analyzer

A Python + Streamlit school AI project that reduces teacher work by using one Excel/CSV marks upload to generate:

- Student performance analysis
- AI report card remarks
- Parent messages
- Improvement action plans
- Topper and weak-student identification
- Class analytics chart
- Full Excel report
- Combined personalized PDF report cards
- Separate individual student report card PDFs in ZIP format

## Required Excel/CSV Columns

Minimum columns:

```text
Student Name, Class, Maths, Science, English, Attendance
```

You can add more subject columns such as Marathi, Hindi, EVS, Social Science, Computer, etc. The app automatically detects numeric subject columns.

Optional columns:

```text
Roll No, Section, Attendance
```

## How to Run Without VS Code

1. Extract this ZIP folder.
2. Open the folder.
3. Click the address bar, type `cmd`, and press Enter.
4. Install requirements:

```bash
pip install -r requirements.txt
```

5. Run the app:

```bash
streamlit run app.py
```

6. Open the browser link shown in the terminal:

```text
http://localhost:8501
```

## Render Deployment

Upload this folder to GitHub, then deploy on Render as a Web Service.

Build Command:

```bash
pip install -r requirements.txt
```

Start Command:

```bash
streamlit run app.py --server.port=$PORT --server.address=0.0.0.0
```

## Demo Flow for Principal

1. Upload one student marks Excel file.
2. Click **Generate AI Reports**.
3. Show class average, toppers, weak students, and subject chart.
4. Download Excel report.
5. Download personalized PDF report card for each student.
6. Explain that teacher work is reduced from many hours to a few minutes.

## Created By

Mrs. Pallavi Dhote
