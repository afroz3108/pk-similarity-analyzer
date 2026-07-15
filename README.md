# PK Similarity Analyzer — Web App

Yeh tumhara original Colab script hai, bas ab web app (Streamlit) ke roop mein — link kholke kahi se bhi (laptop/mobile) use kar sakte ho. Analysis logic (correlation, proportionality factor, graphs, Compare_All_Analytes) bilkul same rakha hai, kuch change nahi kiya.

## Files
- `app.py` — the web app
- `requirements.txt` — packages needed

## Option A: Free public link (recommended, no PC needed after setup)

1. GitHub par free account banao (agar nahi hai): https://github.com/signup
2. Ek naya repository banao (e.g. `pk-similarity-analyzer`), aur `app.py` + `requirements.txt` dono files usme upload kar do (GitHub website par "Add file → Upload files" se, bina coding).
3. https://share.streamlit.io par jao, GitHub se sign in karo (free hai).
4. "New app" → apna repo select karo → main file `app.py` daalo → Deploy dabao.
5. 2-3 minute mein tumhe ek public link mil jayega (jaise `https://pk-similarity-analyzer.streamlit.app`) jo kisi bhi computer/mobile ke browser mein khulega — bas usi link ko bookmark kar lena.

Isके baad tumhe kabhi bhi VS Code ya Python chalane ki zaroorat nahi — sirf link open karo, Excel file upload karo, "Run Analysis" dabao, result download karo.

## Option B: Run on your own computer (VS Code / Python already installed)

```bash
pip install -r requirements.txt
streamlit run app.py
```

Isse browser mein `http://localhost:8501` par app khul jayega. Ye sirf tumhare computer par chalega (link doosron ke saath share nahi hoga) — public link ke liye Option A follow karo.

## How to use
1. App khulte hi Excel file upload karo (columns: Analyte, SubjectID, Time/Timepoint, Concentration).
2. Sidebar mein correlation threshold adjust kar sakte ho (default 0.99, jaisa original script mein tha).
3. "Run Analysis" dabao.
4. Neeche preview table aayegi, aur "Download Excel Report" button se poora multi-sheet Excel (Summary + per-analyte graph sheets + Compare_All_Analytes) download ho jayega — bilkul jaisa Colab wala output tha.
