# Prescription Capture website (Streamlit)

## Put it online
1. On GitHub, create a **private** repository.
2. Upload everything in this folder, keeping `.streamlit/config.toml` in its folder.
   Never upload patient files (`.xlsx`, `.csv`).
3. Go to https://share.streamlit.io, create an app, choose the repository and set the main file to `app.py`.
4. In **Advanced settings > Secrets**, add: `password = "choose-a-strong-password"`
5. Deploy.

## Run on your own PC
Create `.streamlit/secrets.toml` with the same password line, then:

    pip install -r requirements.txt
    streamlit run app.py

## Master Excel
The server does not keep files. Upload your last master in the *Master Excel* page,
add the new day(s), then download it and keep it for next time.
