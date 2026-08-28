#!/bin/zsh

# go to the app directory
cd "$(dirname "$0")"

# activate venv if you use one (optional)
# source citation-script/bin/activate

# launch Streamlit
# "./citation-script/bin/python" -m streamlit run app.py
"./scriv_compile_env/bin/python3.13" -m streamlit run app.py