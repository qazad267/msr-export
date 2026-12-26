FROM python:3.12-slim
WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt
COPY engine.py app.py report.py ai.py diag.py ./
COPY .streamlit ./.streamlit
EXPOSE 8501
# Inside a container the app must listen on all interfaces; restrict access at the network / proxy level.
CMD ["python", "-m", "streamlit", "run", "app.py", "--server.address=0.0.0.0"]
