FROM python:3.10-slim

RUN apt-get update \
    && apt-get install -y --no-install-recommends git build-essential mecab libmecab-dev \
    && rm -rf /var/lib/apt/lists/*

RUN pip install --no-cache-dir --upgrade pip \
    && pip install --no-cache-dir torch==2.4.1 torchaudio==2.4.1

# TODO: pin MeloTTS to a verified commit (git+https://...MeloTTS.git@<sha>); currently tracks the default branch.
RUN pip install --no-cache-dir git+https://github.com/myshell-ai/MeloTTS.git \
    && python -m unidic download

# Pre-download the Korean model into the image.
RUN python -c "from melo.api import TTS; TTS(language='KR', device='cpu')"

WORKDIR /app
COPY requirements.txt /app/requirements.txt
RUN pip install --no-cache-dir -r requirements.txt
COPY server.py /app/server.py

EXPOSE 8000
CMD ["uvicorn", "server:app", "--host", "0.0.0.0", "--port", "8000"]
