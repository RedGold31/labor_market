FROM python:3.10

# 1. Устанавливаем системные зависимости для сборки Python пакетов
RUN apt-get update && apt-get install -y \
    wget \
    curl \
    gnupg \
    unzip \
    gcc \
    g++ \
    python3-dev \
    build-essential \
    libxml2-dev \
    libxslt1-dev \
    zlib1g-dev \
    libffi-dev \
    libssl-dev \
    --no-install-recommends

# 2. Устанавливаем Chromium (не Chrome!) и его драйвер
RUN apt-get install -y \
    chromium \
    chromium-driver \
    --no-install-recommends

# 3. Создаем симлинки для совместимости
RUN ln -s /usr/bin/chromium /usr/bin/google-chrome && \
    ln -s /usr/bin/chromedriver /usr/local/bin/chromedriver

WORKDIR /app

# 4. Копируем зависимости
COPY requirements.txt .

# 5. Сначала устанавливаем базовые пакеты по отдельности
RUN pip install --no-cache-dir --upgrade pip && \
    pip install --no-cache-dir wheel && \
    pip install --no-cache-dir setuptools

# 6. Устанавливаем numpy отдельно (ключевая зависимость)
RUN pip install --no-cache-dir numpy==1.24.3

# 7. Устанавливаем pandas (после numpy)
RUN pip install --no-cache-dir pandas==1.5.3

# 8. Устанавливаем остальные зависимости
RUN pip install --no-cache-dir \
    streamlit==1.28.0 \
    requests==2.31.0 \
    plotly==5.18.0 \
    selenium==4.15.2 \
    openpyxl==3.1.2 \
    lxml==4.9.3 \
    urllib3==2.0.7

# 9. Копируем приложение
COPY app.py .

EXPOSE 8501

CMD ["streamlit", "run", "app.py", "--server.port=8501", "--server.address=0.0.0.0"]