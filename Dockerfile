FROM python:3.11-slim

# Install Node.js and LibreOffice
RUN apt-get update && apt-get install -y \
    curl \
    libreoffice \
    && curl -fsSL https://deb.nodesource.com/setup_20.x | bash - \
    && apt-get install -y nodejs \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /app

# Install npm dependencies first (layer cache)
COPY package.json .
RUN npm install

# Copy app files
COPY . .

EXPOSE 5001

CMD ["python3", "app.py"]
