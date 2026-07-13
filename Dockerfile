FROM node:20-slim

# libreoffice-calc (not the full libreoffice suite) is sufficient for
# headless .xls -> .xlsx conversion and keeps the image much smaller.
RUN apt-get update && \
    apt-get install -y --no-install-recommends libreoffice-calc && \
    rm -rf /var/lib/apt/lists/*

WORKDIR /app

COPY package*.json ./
RUN npm install --omit=dev

COPY . .
RUN mkdir -p uploads outputs

ENV PORT=5000
EXPOSE 5000

CMD ["node", "server.js"]
