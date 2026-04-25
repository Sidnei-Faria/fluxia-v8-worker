FROM node:22-bookworm-slim

WORKDIR /app

COPY package*.json ./
RUN npm install && npx playwright install --with-deps chromium

COPY src ./src

ENV PLAYWRIGHT_HEADLESS=true
ENV STORAGE_DIR=/app/storage

EXPOSE 3018

CMD ["npm", "start"]
