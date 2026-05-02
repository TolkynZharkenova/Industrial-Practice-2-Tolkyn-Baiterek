FROM node:22-alpine AS builder

WORKDIR /app

COPY package*.json tsconfig.json ./
COPY nodes ./nodes
COPY credentials ./credentials
COPY icons ./icons
COPY scripts ./scripts

RUN npm ci
RUN npm run build
RUN npm pack

FROM n8nio/n8n:latest

USER root

COPY --from=builder /app/n8n-nodes-1c-0.1.0.tgz /tmp/n8n-nodes-1c.tgz

RUN mkdir -p /opt/n8n-custom \
  && cd /opt/n8n-custom \
  && npm init -y \
  && npm install /tmp/n8n-nodes-1c.tgz \
  && chown -R node:node /opt/n8n-custom

USER node
