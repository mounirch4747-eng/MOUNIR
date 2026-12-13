# Dockerfile minimaliste pour Coolify & Docker (Node 22, zéro compilation native)
FROM node:22-slim
WORKDIR /app

# curl pour le healthcheck
RUN apt-get update \
 && apt-get install -y --no-install-recommends curl \
 && rm -rf /var/lib/apt/lists/*

# Dépendances applicatives (exceljs, pdfkit, unpdf, pg)
COPY package.json package-lock.json /app/
RUN npm ci --no-audit --no-fund --omit=dev

# Code applicatif
COPY server.mjs /app/server.mjs
COPY index.html /app/index.html

ENV NODE_NO_WARNINGS=1 PORT=3000 DATA_DIR=/data

# Validation syntaxique au build
RUN node --check /app/server.mjs

VOLUME /data
EXPOSE 3000

HEALTHCHECK --interval=30s --timeout=5s --start-period=15s \
  CMD curl -fs http://localhost:3000/health || exit 1

CMD ["node", "/app/server.mjs"]
