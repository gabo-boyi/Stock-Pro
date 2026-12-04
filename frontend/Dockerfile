# syntax=docker/dockerfile:1

FROM node:22-slim

WORKDIR /app

COPY package.json package-lock.json ./
RUN --mount=type=cache,target=/root/.npm npm ci

COPY vite.config.ts ./

# El proxy /api apunta a localhost:5176 (asume mismo host que el backend).
# En Docker el backend esta en otro contenedor -- se ajusta SOLO en la imagen,
# el vite.config.* real del host no se toca.
RUN sed -i "s/localhost:5176/quiebra-backend:5176/g" vite.config.*

# dist/ ya NO se arma en la imagen: se buildea en el host (npm run build:docker,
# sin tsc) y se monta como volumen de solo lectura (ver docker-compose.yml). Antes
# cada cambio de código forzaba reconstruir la imagen entera (COPY del código +
# tsc + vite build + export/unpack de capas ≈ 14 min); ahora el rebuild de imagen
# solo hace falta si cambian package.json o este Dockerfile.

EXPOSE 5173

CMD ["npx", "vite", "preview", "--port", "5173", "--host", "0.0.0.0"]
