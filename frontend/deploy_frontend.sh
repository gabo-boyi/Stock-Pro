#!/bin/bash
# Deploy del frontend: buildea dist/ en el host (sin tsc, ver package.json
# build:docker). Ya NO corre en contenedor propio -- dist/ se sirve como archivos
# estáticos directo desde el Caddy compartido (~/proxy, bloque quiebra-stg en el
# Caddyfile), que lee el directorio en cada request. No hace falta reiniciar nada:
# apenas termina el build, la próxima carga de la página ya sirve lo nuevo.
set -e

cd "$(dirname "$0")"

# node/npm vienen de nvm en este host, no están en el PATH por default.
if ! command -v npm >/dev/null 2>&1; then
    source "$HOME/.nvm/nvm.sh"
    nvm use default >/dev/null
fi

echo "🏗️  Compilando frontend (vite build, sin tsc)..."
npm run build:docker

echo "✅ Listo: dist/ actualizado, ya está sirviendo en quiebra-stg.ati.com.bo"
