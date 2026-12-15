FROM nginx:alpine

# Copy the static website to Nginx's web root
COPY index.html /usr/share/nginx/html/index.html

# Generate config.js from GOOGLE_CLIENT_ID env var on container start
RUN printf '#!/bin/sh\nprintf "window.ENV = { GOOGLE_CLIENT_ID: \\"%s\\" };\\n" "${GOOGLE_CLIENT_ID:-}" > /usr/share/nginx/html/config.js\n' > /docker-entrypoint.d/40-env-config.sh && \
    chmod +x /docker-entrypoint.d/40-env-config.sh

EXPOSE 80

CMD ["nginx", "-g", "daemon off;"]
