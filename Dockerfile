# INSS Snelskakelaar — static site served by nginx.
# The whole app is client-side; nginx just serves the files.
FROM nginx:alpine

# Replace the default server block (disables caching so a git pull +
# rebuild always serves the latest assets).
COPY nginx.conf /etc/nginx/conf.d/default.conf

# Copy ONLY the app assets — never the real data in Examples/ or git/docker
# metadata. Keep this list in sync when adding new static files.
WORKDIR /usr/share/nginx/html
COPY index.html styles.css app.js convert.js favicon.svg ./
COPY vendor/ ./vendor/
COPY samples/ ./samples/

EXPOSE 80
