# E-Surat SMP Negeri 4 Majenang — image statis (nginx)
# Build:  docker build -t e-surat .
# Jalankan: docker run -d -p 8080:80 --name e-surat e-surat
FROM nginx:alpine
COPY index.html /usr/share/nginx/html/index.html
EXPOSE 80
