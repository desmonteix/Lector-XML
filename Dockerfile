FROM python:3.12-slim-bookworm

# libarchive-tools trae bsdtar, que lee ZIP, RAR (4 y 5) y 7z. El servicio solo lee a memoria (-O), sin extraer a disco.
RUN apt-get update \
    && apt-get install -y --no-install-recommends libarchive-tools \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt
COPY lector_xml.py generar_listado.py servicio.py ./

# UTF-8 para que bsdtar liste bien los nombres con tildes o ñ.
ENV PYTHONDONTWRITEBYTECODE=1 PYTHONUNBUFFERED=1 LANG=C.UTF-8 LC_ALL=C.UTF-8
USER nobody
EXPOSE 8080
HEALTHCHECK --interval=60s --timeout=5s CMD ["python", "-c", "import urllib.request; urllib.request.urlopen('http://127.0.0.1:8080/salud', timeout=3)"]
CMD ["python", "servicio.py"]
