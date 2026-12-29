FROM python:3.13-slim-bookworm
RUN sed -i 's|http://deb.debian.org|https://deb.debian.org|g' /etc/apt/sources.list.d/debian.sources && \
    apt-get update -qq && apt-get install -y --no-install-recommends librsvg2-bin fonts-dejavu-core && apt-get clean
COPY charts.py /charts.py
WORKDIR /docs
ENTRYPOINT ["python", "/charts.py"]
