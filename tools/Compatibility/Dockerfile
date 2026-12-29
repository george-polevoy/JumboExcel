FROM python:3.13-slim-bookworm AS calc
RUN sed -i 's|http://deb.debian.org|https://deb.debian.org|g' /etc/apt/sources.list.d/debian.sources && apt-get -o Acquire::Retries=2 update -qq && DEBIAN_FRONTEND=noninteractive apt-get install -y --no-install-recommends libreoffice-calc-nogui gnumeric python3-openpyxl python3-uno fonts-liberation && apt-get clean
ENV HOME=/tmp
USER 65534:65534

# Debian 12 ships Gnumeric 1.12.55. Reading cells without an explicit address
# requires the fix for GNOME/gnumeric#804 in 1.12.60.
FROM calc AS builder
USER root
RUN DEBIAN_FRONTEND=noninteractive apt-get install -y --no-install-recommends \
    build-essential pkg-config intltool libgoffice-0.10-dev libxml2-dev libgsf-1-dev \
    libgtk-3-dev libxslt1-dev libglib2.0-dev gettext xz-utils ca-certificates \
    libbz2-dev zlib1g-dev bison flex libxml2-utils itstool libxml-parser-perl
WORKDIR /src
ADD --checksum=sha256:01154338cbffac172fc53338ebb9d527c821ffc21985a2ccfa84923ee6b761c5 https://download.gnome.org/sources/goffice/0.10/goffice-0.10.60.tar.xz goffice.tar.xz
ADD --checksum=sha256:bb02feb286062805564438534e1fea459f97cebac8a090b1a7e47ca251e07467 https://download.gnome.org/sources/gnumeric/1.12/gnumeric-1.12.60.tar.xz gnumeric.tar.xz
ENV PATH="/opt/gnu/bin:$PATH" PKG_CONFIG_PATH=/opt/gnu/lib/pkgconfig LD_LIBRARY_PATH=/opt/gnu/lib
RUN tar xf goffice.tar.xz && cd goffice-0.10.60 && \
    ./configure --prefix=/opt/gnu --without-introspection --disable-static CFLAGS=-O1 && make -j3 && make install
# Gnumeric 1.12.60's itstoolwrapper uses the same gnumeric-tmp.xml for all
# help translations. ssconvert needs no translated help, including at install time.
RUN tar xf gnumeric.tar.xz && cd gnumeric-1.12.60 && \
    ./configure --prefix=/opt/gnu --without-python --without-introspection --disable-static CFLAGS=-O1 && \
    make -j3 HELP_LINGUAS= && make HELP_LINGUAS= install

FROM calc
COPY --from=builder /opt/gnu /opt/gnu
ENV PATH="/opt/gnu/bin:$PATH" LD_LIBRARY_PATH=/opt/gnu/lib
RUN ssconvert --version && soffice --version
ENTRYPOINT ["/usr/bin/python3", "-B", "/tools/check.py", "/output"]
