# n8n hardened-alpine imajinda apk yok. ffmpeg gibi python'u da temiz alpine'dan
# kopyalariz (ayni alpine 3.22 -> musl ABI uyumlu). openpyxl site-packages'a girer.
FROM alpine:3.22 AS py-src
RUN apk add --no-cache python3 py3-pip \
 && python3 -m pip install --no-cache-dir --break-system-packages openpyxl \
 && PYV=$(python3 -c 'import sys;print("python%d.%d"%sys.version_info[:2])') \
 && mkdir -p /collect/lib /collect/bin \
 && cp -a /usr/lib/${PYV} /collect/lib/ \
 && cp -aL /usr/bin/python3 /collect/bin/python3 \
 && cp -aL /usr/lib/libpython3*.so* /collect/lib/ 2>/dev/null || true

FROM n8n-ffmpeg:latest
USER root
# python prefix /usr beklediginden stdlib /usr/lib, binary /usr/bin'e gider
COPY --from=py-src /collect/lib/ /usr/lib/
COPY --from=py-src /collect/bin/ /usr/bin/
USER node
