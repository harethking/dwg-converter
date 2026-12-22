# خادم تحويل ZIGRAX CAD: ‏DWG بمكتبة LibreDWG، و Word وPowerPoint وExcel بـ LibreOffice، و PDF إلى Word بـ pdf.js

# ---------- 1) بناء LibreDWG 0.13.3 من المصدر الرسمي ----------
FROM ubuntu:24.04 AS dwg
RUN apt-get update \
 && apt-get install -y --no-install-recommends build-essential curl ca-certificates xz-utils python3 \
 && rm -rf /var/lib/apt/lists/*
RUN curl -fsSL -o /tmp/libredwg.tar.xz https://github.com/LibreDWG/libredwg/releases/download/0.13.3/libredwg-0.13.3.tar.xz \
 && echo "83f1f6e78a744777a481ff4520e4cef3f8ac4b2c1c25671077ca12fe81e8816e  /tmp/libredwg.tar.xz" | sha256sum -c - \
 && mkdir -p /tmp/src && tar -xJf /tmp/libredwg.tar.xz -C /tmp/src --strip-components=1 \
 && cd /tmp/src \
 && ./configure --disable-bindings --disable-werror --disable-shared --prefix=/usr/local \
 && make -j2 -C src && make -j2 -C programs dwg2dxf \
 && install -s programs/dwg2dxf /usr/local/bin/dwg2dxf

# ---------- 2) مكتبات Node ----------
FROM node:20-bookworm-slim AS node
WORKDIR /app
COPY package.json package-lock.json ./
RUN npm ci --omit=dev --omit=optional --ignore-scripts --no-audit --no-fund

# ---------- 3) الصورة النهائية ----------
FROM ubuntu:24.04
RUN apt-get update \
 && apt-get install -y --no-install-recommends ca-certificates fontconfig libstdc++6 \
      libreoffice-writer-nogui libreoffice-impress-nogui libreoffice-calc-nogui \
      fonts-noto-core fonts-hosny-amiri fonts-liberation fonts-crosextra-carlito fonts-crosextra-caladea \
 && rm -rf /var/lib/apt/lists/* /usr/share/doc /usr/share/man
COPY --from=node /usr/local/bin/node /usr/local/bin/node
COPY --from=dwg /usr/local/bin/dwg2dxf /usr/local/bin/dwg2dxf
COPY fonts.conf /etc/fonts/local.conf
WORKDIR /app
COPY --from=node /app/node_modules ./node_modules
COPY package.json server.js ./
COPY lib ./lib
COPY lo-profile.xcu /opt/lo-profile/user/registrymodifications.xcu
ENV NODE_ENV=production PORT=3000 LO_PROFILE=/opt/lo-profile
# أول تشغيل لـ LibreOffice بطيء لأنه يجهّز ملفاته، فنسويه هنا مرة وحدة وقت البناء. وإذا أداة ما تشتغل يفشل البناء بدل ما يفشل التحويل
RUN useradd -r -u 10001 app && fc-cache -f \
 && printf 'ZIGRAX' > /tmp/warm.txt \
 && soffice -env:UserInstallation=file:///opt/lo-profile --headless --convert-to pdf --outdir /tmp /tmp/warm.txt \
 && test -s /tmp/warm.pdf && node lib/pdf2docx-cli.js /tmp/warm.pdf /tmp/warm.docx 2>/dev/null && test -s /tmp/warm.docx \
 && dwg2dxf --version && rm -rf /tmp/* && chown -R app /opt/lo-profile
USER app
EXPOSE 3000
CMD ["node", "server.js"]
