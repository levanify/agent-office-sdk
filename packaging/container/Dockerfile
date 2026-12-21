FROM oven/bun:1.5.0@sha256:01967713f1169462f5d7a800801b3371a1061262bb44b9425a9049cee5d8eed8
ENV PATH=/usr/local/sbin:/usr/local/bin:/usr/sbin:/usr/bin:/sbin:/bin NODE_ENV=production OFFICE_HOST=0.0.0.0 OFFICE_PORT=4100 OFFICE_FILES=/data/files OFFICE_RECORD=/record
WORKDIR /app
COPY package.json THIRD-PARTY-LICENCES.txt ./
COPY node_modules ./node_modules
COPY server ./server
RUN --mount=type=bind,source=compile-server.mjs,target=/tmp/compile-server.mjs bun --no-env-file --no-install /tmp/compile-server.mjs && rm server/serve.js
RUN chmod -R a+rX /app && install -d -o bun -g bun /data /data/files /record /secrets /worker
USER bun
EXPOSE 4100
HEALTHCHECK --interval=5s --timeout=3s --start-period=60s --retries=5 CMD ["bun", "--no-env-file", "--no-install", "-e", "fetch('http://127.0.0.1:' + process.env.OFFICE_PORT + '/health').then((answer) => process.exit(answer.ok ? 0 : 1), () => process.exit(1))"]
CMD ["/app/office-server"]
