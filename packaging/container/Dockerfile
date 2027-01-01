FROM node:26.15.1-slim@sha256:a74d637856659a6f5bb7e8e815a0c9c0be1901711ae0d0279c1e8a53e8d0c27e
ENV NODE_ENV=production OFFICE_HOST=0.0.0.0 OFFICE_PORT=4100 OFFICE_FILES=/data/files OFFICE_RECORD=/record
WORKDIR /app
COPY package.json THIRD-PARTY-LICENCES.txt ./
COPY node_modules ./node_modules
COPY server ./server
RUN chmod -R a+rX /app && install -d -o node -g node /data /data/files /record /secrets /worker
USER node
EXPOSE 4100
HEALTHCHECK --interval=5s --timeout=3s --start-period=60s --retries=5 CMD ["node", "-e", "fetch('http://127.0.0.1:' + process.env.OFFICE_PORT + '/health').then((answer) => process.exit(answer.ok ? 0 : 1), () => process.exit(1))"]
CMD ["node", "server/serve.js"]
