FROM node:22-slim
ENV NODE_ENV=production OFFICE_HOST=0.0.0.0 OFFICE_PORT=4100 OFFICE_FILES=/data/files OFFICE_RECORD=/record
WORKDIR /app
COPY package.json THIRD-PARTY-LICENCES.txt ./
COPY node_modules ./node_modules
COPY server ./server
RUN chmod -R a+rX /app && install -d -o node -g node /data /data/files /record /secrets
USER node
EXPOSE 4100
HEALTHCHECK --interval=5s --timeout=3s --start-period=60s --retries=5 CMD ["node", "-e", "fetch('http://127.0.0.1:' + process.env.OFFICE_PORT + '/health').then((answer) => process.exit(answer.ok ? 0 : 1), () => process.exit(1))"]
CMD ["node", "server/serve.js"]
