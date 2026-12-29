FROM node:22-alpine
WORKDIR /app
COPY package.json index.js ./
COPY lib ./lib
RUN chown -R node:node /app
USER node
ENV NODE_ENV=production
ENTRYPOINT ["node", "index.js"]
