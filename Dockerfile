# Nodstep with the Microsoft Teams chat channel added.
#
# Builds the channel from this folder, then adds it to a Nodstep image that
# is already built (by default the image "nodstep", as Nodstep's own
# docker-compose.yml names it):
#
#   docker build -t nodstep-msteams --build-arg BASE=nodstep .
#
# See README.md, "Adding it to Nodstep".
ARG BASE=nodstep

FROM node:22-alpine AS build
WORKDIR /src
COPY package.json package-lock.json ./
RUN npm ci --no-audit --no-fund
COPY tsconfig.json channel.json ./
COPY src ./src
RUN npm run build

FROM ${BASE}
USER root
# Nodstep loads a package only if root owns it and nobody else can change it.
COPY --from=build /src/channel.json /src/dist/channel.js /app/channels/msteams/
RUN chown -R root:root /app/channels && chmod -R go-w /app/channels
USER node
