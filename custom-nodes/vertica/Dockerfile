FROM eclipse-temurin:17-jdk-jammy

# system deps for native modules
RUN apt-get update && apt-get install -y \
    curl \
    python3 \
    make \
    g++ \
    && rm -rf /var/lib/apt/lists/*

# install Node.js 20 (required by n8n deps)
RUN curl -fsSL https://deb.nodesource.com/setup_20.x | bash - && \
    apt-get install -y nodejs

# install n8n
RUN npm install -g n8n

# JDBC driver
RUN mkdir -p /opt/jdbc
COPY vertica-jdbc.jar /opt/jdbc/vertica-jdbc.jar
ENV CLASSPATH=/opt/jdbc/vertica-jdbc.jar

# custom nodes
COPY custom-nodes /root/.n8n/custom
WORKDIR /root/.n8n/custom
RUN npm install && npm run build

EXPOSE 5678

CMD ["n8n"]
