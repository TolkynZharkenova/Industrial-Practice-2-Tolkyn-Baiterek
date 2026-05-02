FROM eclipse-temurin:17-jdk

WORKDIR /app
COPY . .

# install maven
RUN apt-get update && apt-get install -y maven

RUN mvn package -DskipTests

CMD ["java","-jar","target/vertica-api-1.0.0.jar"]
