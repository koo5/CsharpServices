FROM mcr.microsoft.com/dotnet/sdk:8.0.426@sha256:738f72aff955d5c5690e06b6fc8ecd1b90ead564099a257ac528ff720b8da85f AS test
WORKDIR /App

# Restore separately so source-only edits reuse the dependency layer.
COPY WebApplication2/CsharpServices.csproj WebApplication2/
COPY RdfTemplate.Test/CsharpServices.Test.csproj RdfTemplate.Test/
COPY RdfTemplate.sln ./
RUN dotnet restore RdfTemplate.sln
COPY . ./
ENTRYPOINT ["dotnet", "test", "RdfTemplate.sln", "--no-restore"]
CMD ["--configuration", "Release"]

FROM mcr.microsoft.com/dotnet/sdk:8.0.426@sha256:738f72aff955d5c5690e06b6fc8ecd1b90ead564099a257ac528ff720b8da85f AS build-env
WORKDIR /App

COPY . ./
RUN dotnet restore WebApplication2/CsharpServices.csproj

RUN dotnet publish WebApplication2/CsharpServices.csproj --no-restore -c Release -o out



# Build runtime image
FROM mcr.microsoft.com/dotnet/aspnet:8.0.32@sha256:74a1d7c07211a7e8a2e35ff3c70ed8e4e1d6451a1ff7cf7bdf526f9eafa23023

RUN mkdir /tmp; chmod 1777 /tmp
RUN apt update; apt install -y curl fonts-noto-core


WORKDIR /App
COPY --from=build-env /App/out .

ARG uid=1000
ARG gid=1000
RUN groupadd -g $gid myuser && useradd -lm -u $uid -g $gid myuser

VOLUME /app/server_root/tmp
USER myuser

VOLUME /App/RdfTemplates.n3
VOLUME /home/myuser/.dotnet

ENV COMPlus_EnableDiagnostics=0

ENTRYPOINT ["dotnet", "CsharpServices.dll"]
ENV HC="curl --noproxy '*' -L -S --fail http://127.0.0.1:17789/health"









#start interval is the time between health checks during the start period. This option requires Docker Engine version 25.0 or later.
USER root
RUN mkdir /healthcheck
RUN chown myuser:myuser /healthcheck
USER myuser
HEALTHCHECK --interval=2s --timeout=600s CMD { test -f /healthcheck/ok && echo -n "sleep.." && sleep 555 && echo -n "hc..>> " && /bin/sh -c '/bin/sh -c "$HC"' && echo -n " <<..hc passed." ; } || { echo -n "hc..>> " && echo -n "$HC" && echo -n " <<... " && /bin/sh -c '/bin/sh -c "$HC"' && echo -n " << first hc passed." && touch /healthcheck/ok && echo " flag stored." ; } 


