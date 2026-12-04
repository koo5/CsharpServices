FROM mcr.microsoft.com/dotnet/sdk:10.0.404@sha256:cf3f65c82e25016f002204a1940137934f5a368b4fa7084b6b744b08a4832eff AS test
WORKDIR /App

# Restore separately so source-only edits reuse the dependency layer.
COPY WebApplication2/CsharpServices.csproj WebApplication2/
COPY RdfTemplate.Test/CsharpServices.Test.csproj RdfTemplate.Test/
COPY RdfTemplate.sln ./
RUN dotnet restore RdfTemplate.sln
COPY . ./
# The tests parse the stack's templates, at ../../static/ from the test project: pass accounts-assessor's sources/static as
# the build context "static" (see README.md).
COPY --from=static RdfTemplates.n3 /static/RdfTemplates.n3
ENTRYPOINT ["dotnet", "test", "RdfTemplate.sln", "--no-restore"]
CMD ["--configuration", "Release"]

FROM mcr.microsoft.com/dotnet/sdk:10.0.404@sha256:cf3f65c82e25016f002204a1940137934f5a368b4fa7084b6b744b08a4832eff AS build-env
WORKDIR /App

COPY . ./
RUN dotnet restore WebApplication2/CsharpServices.csproj

RUN dotnet publish WebApplication2/CsharpServices.csproj --no-restore -c Release -o out



# Build runtime image
FROM mcr.microsoft.com/dotnet/aspnet:10.0.15@sha256:446dbac5f41166b69462c29c109999b5bfc893993c4fe112cfe4a25e953272c5

RUN mkdir -p /tmp && chmod 1777 /tmp
RUN apt update; apt install -y curl fonts-noto-core


WORKDIR /App
COPY --from=build-env /App/out .

ARG uid=1000
ARG gid=1000
# Ubuntu 24.04 reserves UID/GID 1000 for its default user.
RUN userdel --remove ubuntu \
    && groupadd -g "$gid" myuser \
    && useradd -lm -u "$uid" -g "$gid" myuser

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


