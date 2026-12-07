FROM mcr.microsoft.com/dotnet/sdk:10.0 AS build
WORKDIR /source
COPY global.json ./
COPY src/OneDriveMcp/ src/OneDriveMcp/
RUN dotnet publish src/OneDriveMcp/OneDriveMcp.csproj --configuration Release --output /app

FROM mcr.microsoft.com/dotnet/aspnet:10.0 AS runtime
WORKDIR /app
COPY --from=build /app ./
# Pre-create the data directory so a fresh named volume inherits the non-root owner.
RUN mkdir /data && chown $APP_UID /data
ENV ASPNETCORE_HTTP_PORTS=8080 \
    ONEDRIVE_DATA_DIR=/data
USER $APP_UID
VOLUME /data
EXPOSE 8080
HEALTHCHECK --interval=30s --timeout=5s --start-period=10s --retries=3 CMD ["dotnet", "/app/OneDriveMcp.dll", "--healthcheck"]
ENTRYPOINT ["dotnet", "OneDriveMcp.dll"]
