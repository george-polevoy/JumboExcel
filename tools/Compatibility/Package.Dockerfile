FROM mcr.microsoft.com/dotnet/sdk:10.0
WORKDIR /src
ENV DOTNET_NOLOGO=1 DOTNET_CLI_TELEMETRY_OPTOUT=1 DOTNET_ROLL_FORWARD=Major
COPY JumboExcel.sln ./
COPY JumboExcel/JumboExcel.csproj JumboExcel/
COPY JumboExcel.UnitTests/JumboExcel.UnitTests.csproj JumboExcel.UnitTests/
COPY JumboExcel.DemoTests/JumboExcel.DemoTests.csproj JumboExcel.DemoTests/
RUN dotnet restore JumboExcel.sln
COPY . .
