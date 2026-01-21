# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

SheetLink is a Blazor Server web application for extracting hyperlinks from Excel files and merging Title + URL columns into clickable hyperlinks. Live at [sheetlink.hyunjo.uk](https://sheetlink.hyunjo.uk).

## Build and Run Commands

```bash
# Build
dotnet build

# Run locally (http://localhost:5050)
dotnet run --project ExcelLinkExtractorWeb

# Unit tests (xUnit)
dotnet test ExcelLinkExtractor.Tests/ExcelLinkExtractor.Tests.csproj

# Run single test
dotnet test --filter "FullyQualifiedName~TestMethodName"

# E2E tests (Playwright + NUnit, auto-starts server)
DOTNET_ROOT=/home/dev/.dotnet dotnet test ExcelLinkExtractorWeb.E2ETests/ExcelLinkExtractorWeb.E2ETests.csproj

# Coverage
dotnet test ExcelLinkExtractor.Tests/ExcelLinkExtractor.Tests.csproj /p:CollectCoverage=true /p:CoverletOutputFormat=cobertura /p:CoverletOutput=TestResults/coverage/

# Health/metrics check
curl http://localhost:5050/health
curl http://localhost:5050/metrics
```

## Architecture

**Tech Stack**: ASP.NET Core 10.0 (Blazor Server), DocumentFormat.OpenXml, prometheus-net

**Key Components**:
- `ExcelLinkExtractorWeb/Components/Pages/` - Blazor pages (Home.razor for extraction, Merge.razor for merging, FAQ.razor)
- `ExcelLinkExtractorWeb/Components/Shared/` - Reusable UI (ResultCard, FileUploadPanel, HowToUseCard, StepCard)
- `ExcelLinkExtractorWeb/Services/LinkExtractor/` - Partial class `LinkExtractorService` split by concern:
  - `Extract.cs` - Link extraction logic
  - `Merge.cs` - Title + URL merging
  - `Template.cs` - Sample file generation
  - `Validation.cs` - File validation (magic bytes, size)
  - `Helpers.cs` - URL sanitization, worksheet creation
  - `Shared.cs` - Common utilities
- `ExcelLinkExtractorWeb/Services/Metrics/` - In-memory metrics for `/metrics` endpoint
- `ExcelLinkExtractorWeb/Services/Health/` - Health checks for `/health` endpoint

**Data Flow**: Files are processed entirely in-memory (no disk storage for privacy). Excel files validated via magic bytes, processed with OpenXml, output returned as base64 for JS download.

## Coding Conventions

- C# 10, file-scoped namespaces, 4-space indentation
- PascalCase for public members/types, camelCase for locals, `_camelCase` for private fields
- Interfaces prefixed with `I` (e.g., `ILinkExtractorService`)
- Async/await end-to-end; validate inputs early with clear error messages
- Keep partial service files focused by concern

## Testing

- Unit tests: xUnit + FluentAssertions + Moq in `ExcelLinkExtractor.Tests/`
- E2E tests: NUnit + Playwright in `ExcelLinkExtractorWeb.E2ETests/` (auto-starts server on free port)
- Test naming: `[MethodName]_Should_[ExpectedBehavior]_When[Condition]`
- Use `WaitForHomeInteractiveAsync`/`WaitForMergeInteractiveAsync` helpers in E2E tests

## Configuration

Settings in `appsettings.json` under `ExcelProcessing`:
- `MaxFileSizeMB`: 10 (file size limit)
- `MaxHeaderSearchRows`: 10 (rows searched for headers)
- `MaxUrlLength`: 2000 (Excel hyperlink limit)
- `RateLimitPerMinute`: 100 (rate limiting per IP)

## Security Notes

- All processing in-memory, no file storage
- URL sanitization: validates format, restricts to http/https/mailto schemes, 2000 char limit
- File validation via magic bytes (XLSX/XLS)
- CSP headers configured in Program.cs; external links need `rel="noopener noreferrer"`
