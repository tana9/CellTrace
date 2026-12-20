# Copilot Instructions for CellTrace

## Project

CellTrace is a read-only Windows desktop app for inspecting Excel workbook saved values, formulas, references, and formula review findings. It uses WPF with an embedded Microsoft Edge WebView2 viewer and does not calculate or modify workbook files.

Run repository commands from the repository root on Windows x64 with .NET 11 SDK and Microsoft Edge WebView2 Runtime.

## Build, test, format, and release

```powershell
# Run the app
dotnet run --project CellTrace/CellTrace.csproj

# Build the solution
dotnet build CellTrace.slnx

# Run all non-UI NUnit tests
dotnet test --solution CellTrace.slnx --configuration Debug --filter "TestCategory!=UI"

# Run one NUnit test
dotnet test --solution CellTrace.slnx --configuration Debug --filter "FullyQualifiedName=<fully.qualified.test.name>"

# Run the sample workbook test
dotnet test --solution CellTrace.slnx --filter "FullyQualifiedName~SalesSampleTests"

# Run the WPF/WebView2 UI tests
task test:ui
# Equivalent direct command:
dotnet test --solution CellTrace.slnx --filter "TestCategory=UI"

# Format and check C#
dotnet format CellTrace.slnx
dotnet format CellTrace.slnx --verify-no-changes

# Install locked web tooling, format, build, and check web assets
npm ci
npm run format
npm run build:web
npm run check:web
npm run check:format
npm run check:contract

# Generate and verify C# -> TypeScript workbook contracts
task web:types
task web:types:check

# Regenerate the bundled sample workbook
task sample

# Build the self-contained Windows x64 release
task release
```

The release executable is written to `artifacts/release/CellTrace.exe`, with the bundled sample beside it as `Sample.xlsx`. The "サンプルを開く" button is shown only in Debug builds. UI tests are ignored unless `CELLTRACE_RUN_UI_TESTS=1`; `task test:ui` sets this environment variable.

## Architecture

- `CellTrace/Domain/Workbooks/` contains the pure workbook snapshot records transferred to the viewer.
- `CellTrace/Application/Workbooks/` contains use cases and interfaces (`OpenWorkbook`, `ReviewWorkbook`, `ExportWorkbookReport`, workbook limits and wire contracts).
- `CellTrace/Infrastructure/Excel/` reads `.xlsx`/`.xlsm` with ClosedXML/Open XML and implements formula analysis, annotations, tables, and the bundled sample.
- `CellTrace/Infrastructure/Reports/` creates HTML reports.
- `CellTrace/Presentation/` contains WPF MVVM and WebView2 integration.
- `CompositionRoot.cs` is the composition root. It registers the reader, formula reviewer, report writer, desktop services, and main window with `Microsoft.Extensions.DependencyInjection`; `App.xaml.cs` builds it at startup and handles the single-instance hand-off.
- `MainWindowViewModel` owns loading/reloading/cancellation, file watching, recent workbooks, export state, and queued-load behavior. The window is a view that forwards work to the view model.
- `WorkbookWebView` hosts the local viewer, transfers `WorkbookSnapshot` data in chunks, and handles formula-review requests.

The architecture test in `CellTrace.Tests/Architecture/LayerDependencyTests.cs` rejects dependency-direction violations. Domain and Application code must not depend on presentation or infrastructure libraries; Infrastructure and Presentation may depend on Application and Domain, and only the composition root should wire the layers together.

## Web and wire conventions

- Edit viewer source in `CellTrace/Presentation/WebSource/**/*.ts`, not generated files under `CellTrace/Presentation/WebUi/`.
- Viewer scripts are plain global scripts loaded in the order of the `<script>` tags in `Viewer.html`; keep `CellTrace.Tests/viewer-smoke.cjs`'s asset list in the same order. `WebSource` stays flat because the build copies only top-level JavaScript, so name files by feature prefix: `viewer-*` for shared state and helpers, `grid-*` for the sheet grid, `checks-*` for the check results and formula review, `formula-*` for the formula list and preview.
- `npm run build:web` compiles TypeScript into the committed JavaScript assets under `Presentation/WebUi`. Use `npm run check:web` to verify they are current.
- Workbook and report types in C# are the source of the TypeScript contract. Run `task web:types` after changing wire records/enums, and run `task web:types:check` in CI validation.
- JSON enum names are intentionally fixed in `WorkbookSnapshot.cs` and other C# wire records. Preserve their JSON string member names when changing enum values.
- `WorkbookTransfer` JSON serialization is used for the WPF-to-WebView boundary. C# fixture checks ensure `workbook-wire-fixture.json` remains compatible with generated TypeScript declarations.
- The viewer only receives saved workbook values. Formula cells use `CachedValue`, and formula cells without a saved result have `missingCache`; do not use `XLCell.Value` for formula results because it may calculate or differ from the saved cache.
- Large workbook transfer is chunked from C# to JavaScript. Preserve cancellation and revision checks when changing `WorkbookWebView.ShowWorkbookAsync` or transfer payload code.

## Workbook and test conventions

- The reader is read-only and accepts only `.xlsx`/`.xlsm`. It refuses legacy `.xls`, encrypted compound files, corrupt packages, and files exceeding repository workbook limits.
- Read workbook bytes once before parsing when consistency between values and annotations matters.
- Shared file streams use read/write/delete sharing so workbooks open in Excel can still be inspected.
- The bundled sample is `CellTrace/samples/SalesSample.xlsx` and is generated from `CellTrace.Tests/Infrastructure/SalesSample.cs`; regenerate it with `task sample` after changing the generator.
- NUnit uses `FixtureLifeCycle.InstancePerTestCase`.
- Desktop UI tests belong in `Presentation/WorkbookViewerUiTests.cs`, use `[Category("UI")]`, `[Apartment(ApartmentState.STA)]`, and `[NonParallelizable]`, and require WebView2 on a Windows desktop.
- Run the narrowest relevant NUnit test with `FullyQualifiedName=...`; use `FullyQualifiedName~ClassName` for a test fixture or `TestCategory=UI` for UI tests.
