# Plan: move to WiX v7 (v4, v5 and v6 also supported, WiX v3 kept in maintenance) and modernise

Status: **proposal, for review before any code is changed.**
Scope: everything WiX-related (the extension, the wixlib, the custom actions, the Setup templates, the wizard's WiX detection, CI),
plus some suggested improvements to the generated add-in (section 7).

Principle: **do not port the WiX v3 design line by line.** Several parts exist only because of WiX v3 or
old Windows/Office limits. Where WiX 4+ or MSI can now do the job without custom code, we drop the custom code.

---

## 1. What was verified in the WiX sources (tags v4.0.6, v5.0.2, v6.0.2 and v7.0.1)

The latest release is **WiX 7.0.1** (`WixToolset.Sdk` 7.0.1 on NuGet, tagged 2026-10-26).

| Fact | Where it is in the WiX sources | Consequence |
|---|---|---|
| Extensions are `netstandard2.0` class libraries that reference the `WixToolset.Extensibility` NuGet package. Entry point is a `BaseExtensionFactory` that lists the compiler, decompiler, extension data and backend types. | `src/ext/Util/wixext/*` | Full rewrite against the new API. `wix.dll`, `CompilerExtension`, `Core.CreateRow` and `MsgGen` no longer exist. |
| Compiler extension: `ParseElement(Intermediate, IntermediateSection, XElement parent, XElement element, IDictionary<string,string> context)`. For `<File>` children the context contains `FileId`, `ComponentId`, `DirectoryId` and `Win64`. | `WixToolset.Core/Compiler.cs:5386` | Same information as the v3 `contextValues[0..1]`. Uses XLinq. |
| Custom tables = `IntermediateSymbolDefinition` plus a `TableDefinition` returned from `BaseWindowsInstallerBackendBinderExtension.TableDefinitions`. | `UtilTableDefinitions.cs`, `UtilWindowsInstallerBackendExtension.cs` | Replaces `Tables.xml`. |
| `PublishComponent` rows are created as a `PublishComponentSymbol` (`ComponentId, Qualifier, ComponentRef, AppData, FeatureRef`). | `WixToolset.Data/Symbols/PublishComponentSymbol.cs` | Maps 1:1 to what the v3 code writes. |
| Backend hook `SymbolsFinalized(IntermediateSection)` runs **after** file paths are resolved (`UpdateFileFacadesCommand`) and before the MSI tables are created. | `BindDatabaseCommand.cs` (v5) | Replaces v3 `BinderExtension.DatabaseFinalize` for reading the built add-in assembly. |
| An extension's wixlib is embedded and returned from `BaseExtensionData.GetLibrary()` via `Intermediate.Load(assembly, resourceName, …)`. | `UtilExtensionData.cs` | Same idea as v3. |
| The wixlib/intermediate format is **`4.0.0.0` in v4, v5, v6 and v7**. | `WixToolset.Data/Intermediate.cs` | One wixlib serves all four versions. |
| **Extension package folder:** WiX 4 loads `wixext4/` from a NuGet package, WiX 5 `wixext5/`, WiX 6 `wixext6/`, WiX 7 `wixext7/`. | `ExtensionManager.cs`, `WixToolset.Sdk/tools/wix.props` | One NuGet package can contain all four builds. |
| **The v4 and v5 APIs differ.** Example: `IWindowsInstallerDecompilerExtension.PreDecompile` gained a helper parameter, and `IExtensionData.DefaultCulture` was removed. **From v5 to v7, every interface we use is identical** (`BaseCompilerExtension`, `IWindowsInstallerBackendBinderExtension`, `BaseExtensionData`, `IExtensionData`, `BaseExtensionFactory`, `IParseHelper`). Only `IBindContext`/`ILayoutContext` changed, and we don't use them. | diff of `src/api/wix/WixToolset.Extensibility` | One source. Build it once per major version against Extensibility 4.0.x / 5.0.x / 6.0.x / 7.0.x, with `#if WIX4` only for the few v4 differences. |
| **From v6 on, the build checks that the OSMF EULA was accepted.** `wix.targets` target `CheckLicenseAcceptance` fails with `WIX7015` unless `%USERPROFILE%\.wix\wix<N>-osmf-eula.txt` exists (created by `wix eula accept` / the `AcceptEula` target with `-p:EulaId=…`) or the `AcceptEula` property is set. | `WixToolset.Sdk/tools/wix.targets` (v7) | Generated v6/v7 Setup projects fail on a fresh machine until the developer accepts the EULA. The wizard and README must say so (D9). Our CI must accept it too (Q1). |
| Native CA helpers ship as the NuGet package `WixToolset.WcaUtil` (which brings DUtil). | `src/ext/Util/ca/utilca.vcxproj` | No more `$(WIX)sdk\VS2017\inc`. |
| `Package/@Scope="perMachine|perUser|perUserOrMachine"` exists. | `Compiler_Package.cs` | The template's manual `ALLUSERS=2`/`MSIINSTALLPERUSER` setup goes away. |
| NetFx extension provides `WIX_IS_NETFRAMEWORK_48_OR_LATER_INSTALLED` and similar. | `src/ext/NetFx/wixlib` | Replaces `NETFRAMEWORK40CLIENT`/`NETFRAMEWORK45`. |
| WiX UI is now `<ui:WixUI Id="…"/>` from `WixToolset.UI.wixext`. The CA names `WixSetDefaultPerMachineFolder`/`PerUserFolder` are unchanged. | `src/ext/UI/wixlib` | Template UI blocks are mostly a syntax conversion. |

Note on the *Open Source Maintenance Fee* (OSMF): WiX v6+ README says that if you use WiX to generate revenue, the fee (a GitHub sponsorship of wixtoolset) is required. WiX v4/v5 do not have this requirement, which is a reason to keep supporting them.

---

## 2. Key redesign decisions (what we stop doing)

### D1. Add-in registration: stop using a custom table and custom action, generate standard Registry rows

**Today:** `<visio:PublishAddin>` writes the `AddinRegistration` table. A 900-line C++ deferred/rollback CA then
writes the Visio add-in key (and, for COM add-ins, the `CLSID\InprocServer32 → mscoree.dll` keys) itself,
handling 32/64-bit views and per-user/per-machine by hand.

**Why that existed:** a WiX v3-era x86 MSI cannot write the 64-bit registry view, and per-user vs per-machine
was chosen at runtime.

**Now:**
- `Root="HKMU"` resolves to HKCU or HKLM at install time. This is standard MSI, so per-user vs per-machine is handled without code.
- Generated packages should be **x64** (`InstallerPlatform=x64`). An x64 MSI can contain both 64-bit and 32-bit
  components. It also installs on Windows on ARM64 (x64 emulation), and there are no 32-bit Windows versions left that matter.
- So the compiler extension expands `<visio:PublishAddin>` into ordinary `Component`/`RegistryValue` symbols
  (one 64-bit and one 32-bit component when the Visio key is redirected, i.e. HKLM). MSI then handles install, repair, uninstall,
  rollback, logging and ICE validation. **No custom action, no custom table.**
- ProgId/CLSID/Class/Assembly values for COM add-ins come from explicit attributes, or are auto-detected at bind time (D2).

The C++ `SchedAddinRegistration`/`ExecAddinRegistration` and `Register.cpp` are **deleted**, not ported.
The decompiler extension also becomes unnecessary, because the MSI only has standard tables. We drop it, which also removes
the main v4 vs v5+ API difference.

### D2. Read add-in metadata with `System.Reflection.Metadata`, not `Assembly.Load`

v3 called `Assembly.Load(bytes)` and `GetTypes()` inside the WiX process. WiX 4+ runs on modern .NET (`wix.exe`)
or inside MSBuild. Loading a .NET Framework add-in that references Office PIAs or VSTO there is fragile:
type load failures and locked files are likely.
Instead, read the PE metadata (`System.Reflection.Metadata`, which works on netstandard2.0):
`AssemblyTitle`/`AssemblyDescription`, the class implementing `Extensibility.IDTExtensibility2` (matched by name),
its `[Guid]`/`[ProgId]` attributes, assembly identity and runtime version.
`Marshal.GenerateGuidForType` cannot be used without loading the type. **If `[Guid]` is missing, report an error**.
The generated templates always emit `[Guid]` and `[ProgId]`, so this only affects hand-written add-ins.

### D3. Keep `PublishComponent` publishing (templates, stencils, help, add-ons)

This is already declarative and is still how Visio finds "featured" content. We port `VisioPublishInfo.cs`
almost as is, emitting `PublishComponentSymbol`. Changes:
- The default target becomes **Visio 2013+ (2016 covers 2019/2021/2024/M365, all of which are version 16.0)**.
  Visio 2003/2007/2010 stay available as opt-in attributes only (Q3).
- Fix an existing bug: `ParseEnablingPolicy`/`ParseStaticEnableConditions` report `InvalidVisioEdition` instead of an invalid-value error.

### D4. `ConfigChangeID` cache reset: keep it, small and native

Incrementing a registry DWORD cannot be done declaratively, so a CA is still needed. Keep
`UpdateVisioConfigChangeID32/64` as a tiny native CA built with `WixToolset.WcaUtil` from NuGet, and **build it for
x86, x64 and arm64** with the WiX naming convention (`Wix4…_X86/_X64/_A64` style via `CreateCustomActionReference`),
so the right binary is picked for the package platform. Before porting, confirm on current Visio (M365) that the reset is still needed (Q4).
If it is not needed, the native project disappears entirely.

### D5. Messages, schema, packaging

- `Messages.xml` + `MsgGen.exe` → a hand-written `VisioErrors`/`VisioWarnings` static class returning `WixToolset.Data.Message`.
  Keep the ids 6501–6600.
- New XML namespace: the v3 one (`http://schemas.microsoft.com/wix/Visio`) is a Microsoft URL and v4 namespaces changed everywhere.
  Proposal: `http://schemas.unmanagedvisio.com/wix/visio` (Q2). Keep the `.xsd` only as an IntelliSense aid for HeatWave.
- Ship as a **NuGet package** (`UnmanagedVisio.Wix.Extension` or similar) containing
  `wixext4/…dll`, `wixext5/…dll`, `wixext6/…dll`, `wixext7/…dll` and `build/*.targets`, published to nuget.org. Consumers use
  `<PackageReference Include="…" Version="…" />` or `wix extension add`. Stop copying the DLL into the template's `build/` folder.

### D6. Setup template: SDK-style wixproj

```xml
<Project Sdk="WixToolset.Sdk/7.0.1">
  <PropertyGroup><InstallerPlatform>x64</InstallerPlatform></PropertyGroup>
  <ItemGroup>
    <PackageReference Include="WixToolset.UI.wixext" Version="7.0.1" />
    <PackageReference Include="WixToolset.Netfx.wixext" Version="7.0.1" />
    <PackageReference Include="UnmanagedVisio.Wix.Extension" Version="2.0.0" />
    <ProjectReference Include="..\$csprojectname$\$csprojectname$.csproj" />
  </ItemGroup>
</Project>
```
`Product.wxs` → `<Package Scope="perUserOrMachine">`, `StandardDirectory ProgramFiles6432Folder`,
`Launch` conditions, `ui:WixUI`, `WIX_IS_NETFRAMEWORK_48_OR_LATER_INSTALLED`. The Visio 2007/VSTO 4 runtime/`EnableLocalMachineVSTO`
block is dropped (Visio 2010+ handles per-machine VSTO, and the VSTO runtime ships with Office 2010+).
Builds with plain `dotnet build`, so CI and command line need no WiX installation at all.
Choosing WiX v4, v5 or v6 instead of v7 only changes the SDK/package version numbers (`$wixVersion$` template parameter). The wizard exposes this as an option (D8, Q5).

### D7. Wizard / VSIX

- `IsWixInstalled()` checks the **Votive (v3)** package GUID. Opening an SDK-style `.wixproj` in VS needs **FireGiant HeatWave**
  (building does not), so the check becomes "HeatWave installed". Its package GUID and the project type GUID needed by
  `.vstemplate` still have to be found by research (Q6).
- Update the WiX documentation links in `WizardForm.cs` (they point to v3 pages).
- Add VS 2026 (`[18.0,19.0)`) to the VSIX `InstallationTarget`s.

### D8. Keep WiX v3 support: frozen v3 line next to the new v4–v7 line

WiX v3 cannot load v4+ extensions and the other way round, so "support v3" means **a second extension build**.
The way to keep that cheap:

- **The v3 extension stays as it is** (custom table, C++ CA, `Assembly.Load` binder). It is already proven in the field.
  Existing users' `.wxs` files (old namespace `http://schemas.microsoft.com/wix/Visio`) keep working unchanged.
  It moves to `VisioWixExtension/v3/` and is put in **maintenance mode**: bug fixes only, no new features.
- **Its build becomes reproducible from NuGet.** It references the `wix` package 3.14.1 (verified to contain `tools/wix.dll`,
  `tools/sdk/MsgGen.exe`, `tools/wix.targets`, and `tools/sdk/inc` plus `tools/sdk/vs2017/lib/{x86,x64,arm64}` with `wcautil`/`dutil`)
  instead of `$(WIX)`. The CI then needs no WiX installation for any version.
- **The code with no WiX dependency is shared.** `VisioPublishInfo.cs` (the Visio GUIDs, qualifiers and AppData logic) and the enums
  are linked into both extensions. Bug fixes there (for example the wrong error message in D3) apply to both.
- **Same element and attribute names in both lines.** Only the namespace differs (v3: old URL, v4+: new one).
  Moving a user project from v3 to v4+ is then `wix convert` plus changing one `xmlns`.
- **Behaviour difference, documented:** under v3, `PublishAddin` keeps using the custom action (works in x86 packages).
  Under v4+ it uses plain registry rows (D1).
- **Templates:** the wizard gets a "WiX version" choice (3 / 4 / 5 / 6 / 7, default 7). The ProjectGroup gets two Setup sub-templates:
  `Setup` (SDK-style, v4–v7, version number filled in by the wizard) and `SetupV3` (current Votive-style files, kept almost as is). `ChildWizard` backs out the
  one that was not chosen with `WizardBackoutException`, which is the mechanism already used today to skip the Setup project.
  WiX v3 is offered only if the v3 Votive extension is installed (the existing GUID check). v4–v7 are offered only if HeatWave is installed.
- **Distribution:** the v3 DLL keeps shipping inside the v3 template's `build/` folder (v3 has no NuGet extension mechanism).
  The v4–v7 extension ships as the NuGet package (D5).

### D9. OSMF EULA handling (WiX v6/v7)

- The wizard does **not** accept the EULA for the user and does not put `AcceptEula` into the generated project.
  Accepting is the developer's legal decision.
- When v6 or v7 is selected, the wizard shows a short notice with the link https://wixtoolset.org/osmf/ and the command
  `wix eula accept wix7` (or wix6). If `%USERPROFILE%\.wix\wix<N>-osmf-eula.txt` already exists, the notice is not shown.
- The notice also says that v4/v5 do not require the fee, for users who prefer them.

Caveat: WiX v3 is end of life (3.14.1 is the final release, March 2024), and the Votive extension for VS 2022 is its last version.
Supporting v3 costs little while it stays frozen. I would plan to drop it in a later major release.

### D10. Visual Studio 2022 and 2026

The maintainer has both installed. Use **VS 2022** for the current solution and the WiX v3 line: it is the only one with
Votive, so the v3 `.wixproj` files load there. Use **VS 2026** to check the new work and that the extension installs and runs there.
Goal: by the end of the migration, the build works on VS 2026 alone, without VS 2022:

- **VSIX manifest:** `InstallationTarget` is `[17.0,18.0)` today, so the extension **cannot be installed in VS 2026**.
  Change it to `[17.0,19.0)` and the `CoreEditor` prerequisite to `[17.0,19.0)`. Drop the VS 2017/2019 targets (15.x/16.x) unless still wanted (Q8).
- **C++ toolset:** `VisioCustomActions.2017.vcxproj` pins `PlatformToolset=v143` (VS 2022). In VS 2026 either install the
  "MSVC v143" individual component or retarget to the VS 2026 toolset. Retargeting is preferred, and the new CA project (Phase 3) should not pin an old toolset.
- **WiX v3 in the IDE:** the WiX v3 Votive extension only exists up to VS 2022, so v3 `.wixproj` files will not *load* in VS 2026.
  They still *build* with MSBuild once Phase 0.5 points them at the `wix` 3.14.1 NuGet package. So Phase 0.5 is also what makes
  the current solution buildable on VS 2026. In the wizard, the v3 choice stays tied to Votive being installed, which means it is not offered in VS 2026.
- **WiX v4+ in the IDE:** check whether HeatWave is available for VS 2026 (Q6). Building does not depend on it.
- **Office/VSTO workload:** the VSTO add-in template needs the "Office/SharePoint development" tools. Confirm they are installable in VS 2026.
  The wizard's `IsVstoInstalled()` reads `HKLM\<RegistryRoot>\Setup\VSTO`. Since VS 2017, VS uses a private registry hive, so this check
  may be wrong on VS 2017+. Verify it on VS 2026.
- **Target frameworks:** the wizard/VSIX use .NET Framework 4.7.2 (fine). The add-in template uses 4.6, whose targeting pack may not be offered
  by VS 2026. Another reason for moving the template to 4.8 (section 7).
- The wizard's VS-version switches (`GetVsToolsVersion`, `GetVstoHostPackageGuid`, VSTO download link) all have defaults that cover 18,
  but they should be tested once in VS 2026.

---

## 3. Target layout

```
VisioWixExtension/
  shared/   VisioPublishInfo.cs, enums (no WiX references; linked into both extensions)
  v3/       existing v3 extension (wixext/, wixlib/, ca/), built from the `wix` 3.14.1 NuGet package
  wixext/   VisioWixExtension.csproj   (SDK-style, netstandard2.0; built twice: WixMajor=4|5)
            VisioExtensionFactory.cs, VisioCompiler.cs, VisioBackendBinderExtension.cs,
            VisioExtensionData.cs, Symbols/, VisioErrors.cs, VisioPublishInfo.cs, AddinMetadataReader.cs
  wixlib/   visio.wixproj (WixToolset.Sdk, BindFiles) + VisioExtension_Platform.wxi (_x86/_x64/_arm64)
  ca/       VisioCustomActions.vcxproj (ConfigChangeID only; WixToolset.WcaUtil NuGet; Win32/x64/ARM64)
  pack/     pack project → one nupkg with wixext4/ wixext5/ wixext6/ wixext7/ + build/
  test/     xunit tests using WixToolset.Core.TestPackage (build a .wxs → inspect MSI tables)
```

---

## 4. Phased steps (each phase ends in a buildable, reviewable commit)

**Phase 0 – Groundwork**
1. Add `AGENTS.md` and this plan (done in this commit).
2. Decide the open questions (section 6).
3. Add a GitHub Actions (or updated Azure) Windows job that only builds the new extension and tests, so progress is visible.

**Phase 0.5 – Stabilise the WiX v3 line (D8)**
1. Move the v3 extension, wixlib and CA to `VisioWixExtension/v3/`. Move `VisioPublishInfo.cs` and the enums to `shared/` (linked).
2. Switch the v3 projects from `$(WIX)` to the `wix` 3.14.1 NuGet package (wix.dll, MsgGen, wix.targets, SDK headers/libs).
3. Produce **golden reference MSIs** with the v3 extension (stencil, template, help, add-on, VSTO add-in, COM add-in) and
   dump their `PublishComponent`/`AddinRegistration` tables. These are the expected results for Phase 2.
4. Check that the CI builds the current VSIX with no WiX installed.

**Phase 1 – New extension skeleton (WiX 7 first)**
1. SDK-style `VisioWixExtension.csproj` (netstandard2.0, `WixToolset.Extensibility` 7.0.x, `PrivateAssets=all`). The Extensibility version comes from a `WixMajor` property (4/5/6/7).
2. `VisioExtensionFactory`, `VisioExtensionData` (`GetLibrary`), constants/namespace, `VisioErrors`/`VisioWarnings`.
3. Test project using `WixToolset.Core.TestPackage` with one trivial `.wxs`. It must build an MSI with the extension loaded.

**Phase 2 – Port content publishing (D3)**
1. Port `VisioPublishInfo` and the parsing of `PublishStencil/Template/HelpFile/Addon` to XLinq + `IParseHelper`.
2. Emit `PublishComponentSymbol`. Reference the ConfigChangeID CA.
3. Tests: compare the generated `PublishComponent` rows against an MSI built with the **current v3 extension**
   (golden data: produce a few reference MSIs once and dump the table).

**Phase 3 – Native CA + wixlib (D4)**
1. Reduce `ca/` to ConfigChangeID. Switch to the `WixToolset.WcaUtil` NuGet. Add x64/ARM64 configurations.
2. New SDK-style wixlib with per-platform fragments. Embed it into the extension.
3. Test: the MSI contains the expected `CustomAction`/`Binary` rows for each platform.

**Phase 4 – Add-in registration without CA (D1, D2)**
1. `AddinMetadataReader` (System.Reflection.Metadata) + unit tests against small sample assemblies (VSTO dll and COM add-in dll).
2. `<visio:PublishAddin>` parsing (attributes as before: `ProgId, FriendlyName, Description, LoadBehavior,
   CommandLineSafe, VisioEdition, Type`) generates Registry symbols in HKMU. Add 32/64-bit components when needed.
   Values that need metadata are filled in during `SymbolsFinalized`.
3. Error if the package is x86 and a per-machine 64-bit Visio registration is required (or decide on a fallback, Q7).
4. Tests: expected `Registry`/`Component` rows. Then a **manual install matrix** on a VM: per-user and per-machine,
   Visio 32 and 64-bit, VSTO and COM. Check that the add-in loads, and that uninstall and repair work.

**Phase 5 – Builds for v4, v5, v6 + packaging**
1. Build the same sources against `WixToolset.Extensibility` 4.0.x, 5.0.x and 6.0.x (`#if WIX4` only where needed).
2. Pack one nupkg with `wixext4/` … `wixext7/`. In CI, build the same sample `.wixproj` with `WixToolset.Sdk` 4.0.6, 5.0.2, 6.0.2 and 7.0.1
   and compare the resulting MSI tables. They must be identical.

**Phase 6 – Templates + wizard (D6, D7)**
1. Rewrite `Setup.wixproj` and `Product.wxs` (C# and VB variants) for every combination of `$if$` options
   (COM/VSTO, WixUI variants, Visio files on or off, language).
2. Keep the current files as the `SetupV3` sub-template (D8). Its only changes are to drop Visio 2007 if Q3 says so, and to keep the
   v3 extension DLL copy into `SetupV3/build/`.
3. Wizard: "WiX version" choice (3 / 4 / 5 / 6 / 7), OSMF notice for v6/v7 (D9), Votive or HeatWave detection, version-specific doc links, and backing out the unused Setup sub-template.
4. Run `PanelAddinWizardTestApp` to generate every option combination for each WiX version, and build each Setup project in CI.

**Phase 7 – Cleanup and release**
1. Fold the `Release_WixExtension` two-pass build into normal project references. Delete (Q8) the legacy VS 2010–2015 projects and solution.
   The WiX v3 line stays (D8).
2. Update README: which WiX versions are supported, the OSMF EULA step for v6/v7, the new XML namespace for v4+, migration notes from v3
   (`wix convert`, change the `xmlns`, `PublishAddin` per-machine needs an x64 package under v4+).
3. CI: publish nupkg + VSIX.

---

## 5. Risks

| Risk | Mitigation |
|---|---|
| HKMU + 32/64-bit components for per-user installs write the same HKCU value twice (HKCU\Software is not redirected) | Make the 32-bit-view component conditional on per-machine (`ALLUSERS=1`) or on 64-bit Windows. Cover this in the install matrix. |
| HeatWave GUID / project type unknown; VS may not load SDK wixproj without it | Research in Phase 6. Building does not depend on it. |
| Existing users' `.wxs` files break (namespace, x64 requirement) | Migration notes. Optionally keep accepting the old namespace with a warning. |
| VSTO per-machine `|vstolocal` behaviour on current M365 | Covered by the install matrix. |
| Native CA still needed even if ConfigChangeID turns out to be obsolete | Q4. Then the CA and the Binary disappear. |

---

## 6. Open questions

- ~~**Q1** Which WiX versions?~~ **Decided: v7 primary, v4/v5/v6 supported, v3 frozen.** Remaining: is this repository's CI
  allowed to accept the OSMF EULA (`wix eula accept wix6`/`wix7`) on your behalf? It must, to build the v6/v7 smoke tests.
- **Q2** New XML namespace / NuGet package id. Which domain (unmanagedvisio.com?) and name?
- **Q3** Drop Visio 2003/2007/2010 support entirely, or keep them as opt-in attributes?
- **Q4** Can you confirm whether the `ConfigChangeID` reset is still needed for Visio 2016+/M365 (from your experience)?
- **Q5** Wizard WiX version choice: 3 / 4 / 5 / 6 / 7 with default 7 (proposed in D8). OK?
- **Q6** OK to require HeatWave in VS for the Setup project (it is free)?
- **Q7** For x86 packages: error, or keep a CA fallback for 64-bit registration?
- **Q8** OK to delete the legacy VS 2010–2015 solution/projects? And which VS versions should the VSIX support: 2022 + 2026 only, or also 2017/2019?

---

## 7. Suggested improvements to the generated add-in

These are independent of WiX and could be done before or after the migration:

1. **Target .NET Framework 4.8** (currently 4.6 in the template) and match it in the installer's NetFx check.
2. **Drop Visio 2003/2007 code paths:** legacy `CommandBars` + `AxHost` image conversion (`AddinCommandBars.*`),
   Visio 2007 VSTO prerequisites. That removes a lot of `$if$` complexity in the templates.
3. **Ribbon XML as the only/primary ribbon option.** It works for both COM and VSTO. The designer ribbon is VSTO-only
   and harder to maintain.
4. **High-DPI:** the task pane is a WinForms form hosted in a Visio anchor window. Set
   `AutoScaleMode.Dpi`, handle `DpiChanged`, and ship larger or vector (SVG via `getImage`) ribbon icons. On current
   multi-monitor setups the panel is often blurry or wrongly sized.
5. **Stop checking in interop DLLs** (`Addin/Interop/*.dll`). Reference the installed PIAs or NuGet packages instead
   (needs checking which Visio PIA packages are officially available).
6. **Robustness:** wrap Visio event handlers and ribbon callbacks in try/catch with logging (an unhandled exception
   disables the add-in in Office). Release COM objects deterministically in `PanelFrame`/`PanelManager`.
7. **VS 2026 support** (see D10), and SDK-style projects for the wizard and VSIX build.
8. Optionally a **WPF** variant of the task pane (hosted via `ElementHost`) for a modern UI.
