# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

A fork of [dotnet/Open-XML-SDK](https://github.com/dotnet/Open-XML-SDK), which is the `upstream` remote. The `DocumentFormat.OpenXml` namespaces are kept for now.

## Differences from upstream

[docs/Differences.md](docs/Differences.md) tracks how this fork differs from Open-XML-SDK: performance, namespaces, added and removed APIs, supported frameworks and assembly sizes.

Update it in the same change whenever any of those change, and after merging from upstream. Performance and size entries need measured numbers for both sides, built with the same settings.

## Build & Test Commands

Run from the repository root.

```bash
dotnet build --configuration Release
dotnet test --configuration Release
```

Release builds treat warnings as errors, including NuGet vulnerability warnings, so a newly reported vulnerable package fails restore.
