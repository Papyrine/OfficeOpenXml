global using System.Xml;
global using BenchmarkDotNet.Attributes;
global using BenchmarkDotNet.Configs;
global using BenchmarkDotNet.Diagnosers;
global using BenchmarkDotNet.Exporters;
global using BenchmarkDotNet.Exporters.Json;
global using BenchmarkDotNet.Loggers;
global using BenchmarkDotNet.Running;
#if UPSTREAM
global using DocumentFormat.OpenXml;
global using DocumentFormat.OpenXml.Packaging;
#else
global using OfficeOpenXml;
global using OfficeOpenXml.Packaging;
#endif
