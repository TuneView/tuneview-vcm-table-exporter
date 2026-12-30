# TuneView VCM Editor Table Matrix Exporter (Read-Only)

Standalone Windows PowerShell script that exports HP Tuners VCM Editor parameter IDs, menu paths, units, bounds, and resolution across GM Gen 3, Gen 4, and Gen 5 controllers.

It never reads tune cell values, never reads VINs, and never modifies your vehicle file.

## Verified GM Controller Coverage

TuneView currently indexes 8,188 verified HP Tuners VCM Editor settings (11,036 table mappings) across 20 GM controllers:

- Full scans: E92, E92A, E38, E67, E40, P01, P59, T43, T87, T93, T42, E39A, C304A, FSCM D
- Partial maps (full OS scans welcomed): E39, T46, E90, E93, E99, T87A

## Usage

1. Open your stock or project file inside HP Tuners VCM Editor on Windows.
2. Run `Export-TuneViewVcmTableMatrix.ps1` from PowerShell.
3. Inspect the generated JSON metadata output to confirm zero tune values or VINs are present.
4. Submit an unmapped OS scan at [tuneview.io/table-exporter](https://www.tuneview.io/table-exporter).

## Related TuneView Resources

- [HP Tuners AI Tuning Tool](https://www.tuneview.io/hp-tuners-ai-tuning-tool)
- [HP Tuners Log Analyzer (.hpl and .csv)](https://www.tuneview.io/hp-tuners-log-analyzer)
- [All 20 GM Controller Guides](https://www.tuneview.io/controllers)
- [Free HP Tuners Log Pre-Flight Check](https://app.tuneview.io/preflight)

## License

MIT License. Copyright (c) 2026 TuneView.
