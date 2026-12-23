# Third-party notices

MX SmartSheet bundles the following open-source packages. All are MIT licensed (the dictionary is MIT and BSD) and allow
commercial redistribution, provided their copyright and licence notices are retained. Every `.mpk` also contains a
generated `dependencies.txt` that lists all transitive dependencies with their full licence texts.

| Package                    | Version | Licence     | Used for                                                 |
| -------------------------- | ------- | ----------- | -------------------------------------------------------- |
| @glideapps/glide-data-grid | 6.0.3   | MIT         | Canvas grid, editing, selection, copy/paste, fill handle |
| fflate                     | 0.8.2   | MIT         | Zip fallback where native compression is unavailable     |
| papaparse                  | 5.7.2   | MIT         | Reading and writing CSV files                            |
| zod                        | 3.24.4  | MIT         | Column validation rules                                  |
| nspell                     | 2.1.5   | MIT         | Spell checking (Hunspell-compatible)                     |
| dictionary-en              | 4.0.0   | MIT AND BSD | English dictionary files shipped as widget assets        |
| fast-deep-equal            | 3.1.3   | MIT         | Change detection                                         |
| lodash                     | 4.x     | MIT         | Peer dependency of Glide Data Grid                       |
| marked                     | 4.3.0   | MIT         | Peer dependency of Glide Data Grid (markdown cells)      |
| react-responsive-carousel  | 3.2.23  | MIT         | Peer dependency of Glide Data Grid (image cells)         |

React, ReactDOM, big.js and the Mendix client APIs are provided by the Mendix runtime and are not bundled.

ExcelJS (MIT) and esbuild (MIT) are used only at build and test time and are not bundled.

The English dictionary (`assets/en.aff`, `assets/en.dic`) comes from `dictionary-en`, which is derived from SCOWL and
Hunspell en_US. Its licence text is shipped next to it as `assets/dictionary-en.license.txt`.

The formula engine is written for this widget and does not use HyperFormula (GPL) or any other copyleft code.
