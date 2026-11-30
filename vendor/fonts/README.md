# Vendored fonts

Served from this site so that the results visualizer (`/admin/insights.html`) and its PNG exports never depend on a third-party host and render the same offline.

| File | Font | Source package (npm, pinned) | Licence |
|---|---|---|---|
| `inter-latin-400-normal.woff2`, `inter-latin-600-normal.woff2`, `inter-latin-ext-400-normal.woff2`, `inter-latin-ext-600-normal.woff2` | Inter | `@fontsource/inter@5.2.5` (`files/`) | SIL OFL 1.1, see `LICENSE-Inter-OFL.txt` |
| `ibm-plex-sans-arabic-arabic-400-normal.woff2`, `ibm-plex-sans-arabic-arabic-600-normal.woff2` | IBM Plex Sans Arabic | `@fontsource/ibm-plex-sans-arabic@5.2.6` (`files/`) | SIL OFL 1.1, see `LICENSE-IBM-Plex-Sans-Arabic-OFL.txt` |

The files are copied unmodified. `fonts.css` maps them to one family, `SvSans`, by Unicode range (Latin from Inter, Arabic from IBM Plex Sans Arabic). These are the same typefaces the public survey pages use.
