# America's 100 Greatest Goalkeepers

Live page: https://billreno.github.io/top100-goalkeepers/

This is the Everybody Soccer "America's 100 Greatest Goalkeepers" page, including the
Year-by-Year view (top 15 American goalkeepers each year: men 1920 to today, women 2015 to today).

- `index.html` is a full standalone page. It wraps the same code that goes in the Squarespace
  code block, unchanged, so it renders the same way. It also reports its height to a parent
  frame with `postMessage` (`{ type: "top100-gk-height", height }`), so a Squarespace iframe
  embed can resize itself, the same way billreno/wintl-soccer-elo does.
- `.nojekyll` tells GitHub Pages to serve the files as they are.
- Deep links use the URL hash, for example `#yearbook/1974`, `#river/Tim%20Howard`,
  `#women/yearbook/2020` and `#gk-year-by-year`.
- `src/` holds reference files: the Year-by-Year data (`src/data/`), the build scripts
  (`src/build/`), and the Squarespace code-block version (`src/squarespace-code-block.txt`).
  The build scripts read Billy's Excel files, which are not in this repo.
