# Project website

The public landing page is [`index.html`](index.html). It introduces the
project, makes its scope discoverable and links to the authoritative
documentation in the repository. It is not a software release, and it holds
no fact that the README does not.

## Publishing

Website changes follow the normal workflow: a pull request into the active
release branch, then the alignment of `main`. GitHub Pages publishes from
`main`:

- **Settings > Pages:** **Deploy from a branch**, branch **main**, folder
  **/docs**.
- **`.nojekyll`:** disables Jekyll processing. The page needs no build step,
  package, script or external font.

The public address is <https://danielep71.github.io/SKILL-VBA-PERFORMANCE/>.
After the first successful deployment, which happens once the page reaches
`main`:

1. set the repository's **About > Website** field to that address;
2. add the website link to the README navigation line.

The page uses only the images in [`assets/`](assets/README.md), where their
provenance is recorded. Other documentation links point to the rendered files
on GitHub, because Pages does not convert Markdown to HTML here.

## Maintenance

- **Alignment.** Keep the page's wording, the figures of its measured table,
  the commands and the install paths aligned with the README and with
  [`RECOMMENDATIONS.md`](RECOMMENDATIONS.md).
- **At each release**, after publication, update the release named in the
  hero's status line and check the links to the release page.
- **Counts.** Do not copy counts that change between releases, such as the
  number of rules. Figures are quoted for the measured runs.
- **Addresses.** Keep the canonical URL, the Open Graph URL and image, and
  [`sitemap.xml`](sitemap.xml) aligned if the repository or hosting address
  changes. The sitemap lists only the landing page.
- **Checks before merge.** Check the desktop and narrow-screen layout,
  keyboard navigation, local anchors and image paths, external destinations,
  and that the page has no horizontal scroll at 390 px. The page has no
  JavaScript.

## Search engines

Publishing does not submit the site to search engines. To use Google Search
Console, add the site as a URL-prefix property, add the exact HTML
verification tag supplied by the maintainer to the page's `head` through the
normal pull-request workflow (never an invented token), and once verification
succeeds submit `sitemap.xml`. Do not add a project-level `robots.txt`:
crawlers read only the host-root one.
