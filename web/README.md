Plain pages published next to the Jobo catalog on GitHub Pages (the publish workflow copies this folder onto gh-pages).

- details/: the branded client details page, https://luckycatalog.github.io/jobclock/details/ (?q=LC8-Q1007 ties it to a quote).
  It posts to the sheet's web app with action "clientDetails", which needs no sync key and can only add to the Clients tab.
- approve/: the quote approval page for quotes over $1,000. Each quote has a private link, https://luckycatalog.github.io/jobclock/approve/#<key>;
  the key is after the # so it is never sent to GitHub. It posts to the sheet's web app (actions approvalGet, approvalFile, approve, approvalFinish),
  which only answers for that one quote. #own.<key> is Brent's page for adding the scope to a quote made on Jobo.
  Rows, links and signatures live on the sheet's Approvals tab, never in this repo. pdfjs/ is pdf.js 4.10.38 (Apache 2.0) to show PDF drawings.
