SITE LOG - offline site-visit logger

FILES
  index.html    the logger (open this on the phone)
  compile.html  drop in one or more ZIPs -> one Excel file
  sw.js, manifest.json, icon-*.png, lib/   needed for offline use + install

PUT IT ONLINE ONCE (any static host over https works)
  Easiest: go to app.netlify.com/drop and drag the unzipped folder onto the page.
  Alternatives: GitHub Pages, Cloudflare Pages.
  You get a link like https://something.netlify.app

ON EACH PHONE (do this while you have internet)
  1. Open <link>/index.html
  2. iPhone (Safari): Share > Add to Home Screen.  Android (Chrome): menu > Install app.
  3. Open it once from the home screen. From then on it works with no signal.
  Use the home-screen icon rather than a browser tab: iOS can clear data of
  plain browser tabs that go unused for a few days.

ON SITE
  Pick level, build or type the tag name (e.g. B2-ND-FCU-06), write the remarks, take photos (as many as needed), Save entry.
  At the end: Send > Prepare ZIP > Share (WhatsApp) or Download.
  Entries stay on the phone until you press "Start a new visit".

BACK AT THE DESK
  Each ZIP holds data.json, entries.csv (readable in Excel) and a photos/ folder.
  Put all the ZIPs in one folder, then either:
   a) Script:   pip install openpyxl pillow
                python compile_zips.py zips_folder -o Report.xlsx --per-sheet 4
   b) Browser:  open <link>/compile.html and drop the ZIPs in.
  Same entry sent twice is detected and skipped.
