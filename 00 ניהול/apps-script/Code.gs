// Serves the site from the fixed-name HTML file in Drive ("אבני דרך בהתמחות.html").
// Publishing a new site version only needs a new version of that Drive file
// (Manage versions keeps the same file ID); this script and its deployment stay unchanged.

// The Drive file ID of "אבני דרך בהתמחות.html" (the part between /d/ and /view in its link).
const SITE_FILE_ID = '1d9xdZSV-x4yvYEnfcPaz4YNx2a9cJHU-';

function doGet() {
  let html;
  try {
    html = DriveApp.getFileById(SITE_FILE_ID).getBlob().getDataAsString('UTF-8');
  } catch (err) {
    console.error('Could not read the site file ' + SITE_FILE_ID + ' from Drive: ' + err);
    return HtmlService.createHtmlOutput(
      '<p dir="rtl" style="font-family:Arial,sans-serif;padding:24px">האתר אינו זמין כרגע. נסו שוב בעוד כמה דקות.</p>'
    ).setTitle('אבני דרך בהתמחות');
  }
  // The viewport tag is required, otherwise phones render the page zoomed out.
  return HtmlService.createHtmlOutput(html)
    .setTitle('אבני דרך בהתמחות')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
