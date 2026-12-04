# Siemens Mail Services: Outlook web add-in

Type: web add-in (HTML/JavaScript, Office.js, XML add-in only manifest). No COM/VSTO.
Clients: Outlook (classic) on Windows, (New) Outlook for Windows, Outlook on the web, Outlook for Mac.
Outlook Mobile: not supported (no ribbon commands for this scenario).

Ribbon menu "Mail Services" (read and compose):
- Signature Management (SCMS)
- New mail service request (myIT)
- My mail services (change/cancel) (myIT)

## Variant A (recommended): manifest.xml
Pages open in an Outlook dialog window. Fallback: default browser.
Host via HTTPS: commands.html, commands.js, links.js, dialog.html, assets/*.png
Replace https://ADDIN-HOST.

## Variant B (no own hosting, test only): manifest-variantB-direct.xml
Each entry loads the page directly in the task pane.
- Works only if SCMS and myIT allow being framed and SSO works in the frame. Not verified.
- Icons still need HTTPS URLs: replace https://ICON-HOST/.
- Pages without office.js in a task pane are not a Microsoft-supported pattern. Test only.

## Test
1. npx office-addin-manifest validate manifest.xml
2. Sideload: https://aka.ms/olksideload > My add-ins > Add a custom add-in > From file
