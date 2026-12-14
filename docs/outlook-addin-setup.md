# Outlook add-in

This is the setup guide for the Read RFQ button. The button lives in Outlook. The page it opens, and the extraction, are this app.

Checked against Microsoft's docs on 14 December 2026. The menus named below are the ones those pages describe. Links are at the end of each section.

## 1. How it works

The manifest is an XML file Outlook reads. It has no extraction logic. It tells Outlook three things: the button label, the icon, and the HTTPS address of the task pane page.

That page is `addin/taskpane.html`, served by this app on the same host as the rest of the tool. Outlook opens it in a side pane when someone clicks **Read RFQ** on an open message.

The page uses Office.js, which Microsoft hosts. While an email is selected, the pane shows that email's subject and sender. It does not extract the fields. The user clicks **Open in tool**. The pane then reads the subject, sender, recipients, date, body, and attachments, and sends one HTTPS POST to `/items` on this same host.

The server stores that email under a random id and returns a URL of the form `https://<host>/?item=<id>`. The URL contains only the id. The pane asks Outlook to open that URL in the default browser. A window opened after the upload is often blocked, so the pane also shows **Open in the browser**. That link is a real click, and it calls the same Outlook browser API.

The tool page loads `GET /items/<id>`, puts the message in the paste box, attaches the PDFs, and runs the same Read email path the page already uses. Opening the page with no `item` parameter does not load a stored email. Paste and PDF drop are unchanged.

The id is 32 cryptographically random bytes. A stored email lasts 15 minutes by default (`ITEM_TTL_MINUTES`) and is then deleted. An unknown or expired id shows the same message on the tool page: send the email again from Outlook. The upload is limited to 40 MB by default (`ITEM_MAX_MB`) because it has no login. Each PDF is still capped at 25 MB.

The store is the memory of the one Node process that accepted the upload. That is safe while this app runs as a single process that stays up for those 15 minutes. It is not safe when the host runs more than one instance, or when it restarts, because the browser can open the page on a process that never received the email. Swap `createMemoryItemStore` in `server.js` for a shared store with the same `put` and `get` methods. Redis is the straightforward swap. A file on disk is not: on a host such as Render the disk is not shared between instances and does not survive a restart.

Inline images, such as a signature logo, are ignored. A cloud link is reported and not read, because Outlook gives the pane a link rather than the file. Another Outlook item attached to the message is reported and not read. A file that is not a PDF is reported and not read. A PDF over 25 MB is reported and not sent. If Outlook cannot hand over a PDF, or the server returns an error, the pane shows that message. An email with no PDF is still sent, and the pane says no PDF was attached. Several PDFs are sent together. The reader uses the first three, and the tool page says so when there are more.

On a work or school mailbox the pane can be pinned. Selecting another email updates the subject and sender and clears the previous link. It does not open the browser until **Open in tool** is clicked again. Pinning is not available on Outlook.com, so on a personal mailbox you open **Read RFQ** again for the next email.

This app has no login. The add-in does not add one. It only opens the URL the server returns. When login is added, require it on the tool page inside `loadStoredItem`, before that page requests the stored email. The add-in does not need to change.

The manifest is the XML add-in-only manifest. That is the file an admin uploads for classic Outlook, new Outlook, Outlook on the web, and Outlook on Mac. The newer unified manifest is not supported in Outlook on Mac yet, and the admin center's add-in upload for this kind of file is the XML manifest.

- [Office Add-ins manifest](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/add-in-manifests)
- [XML manifest](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/xml-manifest-overview)
- [Pinnable task pane](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/pinnable-taskpane)
- [Get an attachment from Outlook](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/get-attachments-of-an-outlook-item)
- [Open a browser window from an add-in](https://learn.microsoft.com/en-us/javascript/api/office/office.ui#office-office-ui-openbrowserwindow-member(1))

## 2. After the tool is deployed

Set one value, then produce the manifest.

1. In the server environment, set `PUBLIC_BASE_URL` to the public address of this app. It must be `https://`, and it must be the site root, with no path. Example: `https://rfq.example.com`. The same name is in `.env.example`.
2. From the project directory, run `npm run manifest`.
3. That writes `addin/manifest.xml`. This file is not committed. Send that file to the admin. Do not send the template.

The host must serve this app over HTTPS with a certificate Outlook will trust. A normal public certificate is what you want. Outlook will not load the pane from an `http://` address. These URLs must answer on that host:

- `/addin/taskpane.html`
- `/addin/icon-16.png`, `icon-32.png`, `icon-64.png`, `icon-80.png`, and `icon-128.png`
- `POST /items` and `GET /items/<id>`

`ITEM_TTL_MINUTES` defaults to 15. `ITEM_MAX_MB` defaults to 40. Set either in the server environment to change them. This launcher does not change the manifest, so an existing install does not need a new upload. Redeploy the web app so the new page and the new routes are the ones Outlook loads. Outlook may keep the old pane script until the pane is closed and opened again.

The user's Outlook also loads Office.js from `https://appsforoffice.microsoft.com`. Their network has to allow that.

Changing the web app does not require a new manifest, as long as the address stays the same. Changing the address, the button, or anything else in the manifest means editing the version in `addin/manifest.template.xml`, running `npm run manifest` again, and asking the admin to upload the new file. Raise the `<Version>` each time the manifest changes. Microsoft's rule is that a manifest change needs a higher version.

- [Update and maintain your Office Add-in](https://learn.microsoft.com/en-us/office/dev/add-ins/publish/maintain-breaking-changes)
- [Deploy updates](https://learn.microsoft.com/en-us/office/dev/add-ins/publish/publish)

## 3. Test it on your own account

You install the manifest yourself. This repo does not sideload it.

You need an HTTPS address Outlook can open. Two ways to get one before the real deployment:

- Put this app on any HTTPS host, including a temporary one. Set `PUBLIC_BASE_URL` to that host, run `npm run manifest`, and sideload that file. This is the same path you will use in production.
- Use `https://localhost` only on your own PC. Outlook accepts localhost for a test, but only over HTTPS, and only if this PC trusts the certificate. This project does not create that certificate. A tunnel that gives you a public `https://` address is the other way to test without the final host. Set `PUBLIC_BASE_URL` to whatever address you actually serve, then generate the manifest. A network shared folder cannot install an Outlook add-in.

Sideload the generated `addin/manifest.xml` from Outlook. Microsoft's current steps for the XML manifest:

1. Open [https://aka.ms/olksideload](https://aka.ms/olksideload). Outlook on the web opens and shows **Add-Ins for Outlook**.
2. In classic Outlook on Windows you can also use **File > Info > Manage Add-ins**. That opens the same dialog in the browser.
3. Select **My add-ins**.
4. Under **Custom Addins**, select **Add a custom add-in**, then **Add from File**. **Add from URL** is no longer available. If you only have a URL, download the file first, then use **Add from File**.
5. Choose `addin/manifest.xml` and accept the prompts.

The button is **Read RFQ**, in the **OMD RFQ** group, on the ribbon of a message you are reading. Open a message and click it. The pane should show the subject and sender, not the extracted fields. Click **Open in tool**. The browser should open the tool page, which shows the fields. If the browser does not open, click **Open in the browser** in the pane. Try one message with a PDF and one without.

On a work or school account, pin the pane and select a different message. The subject and sender should change, and the previous link should disappear. The browser should not open until you click **Open in tool** again. On Outlook.com there is no pin. Click **Read RFQ** on the next message.

Change the id in the page address, or wait until `ITEM_TTL_MINUTES` has passed, and reload. The page should say the link has expired and tell you to send the email again from Outlook. Open the tool with no `item` in the address and confirm paste and PDF drop still work.

A personal Microsoft account can sideload this way. The add-in is tied to the mailbox you were using when you uploaded the file.

In classic Outlook on Windows, a manifest you added by hand can take up to 24 hours to appear because of caching. Outlook on the web and new Outlook usually show it sooner. If it is missing, restart Outlook, and check **My add-ins** to see that **OMD RFQ** is listed. Remove it from that same **Custom Addins** list, using the **...** menu and **Remove**.

- [Sideload Outlook add-ins for testing](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/sideload-outlook-add-ins-for-testing)
- [Pinnable task pane, including the Outlook.com limit](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/pinnable-taskpane)

## 4. What the client's admin does

Send them only the generated `addin/manifest.xml`, after the app is already answering on the address inside that file. Outlook fetches the pane and the icons from that address as soon as a user opens the button. Also tell them which mailboxes should get it: everyone, a group, or a few people. Groups should be top-level. Nested groups are not assigned.

Microsoft's recommended place is **Integrated apps**. For this XML file the steps they publish are:

1. Sign in to the [Microsoft 365 admin center](https://admin.microsoft.com).
2. Select **Show all** if needed, then **Settings > Integrated apps**.
3. Either select **Upload custom apps**, choose **Office Add-in**, and upload the manifest, or select the **Add-ins** link and then **Deploy Add-in**. On **Deploy Add-in**, choose the custom upload and select the manifest file. A URL of the manifest is the other upload choice, if you host the file somewhere Outlook's admin center can fetch.
4. Choose **Entire organization**, **Specific users/groups**, or **Just me**, then finish the deploy. If a permission prompt appears, a global admin has to accept it. This add-in asks only to read the open item.
5. Ask people to restart Outlook.

A new deployment can take up to 24 hours to show for everyone. An update, or turning the add-in on or off, can take up to 72 hours. It often appears sooner. Users may need to relaunch Outlook. The ribbon note on the deploy page says 24 to 72 hours.

This deployment works for Microsoft 365 mailboxes in Exchange Online. It does not deploy to an on-premises Exchange mailbox.

When the manifest changes later, raise `<Version>` in `addin/manifest.template.xml`, run `npm run manifest`, and send the new file. The admin selects the existing add-in and chooses **Update**, then uploads the new manifest. The button text on the add-ins page is **Update** at the bottom right. The web app itself can change at any time without that upload, while the address in the manifest stays the same.

Code changes do not need a new version. A new address, a new permission, or a new button does.

- [Deploy add-ins in the Microsoft 365 admin center](https://learn.microsoft.com/en-us/microsoft-365/admin/manage/manage-deployment-of-add-ins)
- [Integrated apps, including Upload custom apps](https://learn.microsoft.com/en-us/microsoft-365/admin/manage/office-addins)
- [Centralized deployment FAQ, including the 24 hour and 72 hour times](https://learn.microsoft.com/en-us/microsoft-365/admin/manage/centralized-deployment-faq)
- [Requirements for centralized deployment](https://learn.microsoft.com/en-us/microsoft-365/admin/manage/centralized-deployment-of-add-ins)

## 5. People in more than one organisation

An admin deployment belongs to one Microsoft 365 tenant. It does not appear in another company's tenant, and it does not follow someone into a tenant where they are only a guest.

If the same person has a mailbox in two organisations, each organisation's admin deploys the same manifest for that organisation's mailbox. They see the button only in a mailbox whose tenant deployed it.

A personal Outlook.com mailbox is separate from a work tenant. Sideload the manifest on the personal mailbox. The work tenant still needs its own admin deployment.

If many unrelated organisations need it, and you do not want to send each admin a file, the other route is Microsoft Marketplace. That is a publishing process, not something this repo does. One client does not need it.

- [Centralized deployment FAQ](https://learn.microsoft.com/en-us/microsoft-365/admin/manage/centralized-deployment-faq)
- [Deploy and publish Office Add-ins](https://learn.microsoft.com/en-us/office/dev/add-ins/publish/publish)
