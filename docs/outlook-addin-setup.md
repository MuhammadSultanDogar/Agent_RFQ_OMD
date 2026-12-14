# Outlook add-in

This is the setup guide for the Read RFQ button. The button lives in Outlook. The page it opens, and the extraction, are this app.

Checked against Microsoft's docs on 14 December 2026. The menus named below are the ones those pages describe. Links are at the end of each section.

## 1. How it works

The manifest is an XML file Outlook reads. It has no extraction logic. It tells Outlook three things: the button label, the icon, and the HTTPS address of the task pane page.

That page is `addin/taskpane.html`, served by this app on the same host as the rest of the tool. Outlook opens it in a side pane when someone clicks **Read RFQ** on an open message.

The page uses Office.js, which Microsoft hosts, to read the message that is open: subject, sender, recipients, date, body, and attachments. It then sends one HTTPS POST to `/extract/item` on this same host. The server runs the same extraction as a paste or a dropped PDF and returns the fields. The pane shows those fields.

Each click is its own request. The server does not remember the last email, and it does not write a shared file. The result is returned only to the request that sent the email.

Inline images, such as a signature logo, are ignored. A cloud link is reported and not read, because Outlook gives the pane a link rather than the file. Another Outlook item attached to the message is reported and not read. A file that is not a PDF is reported and not read. A PDF over 25 MB is reported and not sent. If Outlook cannot hand over a PDF, or the server returns an error, the pane shows that message. An email with no PDF is still read, and the pane says no PDF was attached. Several PDFs are sent together. The reader uses the first three, and the pane says so when there are more.

On a work or school mailbox the pane can be pinned. Selecting another email then replaces the result with that email. Pinning is not available on Outlook.com, so on a personal mailbox you open **Read RFQ** again for the next email.

This app has no login. The add-in does not add one. The pane calls the extract endpoint the same way the web page does.

The manifest is the XML add-in-only manifest. That is the file an admin uploads for classic Outlook, new Outlook, Outlook on the web, and Outlook on Mac. The newer unified manifest is not supported in Outlook on Mac yet, and the admin center's add-in upload for this kind of file is the XML manifest.

- [Office Add-ins manifest](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/add-in-manifests)
- [XML manifest](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/xml-manifest-overview)
- [Pinnable task pane](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/pinnable-taskpane)
- [Get an attachment from Outlook](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/get-attachments-of-an-outlook-item)

## 2. After the tool is deployed

Set one value, then produce the manifest.

1. In the server environment, set `PUBLIC_BASE_URL` to the public address of this app. It must be `https://`, and it must be the site root, with no path. Example: `https://rfq.example.com`. The same name is in `.env.example`.
2. From the project directory, run `npm run manifest`.
3. That writes `addin/manifest.xml`. This file is not committed. Send that file to the admin. Do not send the template.

The host must serve this app over HTTPS with a certificate Outlook will trust. A normal public certificate is what you want. Outlook will not load the pane from an `http://` address. These URLs must answer on that host:

- `/addin/taskpane.html`
- `/addin/icon-16.png`, `icon-32.png`, `icon-64.png`, `icon-80.png`, and `icon-128.png`
- `POST /extract/item`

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

The button is **Read RFQ**, in the **OMD RFQ** group, on the ribbon of a message you are reading. Open a message, click it, and the pane should show the fields. Open one with a PDF and one without.

On a work or school account, pin the pane and select a different message. The pane should read the new message. On Outlook.com there is no pin. Click **Read RFQ** on the next message.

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
