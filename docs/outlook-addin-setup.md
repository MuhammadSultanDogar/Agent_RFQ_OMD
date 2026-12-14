# Outlook add-in: setup, test and deploy

This guide covers the Outlook add-in for the RFQ Agent. It is for you (Sultan) first. Part 4 is for the client's Microsoft 365 admin.

Nothing in the repo installs, sideloads, registers or publishes the add-in. You do the Microsoft steps by hand.

Contents

1. How it works
2. After you deploy the tool: URL, manifest, hosting
3. Test on your own account
4. The client's admin deploys it
5. Users in more than one organisation
6. What is not verified
7. Test checklist

---

## 1. How it works

### The parts

| Part | What it is | Where it lives |
| --- | --- | --- |
| **Manifest** | One small XML file. It tells Outlook: the add-in name, the ribbon button, and the address of the task pane page. It has no logic. | Made from `addin/manifest.template.xml`. You give it to Outlook (or the admin). |
| **Task pane page** | A web page: `public/addin/taskpane.html`, `taskpane.js`, `taskpane.css`, `attachments.js`. | Served by our tool at `<tool address>/addin/taskpane.html`. |
| **Backend route** | `POST /addin/extract` in `src/addin/routes.js`. It calls the same `buildMessage` and `processEmail` code as the paste page. | Our tool. |
| **Office.js** | Microsoft's script. It lets the page read the open email. | Loaded from Microsoft's server by `taskpane.html`. |

### What happens on a click

1. The user opens an email and clicks **RFQ Agent** on the ribbon. Outlook opens the task pane. The pane is our page, loaded from the address in the manifest.
2. The page shows the subject and sender of the selected email. It does **not** run extraction.
3. The user clicks **Read this email**. The page reads subject, sender, date, body and attachments through Office.js. It downloads each PDF (up to 3).
4. The page sends them to `POST /addin/extract` on our tool. This is the same address as the page, so there is no cross-site (CORS) setup.
5. The backend builds the same message object as the paste page and runs `processEmail`. It sends the result back as JSON. Nothing is stored on the server. Nothing is sent to Ragic.
6. The page shows the result. Warnings are last.

### Pinning and email changes

- The manifest has `SupportsPinning`. The user clicks the pin icon in the pane. A pinned pane stays open when the user selects another email.
- When the selected email changes, Outlook fires an `ItemChanged` event. The pane clears the old result and shows the new subject and sender. It does not run extraction.
- If the event does not fire, the button still reads the email that is selected **at the moment of the click**. So the button is also the manual refresh.
- A result belongs to one email. If the user selects another email while a read is running, the old answer is dropped.

### What it does not do

- It does not log users in. See "Security" below.
- It does not read emails that are attached to the email (`.msg`), or "cloud link" attachments (OneDrive, SharePoint). Outlook gives add-ins no file content for them. The pane tells the user.
- It reads PDFs only. Other files are listed by name.
- It ignores inline images (signature logos).

### What the pane says

The pane shows a clear message for: no email selected, no PDF, several PDFs, inline images (ignored), cloud links, attachments that are too large (limit 25 MB each), attachments Outlook cannot give, and backend errors (no network, timeout, server error).

### Security (read this)

The tool has **no login** today. The add-in does not add one. This means:

- `POST /addin/extract` is open to anyone who knows the address. Each call can cost AI money.
- The page does not know who the user is. The sales rep comes from the email, not from a login.

Before the tool is public, decide how to protect it. Options for later (not built): a shared secret in a header, a network allow-list, or Outlook single sign-on (Office.js can give the page a token that the backend checks). Tell Matt.

---

## 2. After you deploy the tool

### 2.1 Set the address (one value)

The tool's public HTTPS address is one value: `PUBLIC_BASE_URL`. Nothing else holds an address.

1. Deploy the tool. Note its public address, for example `https://rfq.example.com`. (This is only an example.)
2. Set `PUBLIC_BASE_URL` in the host's environment settings. Locally, you can put it in `.env`.
   - It must start with `https://`.
   - It must be the address only. No path. No trailing path like `/app`.
3. Restart the tool.

### 2.2 Make the final manifest

Choose one way:

- **Command:** `node tools/make_addin_manifest.js`. It writes `addin/generated/manifest.xml`. That folder is ignored by Git.
- **From the running tool:** open `<tool address>/addin/manifest.xml`. It returns the manifest made from `PUBLIC_BASE_URL`. If the value is missing, it returns an error that says so.
- **Test host:** `node tools/make_addin_manifest.js --url <address> --out <file>` uses another address. It only writes a file.

Check the file before you use it:

- Search it for `{{`. There must be none.
- Every address in it must be your tool's address. (The XML name spaces `schemas.microsoft.com` and `www.w3.org` are normal.)
- The tests do this check on every run: `node test/addin.test.js`.

### 2.3 Rules for the manifest

- **Never change `<Id>`.** Outlook uses it to know it is the same add-in.
- **Raise `<Version>`** in `addin/manifest.template.xml` every time the manifest changes. Outlook ignores an update with the same version.
- If the **tool address changes**, make a new manifest and have it re-deployed (Part 4). The address is inside the manifest.
- If only the **web page or backend** changes, you do **not** need a new manifest. Microsoft says the same: the web app "can change at any time". See [Deploy Office Add-ins in the admin center](https://learn.microsoft.com/en-us/microsoft-365/admin/manage/manage-deployment-of-add-ins).
- Optional check: Microsoft has a manifest validator (`office-addin-manifest validate`, part of the Office Add-in tooling). It was not run here. It is not part of this repo.

### 2.4 What the hosting must provide

- **HTTPS** with a valid certificate (not self-signed). Outlook will not load an `http://` page. Most hosts (for example Render) give this for free.
- **A stable address.** The address is in the manifest. A new address means a new manifest and a new deployment.
- **Serve the page in a frame.** Outlook shows the pane inside a frame. Do **not** add `X-Frame-Options: DENY` or a `frame-ancestors` rule that blocks Outlook. The tool sets neither today. Check that your host or proxy does not add one.
- **Upload size.** A PDF can be up to 25 MB, and up to 3 are sent. The proxy must allow bodies of about 75 MB or more. The tool's own limit is 50 MB per file.
- **Time.** A read can take up to a minute. The pane waits 150 seconds. The proxy and host time-outs must be at least that. Free hosts that "sleep" make the first call slow. Avoid them for real users.
- **Many users at once.** The tool keeps no state between requests, so it can run on several instances. The limit then is the AI provider's rate limit. Check it.
- **The AI key** (`ANTHROPIC_API_KEY`) in the host's environment settings.
- **The user's PC** needs nothing installed. The pane runs inside Outlook (it uses WebView2 on Windows).
- **Outlook version.** The add-in needs Mailbox requirement set **1.8** (for reading attachment content). Microsoft's [requirement set table](https://learn.microsoft.com/en-us/javascript/api/requirement-sets/outlook/outlook-api-requirement-sets) shows:
  - **Supported (1.8 or higher):** Outlook on the web and new Outlook with Exchange Online; classic Outlook for Windows with a Microsoft 365 subscription; Outlook 2021 and 2024 retail or LTSC; Outlook on Mac (new UI, and classic UI).
  - **Not supported:** Exchange **on-premises** mailboxes (2016, 2019, Subscription Edition support only up to 1.5). Outlook on **Android and iOS** (up to 1.5). The pane shows "This Outlook is too old" in these cases.
  - Ask the client which Outlook apps and which mailbox type they use. Check the table again before you promise support, because Microsoft changes it.

---

## 3. Test on your own account

Use your own Microsoft 365 account. Do this through the Outlook interface.

### 3.0 Before the tool is deployed

You have three options. None needs the client.

**A. Check the pane logic without Outlook (no cost, no account).**

```
node tools/addin_dev/server.mjs
```

Open `http://localhost:3778/addin/test.html`. It loads the real pane code with a fake `Office` object and a fake AI step. It never calls the AI. Use the browser console: `__fake.select({id:'A', subject:'Test', fromName:'Matt', fromEmail:'matt@odonnellmetaldeck.com', body:'Hello', attachments:[]})`, then `OmdPane.init({host:'Outlook'})`. This tests the page. It does **not** test Outlook. Stop it with Ctrl+C.

**B. Deploy to a staging host early.** This is the best test. Put the tool on a host with HTTPS (for example a free Render service). Set `PUBLIC_BASE_URL` to its address. Then follow 3.1. Later you move to the real address, make a new manifest, and add it again.

**C. HTTPS tunnel to your own PC.** Run the tool locally. Use a tunnel service that gives a public HTTPS address (for example Cloudflare Tunnel or ngrok). Set `PUBLIC_BASE_URL` to the tunnel address. Follow 3.1. Notes:
- Use this for testing only. Your PC must stay on.
- Free tunnel addresses often change when you restart. Then you must make a new manifest and add it again.
- Real emails then cost real AI money, because you run the real tool.

### 3.1 Add the add-in to your Outlook

Source: [Sideload Outlook add-ins for testing](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/sideload-outlook-add-ins-for-testing).

1. Make the manifest (2.2) with the address you are testing.
2. In a browser, go to `https://aka.ms/olksideload`. Outlook on the web opens. The **Add-Ins for Outlook** dialog appears after a few seconds. (In classic Outlook for Windows you can also use **File > Info > Manage Add-ins**.)
3. Select **My add-ins**.
4. At the bottom, in **Custom Addins**, select **Add a custom add-in**, then **Add from File**.
   - **Add from URL** no longer exists. To use a URL, open `<tool address>/addin/manifest.xml` in a browser, save the file, then use **Add from File**.
5. Choose the manifest file. Accept the prompts.
6. The add-in is added to your account. It also shows in the Outlook desktop apps for that account.
   - In **classic Outlook for Windows** it can take **up to 24 hours** to appear. This is a cache.
   - New Outlook and Outlook on the web are usually faster.

### 3.2 Use it

1. Open an email (in the reading pane or in its own window). The add-in only shows for emails you read. It does not show when you write an email.
2. Find the **OMD** group and the **RFQ Agent** button on the ribbon. It can be under **Apps** or the **...** (more) menu, depending on your Outlook. If you cannot find it, look in the **Add-Ins for Outlook** dialog (3.1) to check that the add-in is listed and turned on. Microsoft's sideload page also points to "Use add-ins in Outlook" for locating a sideloaded add-in.
3. Click it. The pane opens.
4. Click the **pin** icon in the pane to keep it open.
5. Select a different email. The pane must clear and show the new subject and sender.
6. Click **Read this email**.

### 3.3 When you change something

- **Page or backend change:** redeploy the tool. Close and reopen the pane. No new manifest.
- **Manifest change:** raise `<Version>`, make a new manifest, remove the old add-in (in the dialog: **...** next to it > **Remove**), add the new file. Outlook may take time to show the change.

### 3.4 Limits of this test

- It tests only **your** account. It does not prove the admin deployment works.
- Sideloading may be blocked by your organisation's policy. If so, you will see an error. Ask your admin, or use a test tenant.
- Add-ins cannot be sideloaded directly on Outlook mobile. Mobile is not covered here.

---

## 4. The client's admin deploys it

Sources: [Deploy Office Add-ins in the Microsoft 365 admin center](https://learn.microsoft.com/en-us/microsoft-365/admin/manage/manage-deployment-of-add-ins), [Manage add-ins in the admin center](https://learn.microsoft.com/en-us/microsoft-365/admin/manage/manage-addins-in-the-admin-center), [Test and deploy Microsoft 365 Apps](https://learn.microsoft.com/en-us/microsoft-365/admin/manage/test-and-deploy-microsoft-365-apps).

### 4.1 What you send to the admin

- The **manifest file** (`manifest.xml`, made in 2.2 from the real address). Or the manifest address `<tool address>/addin/manifest.xml`. The admin portal accepts either a file or a URL.
- A short note that says:
  - What it does: reads the open email (subject, sender, date, body, and PDF attachments) when the user clicks the button. It sends them to our tool over HTTPS. Our tool uses an AI service to read them. Nothing is stored by the add-in or sent to Ragic.
  - Permission: **ReadItem** (read the current email). It cannot write, send or delete.
  - Where the data goes: the tool's address (and the AI provider). The admin may need to review this.
  - Who should get it: for example a group of the sales team.
  - Needs: Outlook with Mailbox 1.8 (Microsoft 365 Outlook, new Outlook, or Outlook on the web). Not Exchange on-premises.
  - Support contact. Also the help page: `<tool address>/addin/help.html`.
- Tell the admin it is a **custom (line-of-business) add-in**, not a Marketplace add-in.

### 4.2 What the admin does

1. Sign in to the Microsoft 365 admin center.
2. Select **Show all > Settings > Integrated apps**.
3. Select the **Add-ins** link near the top.
4. Select **Deploy Add-in**, then **Next**.
5. Choose to upload a custom add-in. Upload the manifest file, or give its URL. Select **Upload**.
6. Choose who gets it: **Everyone**, **Specific users/groups**, or **Just me**. Microsoft advises groups. Microsoft also advises a phased rollout: first a small test group and IT, then more users, then all.
7. Select **Deploy**.

### 4.3 How long it takes

Microsoft says add-ins can take **24 to 72 hours** to appear on the ribbon. Users may need to restart Outlook. Plan for this. Tell users when it is ready.

### 4.4 When the manifest changes

- The admin must **upload the new manifest**. In the add-in list: select the add-in and choose **Update** (bottom right). Users get it the next time they start Outlook.
- You must have raised `<Version>`.
- **A web page or backend change needs nothing from the admin.**
- If the **tool address** changes, this is a manifest change. Avoid it. Use a stable domain from the start.
- Keep the permission at **ReadItem**. Microsoft says a manifest update normally does not change permissions. A permission change is a bigger step for the admin. Do not do it without telling them.

---

## 5. Users in more than one organisation

Microsoft's pages used here do not describe this case in detail. Treat the points below as the options, and check them with a real test before you promise anything.

An add-in is attached to a **mailbox** (an account). It is not attached to the person. A user with mailboxes in two organisations needs the add-in on each mailbox.

Options:

1. **Each organisation's admin deploys the same manifest** (Part 4). Works well when each client has its own admin. All organisations use the same tool address. You maintain one tool and one manifest. Each admin must act on every manifest change.
2. **Publish in Microsoft Marketplace** (AppSource). Admins then add it from the Marketplace, and updates reach everyone **without** each admin acting. This needs a Partner Center account, a Microsoft review, a privacy policy, and support pages. It is more work and is public. See [Publish your Office Add-in](https://learn.microsoft.com/en-us/office/dev/add-ins/publish/publish). Choose this only if there will be many organisations.
3. **Users sideload it themselves** (3.1). Only for testing or a few people. It does not scale. Policy may block it.
4. **A separate staging add-in and a production add-in.** Use another `<Id>` and a different address for staging. This keeps tests away from users.

Also note:

- Users with **non-Microsoft mailboxes** (Gmail, IMAP) cannot use this add-in.
- **Guest users** and **shared mailboxes**: the manifest has `SupportsSharedFolders` (Mailbox 1.13). This is **not tested**. Behaviour for guests and delegates is not verified. See [Delegate access](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/delegate-access).
- The tool has no login, so it cannot tell which organisation a user belongs to. If a client wants only its own staff to use the tool, you must add authentication later (for example Outlook single sign-on, with a check of the tenant ID). It is not built.

---

## 6. What is not verified

I could not run the add-in inside Outlook. These items are unverified until you test them:

- That Outlook accepts the manifest (the XML is well-formed, and it follows the structure in Microsoft's sample, but the Microsoft validator was not run).
- The ribbon button: where it shows in each Outlook (classic, new, web, Mac), and its icon.
- Pinning, and the `ItemChanged` event, in each Outlook client. The code has a fallback (the button always reads the current email).
- What Outlook returns for `item.from.emailAddress` (the code lowercases it) and `dateTimeCreated`.
- That `getAttachmentContentAsync` returns base64 for real PDFs, for every kind of attachment (including PDFs in forwarded emails).
- Attachments that Outlook cannot give (cloud links, attached emails, blocked files). The pane has messages for them. The real Outlook results were not seen.
- Large attachments over a slow network. The limits are 25 MB per PDF and 3 PDFs.
- Shared mailboxes, delegates and guest users.
- Behaviour behind the real host: time-outs, upload limits, headers.
- Real AI behaviour. No test calls the AI. The real `processEmail` was tested only with a very short email that skips the AI.
- Organisation policies that block sideloading or add-ins.

What **was** tested (offline, no AI): the manifest builds and is valid XML; the address check; no hardcoded addresses; attachment sorting; the backend route (including 40 parallel requests that must not mix results); the pane in a browser with a fake Office object (select, switch, slow answer then switch, no email, backend error, many and large PDFs, unreadable attachment, narrow width). Run `node test/addin.test.js` and `npm test`.

---

## 7. Test checklist

Use a real email with a PDF, in your own account.

- [ ] `PUBLIC_BASE_URL` is set. The manifest has no `{{` and only your address.
- [ ] Add-in added with **Add from File**. The button **RFQ Agent** shows on a read email.
- [ ] It does **not** show when you write a new email.
- [ ] Click it. The pane opens with the subject, sender and date of the open email.
- [ ] Nothing is extracted until you click **Read this email**.
- [ ] Pin the pane. Select another email. The pane clears and shows the new subject and sender.
- [ ] Select another email while a read is running. The old result does not appear.
- [ ] Click **Read this email** on an email with **one PDF**. You get the job record and the Job Name from the PDF.
- [ ] Email with **no PDF**: you get a clear message.
- [ ] Email with **several PDFs** (4 or more): the message says which were sent.
- [ ] Email with a **signature logo**: it is ignored (no message about a PDF).
- [ ] Email with a **OneDrive/SharePoint link**: the message says it cannot be read.
- [ ] A **very large PDF**: the message says it is too large.
- [ ] Stop the tool (or go offline) and click the button: the message says the tool cannot be reached.
- [ ] Select nothing (empty folder): the message says no email is selected.
- [ ] Compare the result to the paste page for the same email. It must match.
- [ ] The paste page and PDF drop page still work as before.
- [ ] Try in **Outlook on the web**, new Outlook, and classic Outlook, if you have them.

---

## Links used

- [Pinnable task pane](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/pinnable-taskpane)
- [Get attachments of an Outlook item](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/get-attachments-of-an-outlook-item)
- [AttachmentDetails](https://learn.microsoft.com/en-us/javascript/api/outlook/office.attachmentdetails)
- [Add-in commands for Outlook](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/add-in-commands-for-outlook)
- [Sideload Outlook add-ins for testing](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/sideload-outlook-add-ins-for-testing)
- [Deploy Office Add-ins in the Microsoft 365 admin center](https://learn.microsoft.com/en-us/microsoft-365/admin/manage/manage-deployment-of-add-ins)
- [Manage add-ins in the Microsoft 365 admin center](https://learn.microsoft.com/en-us/microsoft-365/admin/manage/manage-addins-in-the-admin-center)
- [Test and deploy Microsoft 365 Apps](https://learn.microsoft.com/en-us/microsoft-365/admin/manage/test-and-deploy-microsoft-365-apps)
- [Publish your Office Add-in](https://learn.microsoft.com/en-us/office/dev/add-ins/publish/publish)
- [Outlook API requirement sets](https://learn.microsoft.com/en-us/javascript/api/requirement-sets/outlook/outlook-api-requirement-sets)
- [Outlook add-ins overview](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/outlook-add-ins-overview)
- [Delegate access and shared folders](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/delegate-access)
- [Browsers and webviews used by Office Add-ins](https://learn.microsoft.com/en-us/office/dev/add-ins/concepts/browsers-used-by-office-web-add-ins)
- [Sample manifest (Microsoft)](https://github.com/OfficeDev/Office-Add-in-samples/blob/main/Samples/outlook-set-signature/manifest.xml)
