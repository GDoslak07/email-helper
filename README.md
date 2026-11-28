# Email Helper for Outlook: install guide

Your GDI assistant, right inside Outlook. Click an email, and Email Helper shows:
- what the sender wants
- what GDI knows about them
- any to-dos from the email
- a reply written in your style

Type changes like "make it shorter" and it rewrites the reply. The **To-do** tab is your GDI Action Center.

It never sends anything by itself. You always press **Send**.

---

## What you need
- **This file:** `manifest.xml`
- **Your Email Helper code**, which you get from Gray. It looks like `tom-xxxxxxxxxxxx`.
- **Outlook with your work (Microsoft 365) or Outlook.com email.**

## Install (about 5 minutes, once)

1. On the Mac, open **https://aka.ms/olksideload** in Safari or Chrome. Sign in with your **work email** if it asks.
2. After a few seconds, a box called **Add-Ins for Outlook** opens. Click **My add-ins** on the left.
3. Scroll to the bottom to **Custom Addins**. Click **+ Add a custom add-in → Add from File…**
4. Choose `manifest.xml`, click **Install**, and accept the warning. (The warning is normal for add-ins that aren't from Microsoft's store.)
5. Quit Outlook and open it again. It can take a few minutes, sometimes longer, to show up.

> **If step 3 says custom add-ins aren't allowed:** TechDriven's Microsoft 365 is blocking them. Someone with admin
> access can allow it in the Microsoft 365 admin center (Settings → Integrated apps), or install this file for you
> from there.

## First use on the Mac
1. Click any email.
2. Click **Email Helper** in the toolbar above the email. If you don't see it, click **•••** or the **Apps** button.
3. In the panel, open **⚙️ Settings**, type your code and click **Save**. You only do this once. Your iPhone picks it up automatically.
4. Go back to **✉️ Reply**. The reply is written for you.
5. Click **Reply with this**. Outlook's reply window opens with the text already in it. Check it, then press **Send**.

> On the Mac, click the Email Helper button once for each email you want help with.

## On the iPhone
It turns on by itself on the iPhone after you install it on the Mac. Updating the Outlook app helps.
1. Open an email, tap **⋯**, and choose **Email Helper**.
2. Look over the reply. Type changes in the box at the bottom if you want.
3. Tap **Done**, then tap **Reply**. **The reply fills in by itself.**
4. If it doesn't fill in, open Email Helper again, tap **📋 Copy reply**, then **Reply** → hold in the message area → **Paste**.

> The auto-fill only uses a reply you looked at in the last 2 hours, so an old one never shows up by surprise.
> On iPhone, the auto-filled reply goes where your phone's email signature normally goes.

## Good to know
- **Anything in [square brackets]** is something the AI couldn't know, like a time or a price. Fill it in before you send.
- **"Basic mode"** shows up for emails GDI doesn't have, like your iCloud email. The reply is written from that email alone.
- **✅ To-do:** tick a task to finish it. It's the same list as the GDI Action Center everywhere.
- **↻ New draft** writes a fresh reply if you don't like the first one.

## For Gray: running it
- Panel files: **https://gdoslak07.github.io/email-helper** (GitHub repo `GDoslak07/email-helper`). Changes go live a few
  minutes after pushing. Bump the `?v=` numbers in `taskpane.html` / `commands.html` so Outlook picks them up.
- Server: n8n workflow **"GDI — Outlook panel"** (`/webhook/outlook-panel`). It only accepts requests from the GitHub site.
- **Add a person:** in that workflow, open the **"Who is this?"** step and add a line with their code, name,
  `organization_id` and `mailbox_id`, then save and publish. Give them the code and `manifest.xml`.
- **Turn someone off:** delete their line in "Who is this?" and publish.
- Replies come from GDI's own **generate-ai-reply** and **rewrite-email-draft** workflows, so changes to GDI's writing
  rules show up in the panel automatically.
