# Email Helper: an AI side panel for Outlook

A panel on the right side of Outlook. Each time you click an email, it:

- **Writes a suggested reply** in your voice, using your notes and what it knows about the sender
- **Adds any tasks to a to-do list** (with due dates), linked back to the email
- **Remembers each contact**: notes about them and a short history of past emails
- **Lets you chat to change the reply** ("make it shorter", "tell him Tuesday works") or ask questions about the email

**Safe by design**
- It **never sends anything**. "Reply with this" opens Outlook's normal reply window, and you press Send yourself.
- It can **only read the one email that's open**. It can't delete, move or send email, or look through your mailbox.
- Your notes, contacts and to-dos stay **on your computer**. The open email goes through the family server to Anthropic's AI so a reply can be written, and it isn't saved on the server.

---

## Install it (5 minutes)

You need two things from whoever set this up: the **`manifest.xml` file** and the **access code**.

1. **Add it to Outlook**
   - **New Outlook, Outlook on the web, or Outlook.com:** go to **https://aka.ms/olksideload**.
     Click **My add-ins**, scroll down to **Custom Addins**, then click **+ Add a custom add-in → Add from File…** and choose `manifest.xml`.
   - **Classic Outlook for Windows:** go to **Home → Get Add-ins** (or **File → Manage Add-ins**), then **My add-ins → + Add a custom add-in → Add from file**.
   - **Outlook for Mac:** go to **Get Add-ins → My add-ins → Add a custom add-in → Add from file**.
2. **Open it.** Click any email, then click **Email Helper**. It's on the ribbon, or under the **Apps** / **…** menu above the email.
3. **Pin it.** Click the **📌 pin** at the top of the panel so it stays open as you move between emails.
4. **Set it up.** In **⚙️ Settings**, type the **access code**. Then fill in **Your name**, **What you do**,
   **How you like to write**, **Signature** and **Things it should know**. The more you put in, the better the replies get. Everything saves automatically.

> Using a **work** email? Your company's IT may block custom add-ins. Personal Outlook.com and
> Microsoft 365 Family/Personal accounts work fine.

## Using it
- **Click an email.** A draft reply, a one-line summary and any tasks appear.
- **Reply with this** / **Reply all** opens the reply window with the text filled in. Check it, then press Send.
- **Chat box:** type changes in plain English, or tap a quick button.
- **Anything in [square brackets]** is something the AI couldn't know, like a time or a price. Fill it in before you send.
- **👤 About [person]:** notes here are used every time that person writes to you.
- **✅ To-do:** tick tasks off, or click a task's email link to jump back to the original email.
- **Settings → Show backup** copies your notes, contacts and to-dos. Do this now and then.

## Troubleshooting
| Problem | Fix |
|---|---|
| "Access code was not accepted" | Re-type the code in Settings. Ask the person who runs it if it changed. |
| "Could not reach the server" | Check your internet connection. If it keeps happening, tell the person who runs it. |
| Panel closes when switching emails | Click the 📌 pin at the top of the panel. |
| Can't find the button | In new Outlook it's under the **Apps** icon or the **…** menu on an open email. |

---

## For the person running it (n8n)
- The panel's files are hosted at **https://gdoslak07.github.io/email-helper** (GitHub repo `GDoslak07/email-helper`).
- AI requests go to the n8n workflow **"Email Helper (Outlook side panel)"**. Its address is set in `config.js`.
- The Anthropic API key is stored as an **Anthropic credential in n8n**, never in the add-in.
- **To change the access code:** open the workflow, edit the **Access code OK?** node, then save. Everyone then has to type the new code.
- **Costs** go on your Anthropic account, roughly a cent per email. Set a monthly limit at console.anthropic.com → Billing.
- Only the Sonnet and Haiku models are allowed, and replies are capped in length, so the server can't be used for big jobs.
- Successful runs aren't saved in n8n's history, so nobody's emails sit on the server.
