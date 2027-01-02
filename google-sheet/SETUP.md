# Connect the church app to Google (free, about 20 minutes)

When you finish these steps, everything an admin changes in the app reaches every member's phone.
Prayer requests, "I'm coming" taps, quiz scores and VBS registrations are also saved.
It all costs ₹0, because it uses a free Google account.

You need a computer (a laptop is easiest) and the file **Code.gs** that came with this guide.

---

## Step 1. Make a church Gmail account (5 minutes)

1. Open **https://accounts.google.com/signup** in a private or incognito window.
2. Make an account just for the church, for example `csidevakottai.app@gmail.com`.
3. Write the email and password on paper and give a copy to the presbyter or church secretary.
   That way the church keeps control, not one person.

From now on, stay signed in to **this** church account for every step below.

## Step 2. Make the Google Sheet (1 minute)

1. Open **https://sheets.new**. A new empty sheet opens.
2. Click "Untitled spreadsheet" at the top left and name it **CSI Devakottai App**.

## Step 3. Paste the app's script (3 minutes)

1. In the sheet's menu, click **Extensions → Apps Script**. A new tab opens with some text in it.
2. Select all of that text and delete it.
3. Open **Code.gs**, copy all of it, and paste it into the empty box.
4. Near the top you'll see this line:
   `const ADMIN_PASSWORD = 'change-this-password';`
   Replace `change-this-password` with a password of your own, keeping the quote marks.
   For example: `const ADMIN_PASSWORD = 'Devakottai#2027';`
   Admins type this password in the app. Only share it with admins.
5. Click the **💾 Save** icon.

## Step 4. Allow it once (2 minutes)

1. At the top, find the box that says `doGet` or `myFunction`. Choose **setup** in it, then click **▶ Run**.
2. Google asks for permission. Click **Review permissions**, then choose the church account.
3. You may see "Google hasn't verified this app". This is normal for your own script.
   Click **Advanced → Go to (project name) (unsafe)**, then **Allow**.
   The script belongs to you, and it only touches this sheet and a "CSI Church App Photos" folder in the church Drive.
4. Go back to the sheet. You'll see new tabs at the bottom: data, counts, pending_prayers, vbs_registrations and quiz_scores.

## Step 5. Publish it as a web app (3 minutes)

1. In the Apps Script tab, click the blue **Deploy** button, then **New deployment**.
2. Click the ⚙️ gear next to "Select type" and choose **Web app**.
3. Fill it in like this:
   - Description: `church app`
   - Execute as: **Me** (the church account)
   - Who has access: **Anyone**
4. Click **Deploy**, then copy the **Web app URL**. It starts with `https://script.google.com/macros/s/...` and ends with `/exec`.
5. **Send me that link.** I'll put it in the app, and the app goes live for everyone.

---

## What is private and what is public

| Saved in | Who can see it |
|---|---|
| **data** tab (events, notices, photos list, verses…) | Everyone who uses the app. With Members only on, the photos and names go to approved members only |
| **counts** tab ("I'm coming", "Praying" numbers) | Everyone, as numbers only |
| **pending_prayers** tab | Admins only, until an admin approves a request |
| **vbs_registrations** tab (children's names, parents' phone numbers) | **Admins only. Never sent to members.** |
| **pending_comments**, **pending_posts** tabs and the "CSI Church App Waiting Photos" Drive folder | Admins only, until an admin approves them. Photos that are not approved go to the Drive bin |
| **comments**, **posts** tabs | Everyone, after an admin approves. With Members only on: approved members |
| **members** tab (names of people who asked to join) | Admins only |
| **history** tab (what admins added, changed or deleted, and when) | Admins only |
| **quiz_scores** tab | Top 10 names and scores appear on the leaderboard |

Photos go into a Drive folder called "CSI Church App Photos". Each photo can be seen by anyone with its link, which the app needs in order to show it.
Google gives a free account 15 GB, which is thousands of phone photos.

## Later: if you change the script

If you ever edit Code.gs, for example to change the password, click **Deploy → Manage deployments → ✏️ Edit**.
Set Version to **New version**, then click **Deploy**. The app link stays the same.

## Updating to a newer Code.gs

1. Open the church Google Sheet → **Extensions → Apps Script**.
2. Near the top, copy your password from the line `const ADMIN_PASSWORD = '...'` and keep it somewhere safe.
3. Select all the text, delete it, and paste the whole new **Code.gs**.
4. Put your password back in the same line, then click 💾 **Save**.
5. Choose **setup** in the box at the top, click **▶ Run**, and allow it if Google asks.
6. Click **Deploy → Manage deployments → ✏️ Edit**, set Version to **New version**, then click **Deploy**.

## Photos tab: member posts and comments

Members can post a thought with up to 3 photos, and comment on photos. Nothing is shown to others until an admin approves it in
**More → Admin → Approve posts and comments**. An admin can also remove a post or comment later. What an admin posts shows at once.
To stop misuse, one phone can send 5 posts and 30 comments a day, and the whole church 40 posts and 300 comments a day.

## Members only: approval by name

**Admin → Tools → Members only** closes the church photos, birthdays, prayer requests and names to outsiders. People tap the church
link from the WhatsApp group, type their name, and an admin approves them once per phone in **Admin → Approve**. The Sheet itself
refuses other phones. When you turn it on, older photos get new links, a few at a time: keep the app open until it says none are left.
The old files stay in the Drive folder "CSI Church App Photos", but private. Do not delete the newer copies with the same name.

## History of changes

**Admin → Tools → History of changes** shows what was added, changed or deleted in the app, and when. A deleted item has a
**Put it back** button. It starts from the day this Code.gs is published; earlier changes are not in it.

- All admins use one password, so it can't show who made a change.
- Changes are kept for one year. Members' prayer requests, comments and posts can be put back for 30 days, then their words are erased.
- Changes typed straight into the Google Sheet are not recorded.

The photo list can now hold about 1,000 photos (it was about 200).

---

# Part 2. Phone notifications (free, about 15 minutes)

When this part is done, an admin can type a message in the app and tap **Send to all phones**.
Every member who tapped **Turn on notifications** gets it like a WhatsApp alert.
It uses Google's free Firebase service (the free "Spark" plan), so there's no card and no bill.

Stay signed in to the **church Gmail** for all these steps.

## Step 6. Make a Firebase project (3 minutes)

1. Open **https://console.firebase.google.com** and click **Create a project** (or **Add project**).
2. Name it `csi-devakottai`, then click Continue.
3. Turn **off** Google Analytics, because it isn't needed. Click **Create project**, wait, then click **Continue**.

## Step 7. Register the app and send me two things (5 minutes)

1. On the project home page, click the **</>** (Web) icon under "Get started by adding Firebase to your app".
2. App nickname: `church app`. Leave "Firebase Hosting" **unticked**. Click **Register app**.
3. You'll see a box of code containing `const firebaseConfig = { apiKey: "...", ... }`.
   **Copy that whole `firebaseConfig` block and send it to me.** It isn't secret.
4. Click the ⚙️ gear at the top left → **Project settings** → **Cloud Messaging** tab.
5. Scroll to **Web Push certificates** and click **Generate key pair**.
   **Copy the long key that appears and send it to me.** This isn't secret either.

## Step 8. Give the Google Sheet permission to send (5 minutes)

This key **is secret**. Never send it to anyone or post it in WhatsApp. It only goes into the church's own script.

1. In Firebase, go to ⚙️ → **Project settings** → **Service accounts** tab.
2. Click **Generate new private key**, then **Generate key**. A small file downloads, with a name like `csi-devakottai-firebase-adminsdk-....json`.
3. Open that file in Notepad (on a Mac, TextEdit) and copy **everything** in it.
4. Go back to the **Apps Script** tab from Part 1. Click ⚙️ **Project Settings** in the left bar.
5. At the bottom, under **Script Properties**, click **Add script property**.
   - Property: `FIREBASE_KEY`
   - Value: paste everything you copied.
   Click **Save script properties**.
6. Click **< >** Editor in the left bar. Make sure the latest **Code.gs** is pasted there; if I sent you a newer one, paste it again and click 💾 Save.
7. Choose **testNotification** in the function box and click **▶ Run**. Allow access if Google asks.
   The log at the bottom should say `"ok":true`. It sends nothing until phones have signed up.
8. Choose **setup** in the function box and click **▶ Run**. Allow access if Google asks (it asks once more because the automatic notifications need a timer).
   The log should say `Done. Automatic notifications are on.`
9. Click **Deploy → Manage deployments → ✏️ Edit**, set Version to **New version**, then click **Deploy**.
10. Delete the downloaded key file from your computer.

## Step 8b. Automatic notifications (nothing to do after setup)

Running **setup** once (step 8 above) turns these on. They're free and run by themselves every 10 minutes, in Indian time:

| When | What | Who gets it |
|---|---|---|
| About 10 minutes after an admin adds it | New event, notice, Home story, sermon, choir video, photos, Bible story, memory verse | Everyone who chose it |
| About 10 minutes after an admin saves the quiz | "A new Bible quiz is out" (at most once every 3 days) | Kids and parents |
| When VBS dates are set for the coming year | "VBS registration is open" | Kids and parents |
| Saturday, 6 PM | Sunday service reminder with the Sunday times | Everyone who chose it |
| Every day, 5 PM | Reminder for tomorrow's events | Only people who tapped **I'm coming** |
| Every day, 7 AM | Birthday and anniversary wishes | The person (if they added their day in **More → Notifications**), and a "today in our church" note from the Birthdays list |
| Monday, 8 AM | Quiz winner of the week | Kids and parents |
| When it happens | "Your prayer request is on the prayer list" and "Someone prayed for your request" | Only the person who sent the request |
| About 10 minutes after a member sends one | "New prayer request to approve" | Admin phones only |
| Every day, 8 PM, only if something is new | Summary: new VBS registrations, new "I'm coming", prayer requests waiting | Admin phones only |

Members choose which ones they want in **More → Notifications**. An admin phone is one where an admin has logged in to Admin;
log in once on your phone **after** turning on notifications, so it gets the admin alerts.

To see every automatic message on admin phones right now, choose **testAutoAlerts** in the function box and click **▶ Run**.

## How members turn it on

- **Android:** open the app and tap **Turn on notifications** on the home page (or in **More → Notifications**), then **Allow**.
- **iPhone:** this only works on iPhones with **iOS 16.4 or newer**, and only when the app is added to the Home Screen first
  (Safari → Share → Add to Home Screen). Open the app from the Home Screen icon, then tap **Turn on notifications**.

## How admins send

More → Admin → **Send a notification to all members**. Type a short title and message, choose which page opens when it's tapped,
choose who gets it (**Everyone**, **Kids and parents**, or **Admins only**), then tap **Send to all phones**.
Messages sent to **Everyone** reach every phone with notifications on, whatever they chose, so keep them for important news.

---

# Part 3. Helper chat with free Google AI (about 5 minutes)

The **Ask the helper** page answers members' questions about service times, events and the Bible.
It uses Google's free Gemini AI. No card or payment is needed.

## Step 9. Get a free Gemini key (2 minutes)

This key **is secret**, like the Firebase key. Never send it to anyone or post it in WhatsApp, and never paste it into the app.

1. Sign in with the **church Gmail** and open **aistudio.google.com**.
2. Click **Get API key**, then **Create API key**. Accept the terms if asked.
3. Copy the key. It is a long line that starts with `AIza`.

## Step 10. Put the key into the church script (3 minutes)

1. Open the church Google Sheet → **Extensions → Apps Script**.
2. Paste the newest **Code.gs** over the old one and click 💾 **Save**.
3. Click ⚙️ **Project Settings** → **Script Properties** → **Add script property**.
   - Property: `GEMINI_KEY`
   - Value: paste the key.
   Click **Save script properties**.
4. Click **< >** Editor, choose **testChat** in the function box and click **▶ Run**. Allow access if Google asks.
   The log should show `"ok":true` and a short hello.
5. Click **Deploy → Manage deployments → ✏️ Edit**, set Version to **New version**, then click **Deploy**.

That's it. Open **More → Ask the helper** in the app and ask a question.

**Good to know**
- The free plan has a daily limit. The script also stops at 400 questions a day (change `CHAT_DAILY_LIMIT` at the top of Code.gs). When the limit is reached, the app says "try again tomorrow" and shows the service times and events it already knows.
- On the free plan Google may use the chats to improve its AI. The app tells members not to type private details and to use the Prayer page for prayer needs.
- Until the key is added, the helper still answers simple questions (service times, events, contact) from the app's own information.
