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
| **data** tab (events, notices, photos list, verses…) | Everyone who uses the app |
| **counts** tab ("I'm coming", "Praying" numbers) | Everyone, as numbers only |
| **pending_prayers** tab | Admins only, until an admin approves a request |
| **vbs_registrations** tab (children's names, parents' phone numbers) | **Admins only. Never sent to members.** |
| **quiz_scores** tab | Top 10 names and scores appear on the leaderboard |

Photos go into a Drive folder called "CSI Church App Photos". Each photo can be seen by anyone with its link, which the app needs in order to show it.
Google gives a free account 15 GB, which is thousands of phone photos.

## Later: if you change the script

If you ever edit Code.gs, for example to change the password, click **Deploy → Manage deployments → ✏️ Edit**.
Set Version to **New version**, then click **Deploy**. The app link stays the same.
