# Connect the website to your Google Sheet

This works the same way as CNA StudySphere. It takes about 10 minutes, once.
Use a computer, signed in to your own Google account.

## 1. Make the Sheet

1. Open <https://sheets.new> and name it **Graphic Design Class Record**.
   Use a new Sheet. Don't paste this script into the CNA one.
2. Choose **Extensions > Apps Script**.
3. Delete what is there. Open `Code.gs` in this folder, copy all of it, paste it in, and press **Save**.
4. In the menu at the top, choose the function **setup** and press **Run**.
5. Google asks for permission. Choose your account. If you see "Google hasn't verified this app",
   choose **Advanced**, then **Go to (project name)**, then **Allow**. This is your own script.

Your Sheet now has these tabs: Students, Batches, Submissions, Quiz results, Messages, Deadlines,
Progress and Settings.

## 2. Set your key and batches

- **Settings tab:** replace the value beside *Teacher key* with your own secret (6 characters or more).
  Use a long one, and don't share it.
- **Batches tab:** type your batch names and the days and time of each one in *Schedule*.
  You can also do this later in the Teacher portal.

## 3. Get the web address

1. In Apps Script choose **Deploy > New deployment**.
2. Press the gear and choose **Web app**.
3. Set **Execute as: Me** and **Who has access: Anyone**. Students need this to register.
   It doesn't open your Sheet to them. They reach only what the script allows.
4. Press **Deploy** and copy the **Web app URL**. It ends in `/exec`.

## 4. Put the address in the website

In `index.html`, search for `classRecordUrl` and paste the address between the quotes:

    classRecordUrl: "https://script.google.com/macros/s/.../exec",

Save (commit) the file. The website changes a minute or two later.

## 5. Try it

1. Open the website and press **Register** in the floating bar. Type a name, WhatsApp number and email.
2. The website shows a Student ID and PIN. The Students tab shows a new row marked *Pending*.
3. Open **Teacher portal** at the bottom of the page and type your teacher key.
4. Choose the batch, session and schedule, then press **Approve**.
5. Press the green **Send** button. WhatsApp opens with the student's sign-in details already typed.
   Check the message, then send it.
6. Sign in with the Student ID (or email) and PIN.

## Updating from version 1

1. In your Sheet, open **Extensions > Apps Script**.
2. Delete everything, paste the new `Code.gs`, and press **Save**.
3. Choose **Deploy > Manage deployments**, press the pencil, set *Version* to **New version**, then press **Deploy**.

The web address stays the same. The script adds the Session and Schedule columns itself. In the Batches tab,
the old class codes are removed and that column becomes Schedule. Student rows are not changed.

## Good to know

- Visitors can look around, but lessons, assignments and quizzes stay locked until they sign in.
  This guides visitors. It isn't strong security, because the website's code is public on GitHub.
- If you set *Approve automatically* to `Yes` in the Settings tab, anyone who registers can open the lessons.
- Forgotten PIN: Teacher portal > Students > Edit, then type a new PIN.
- PINs are readable in the Students tab, as in your CNA sheet. Keep the Sheet private and share it
  only with people who should see student details.
- If you change `Code.gs` later: **Deploy > Manage deployments > pencil > Version: New version > Deploy**.
  The web address stays the same.
- Students' project files stay in their own Google Drive. The Sheet keeps only the links.
