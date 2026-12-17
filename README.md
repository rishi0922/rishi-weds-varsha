# Rishi weds Varsha — setup (about 15 minutes, free)

Guests don't sign in to anything. RSVPs and wishes go into a Google Sheet you own, and photos go into a Drive folder.

## 1. Backend (Google Apps Script)
1. Create a new Google Sheet named "Wedding RSVPs".
2. In the Sheet, open **Extensions → Apps Script**. Delete what's there and paste in all of `Code.gs`.
3. Set the admin key outside the code: in the Apps Script editor open **Project Settings → Script Properties**, add a property named `ADMIN_KEY`, and give it a secret only you and your coordinators will know. Keeping it out of `Code.gs` means the code can be shared publicly.
4. Click **Deploy → New deployment → Select type: Web app**.
   - Execute as: **Me**
   - Who has access: **Anyone**
5. Click Deploy and allow the permissions it asks for. Google will show an "unverified app" warning because this is your own script: choose Advanced, then Go to project.
6. Copy the **Web app URL**. It looks like `https://script.google.com/macros/s/.../exec`.

## 2. Connect the page
Open `index.html` in any text editor, find `PASTE_YOUR_APPS_SCRIPT_URL_HERE`, and replace it with the URL from step 6.

## 3. Host it
- Go to https://app.netlify.com/drop and drag the folder containing `index.html` onto the page. You get a link straight away.
- In Site settings you can rename it, for example `rishi-weds-varsha.netlify.app`, or add your own domain.

## 4. Use it
- Share the Netlify link on WhatsApp.
- To see the guest list, open `yourlink/#guests` and enter your admin key. The same data is live in the "RSVPs" tab of your Sheet, which you can share with your pickup and hotel coordinators.
- Photos land in the Drive folder "Rishi-Varsha Wedding Photos".

If you edit `Code.gs` later, go to **Deploy → Manage deployments → Edit → New version**, so the URL stays the same.
