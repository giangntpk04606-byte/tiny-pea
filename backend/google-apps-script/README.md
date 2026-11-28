# Tiny Pea – MQL & Email Automation (free-tier setup)

## Components
- GitHub Pages: public website and contact form.
- Google Apps Script: free server-side endpoint, MQL scoring, Gmail notifications.
- Google Sheets: lead database and behavior log.
- Gmail: customer acknowledgement and shop notification.

Google service quotas and account policies apply. This is a small-project setup, not an unlimited email service.

## 1. Create the Google Apps Script
1. Sign in to the Google account that will own Tiny Pea's customer data.
2. Open https://script.google.com/ and create a new project named `Tiny Pea Automation`.
3. Copy the contents of `Code.gs` in this folder into the Apps Script editor.
4. In Apps Script, open **Project Settings > Script Properties** and add `SHOP_EMAIL` with the shop receiving email as its value. Keep this address out of the public GitHub repository.
5. Save and run `setupTinyPea` once. Approve Google Sheets permissions. The script creates a spreadsheet with `Leads` and `BehaviorLog` tabs.
6. Run `testEmailPermission` once and approve Gmail permissions. A test email should arrive in the account that owns the script.
7. Deploy > New deployment > type **Web app**. Execute as **Me**. Who has access: **Anyone**. Deploy and copy the Web app URL ending in `/exec`.
8. Paste that URL into `TINY_PEA_AUTOMATION_ENDPOINT` in the website's `index.html`.

## 2. MQL scoring currently automated
- Profile: gender, age 18–30, budget option, and shopping need; max 40.
- Form evidence: asks product information (+10), provides contact details (+10), and requests specific consultation (+12 when product/message or relevant consultation topic is supplied).
- Behavior score is capped at 60; total is capped at 100.
- Repeated social follows, post engagement, livestream, store visits, holds, and purchase-intent events are NOT guessed from a web form. Shop staff must record those verified events separately before awarding points.
- Current implementation creates a fresh scoring record per submitted form. It does not yet merge repeat submissions into a single customer profile or implement score decay.

## 3. Consent
The required checkbox permits Tiny Pea to respond to the customer's consultation request. The separate optional marketing checkbox controls promotional email permission. Do not send marketing campaigns unless it is checked.

## 4. Important security and operational notes
- Never put Gmail passwords, access tokens, or private API keys in GitHub Pages.
- Apps Script Web App URL is public. Add stronger anti-spam/rate limiting before a real public launch.
- Do not collect sensitive personal data. Only ask for information needed for product consultation and the stated MQL rubric.
- Test with your own email first. Check spam/promotions folders.
