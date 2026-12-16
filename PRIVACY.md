OWA-4-TbSync privacy policy

This policy covers the OWA-4-TbSync add-on for Thunderbird only. The add-on has no server of its own. It collects no analytics, telemetry or crash reports, and it sends nothing to its developer or to any third party. The only service it talks to is Microsoft's Outlook on the web, at the address you choose.


1. What the add-on reads

- Your Outlook sign-in. You sign in to Outlook on the web in a normal Thunderbird tab. While Outlook pages load from outlook.office.com, outlook.office365.com or outlook.cloud.microsoft, the add-on reads two headers of their requests: "Authorization" (the Bearer access token Outlook uses) and "X-AnchorMailbox" (the value Outlook uses to route requests to your mailbox, usually your address). It reads no other header, no request or page content and no cookies, and it does not look at requests to any other site.
- From that token it reads, on your computer, your Microsoft 365 tenant ID, your user object ID, your email address and the token's expiry time.
- From Microsoft, on your behalf: the contacts in your default Contacts folder, the events of your default calendar from 30 days back to 180 days ahead, and people in your organisation's directory that match what you search for.


2. What is sent, and to whom

Everything is sent over HTTPS to the one Outlook on the web address the account uses: outlook.office.com, outlook.office365.com or outlook.cloud.microsoft. You pick one of these three during setup. All three are operated by Microsoft.

- Each request to Outlook's own API (/owa/service.svc) carries your access token and that mailbox routing value. These are the same values the Outlook page itself sends. Cookies are not sent with these requests.
- To sync contacts, the add-on asks for the contacts of your default Contacts folder.
- To sync the calendar, it asks for the events of your default calendar in the date window above.
- When you search the directory, for example while typing a recipient's name, the text you type (two characters or more) is sent to Outlook to search your organisation's directory.
- To sign in, and to renew the sign-in before the token expires, the add-on opens Outlook on the web (/mail/) in a Thunderbird tab: a visible tab when you click "Sign in", and a background tab that it closes again when it renews the sign-in. Thunderbird then loads Outlook like any browser does, with your Microsoft session cookies.

Microsoft processes these requests under your organisation's agreement with Microsoft and the Microsoft Privacy Statement. The add-on adds nothing to what Microsoft already holds about your account.

Nothing is sent to any other server. The add-on loads no remote code.


3. What is stored, and where

All of it stays on your computer, in your Thunderbird profile.

- In the add-on's own storage: the current access token, with your email address, the mailbox routing value, tenant ID, which of the three Outlook addresses issued it, and when it was captured. The token expires after about an hour and is replaced by the next one Outlook uses.
- In TbSync's account settings: the account name, your email address, tenant ID, user object ID, the mailbox routing value, the Outlook address, and the directory's name and on/off setting. The token is never stored there.
- In Thunderbird: the synced contacts, in an address book named "Contacts — <account>", and the synced events, in a read-only calendar named "Calendar — <account>".
- Directory search results are shown to you and are not stored.


4. What is shared with other add-ons

The add-on is a provider for TbSync, a separate add-on installed in the same Thunderbird. It exchanges account settings (the fields listed above, never the token), folder names and sync status with TbSync, inside Thunderbird. Nothing is shared with any other add-on.


5. What websites can see

The add-on injects no scripts into web pages and changes no page. A website cannot tell from a page that the add-on is installed. Microsoft, however, receives the add-on's API requests and the background sign-in renewals described in section 2, so Microsoft may be able to tell from them that a tool other than the Outlook page is calling Outlook on the web for your account.


6. Removing your data

- Disconnect the account in TbSync to delete its synced address book and calendar.
- Delete the account in TbSync to delete its settings. Its token is deleted too, unless another account in this Thunderbird uses the same sign-in.
- Remove the add-on to delete everything it stored in its own storage.
- Sign out of Outlook on the web in a Thunderbird tab, or clear Thunderbird's cookies for those sites, to end the Microsoft session that the add-on renews the sign-in with.


7. Changes

A change to this policy is published with the add-on version that makes it.
