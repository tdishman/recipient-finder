# Delivered To — Outlook add-in

Shows which of your addresses a message was actually sent to, with a Copy button and (when the sender provides one) a link to the unsubscribe page. While the pane is pinned it follows whatever message you select, and it also places an info bar at the top of each message: "Delivered to: …".

## 1. Host the files (GitHub Pages)

1. Create a new public repo named `recipient-finder` under `neverknow247`.
2. Upload everything in this folder (keep `assets/` as a subfolder).
3. Go to Settings → Pages, choose to deploy from the branch `main`, folder `/ (root)`.
4. Confirm https://neverknow247.github.io/recipient-finder/taskpane.html loads. It will say "Loading…" outside Outlook, which is expected.

If you use a different repo name or host, find-and-replace `https://neverknow247.github.io/recipient-finder` in `manifest.xml`.

## 2. Install in Outlook

1. In new Outlook, go to **Apps** in the left bar → **Add apps**, or open https://aka.ms/olksideload in a browser.
2. Choose **My add-ins** → **Custom Addins** → **Add a custom add-in** → **Add from file**, then pick `manifest.xml`.

## 3. Use it

1. Open any message. Click the **Apps** button (or `…`) on the message toolbar → **Delivered To**.
2. Click the **pin** icon at the top of the pane. It now stays open and updates as you move between messages.
3. The first time, open **My domains & addresses** and list every domain or address you receive mail at, one per line, then click Save. This syncs with your mailbox.

## How it decides

It reads the message's internet headers and collects addresses from `X-Original-To`, `Original-Recipient`, `Received: … for <addr>`, `X-Forwarded-To`, `To`/`Cc`, `Delivered-To` and similar headers. It keeps only addresses that match your list, skips your main mailbox address if an alias is present, and prefers the earliest hop (the address the sender actually targeted). If nothing matches your list, it shows a best guess in orange. The full set of addresses it found is listed under **All addresses found in headers**.

## Updating

Edit the files and push. Outlook picks up the changes the next time the pane loads; you only need to reinstall when you change `manifest.xml`.
