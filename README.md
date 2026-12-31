# Category Guesser for Outlook

An Outlook add-in that suggests categories for emails, based on emails you have already categorised in your Archive or any other folder.

## Before you start

- **Permission:** the add-in asks Outlook for read and write access to your mailbox. It needs this to read several selected emails and to add categories. Check with your IT team that personal add-ins are allowed.
- **Privacy:** the add-in's own code sends no email content anywhere. It stores the sender address, individual words and categories of each learned email in your browser. The page also loads Microsoft's standard Office library.
- **Hosting:** Outlook loads the add-in from an https address. The files hold no email data, but anyone with the address can see the code.

## Install

1. Upload everything in this folder to an https web space that IT approves, keeping the `assets` folder.
2. Open `setup.html` at that address and follow the four steps. It gives you a manifest that already contains the right address.

## Use

1. **Learn:** open Archive, select up to 100 categorised emails and press **Learn from selected**. Repeat for more. Each category needs at least 3 emails, and 20 or more is better.
2. **Check:** press **Check accuracy**. It hides each learned email in turn and tests the guess.
3. **Guess:** select new emails, press **Guess categories**, review the ticks and press **Apply**.

If 3 or more unmatched emails have something in common, the add-in proposes a new category, which you can rename before creating.

Turn off conversation grouping while learning, because selecting a collapsed conversation also selects its emails in other folders.

## Limits

- It runs only when you press a button, and cannot categorise mail in the background. Keep Outlook rules for that.
- It does not learn from its own suggestions. Archive the emails and learn from them again to include corrections.
- It keeps the latest 2,000 learned emails. Clearing browser data or changing browser means learning again.
- It needs an Outlook version that supports Mailbox requirement set 1.15.

## Files

- `engine.js`: the guessing logic
- `taskpane.html`, `taskpane.js`: the pane shown in Outlook
- `setup.html`, `manifest.xml`: installation
