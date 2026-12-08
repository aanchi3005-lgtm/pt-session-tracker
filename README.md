# PT Session Tracker: the sellable version

A generic copy of the tracker built for Pradeep. **His live version is unchanged.** This copy has no gym or trainer name built in. Each buyer adds their own.

## What's in this folder

| File | What it is | Who sees it |
|---|---|---|
| `index.html` | Sales page with live demo, features, pricing, FAQ | Everyone |
| `app/index.html` | The tracker itself | Buyers and their clients |
| `app/apps-script/Code.gs` | Google Sheet code buyers paste in during setup | Buyers |
| `setup-guide.html` | Step-by-step setup guide for buyers | Buyers |

## What's new compared with Pradeep's version

- **Gym details screen.** On first launch, buyers enter their gym name, trainer name and pick a colour. The details are saved in their Google Sheet, so every phone and every client link shows the same brand. They can change them later in **Settings → Change gym name & colour**.
- **Demo mode.** `app/#demo` (or **See a demo** on the setup screen) opens the tracker with 5 sample clients and about 10 weeks of sessions. Nothing is saved. **Start my own tracker** leaves the demo.
- PDF reports, WhatsApp messages and the page title use the buyer's gym details.

## Before you start selling

1. **Publish it.** Create a new GitHub repository (for example `pt-session-tracker`), upload everything in this folder, then turn on **Settings → Pages → Branch: main, / (root)**.
   - Sales page: `https://<your-username>.github.io/pt-session-tracker/`
   - Tracker (send to buyers): `.../pt-session-tracker/app/`
   - Setup guide (send to buyers): `.../pt-session-tracker/setup-guide.html`
2. **Add your links.** At the bottom of `index.html`, fill in `LINKS`: payment links (Topmate, Cosmofeed, Instamojo, Razorpay or Gumroad) and your WhatsApp Business number.
3. **Check prices and the refund promise** on the sales page. They're suggestions. Change them to what you want to offer.
4. **Test the full setup once yourself** with a spare Gmail, following `setup-guide.html` word for word.
5. **Record a 3-minute setup video** (screen recording of step 4) and add the link to the purchase email.
6. **Real testimonials only.** Ask Pradeep (with his permission) for a short quote, and add it to the sales page.

## What to send a buyer after payment

> Thank you for buying PT Session Tracker!
> 1. Your tracker: `<tracker link>`
> 2. Setup guide: `<setup guide link>`
> 3. Setup video: `<video link>`
> Stuck anywhere? Reply here on WhatsApp.
