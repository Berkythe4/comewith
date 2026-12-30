// assets/dj-help.js - every info icon and the "How it works" map in the DJ booking tool (bookings.html).
// TIPS: element id (or selector) -> what the icon says. The icon goes after that field's label or heading; with
//   after: true it goes right after the element itself. step: which step of the map it links to.
// PHASES / STEPS: the map. go = the button under a step (see helpGo() in bookings.html).
// Change how a feature works -> change its text here. scripts/test_dj_bookings.mjs checks every id still exists.
export const TIPS = [
  // home
  ['strPct', 'How complete your public page is. Finish the list below to reach 100%.', { step: 'profile' }],
  ['needCount', 'Things waiting on you: requests to answer, gigs to mark played, missing fees, money still owed, deposits due and payments to confirm. Click one to open that booking.'],
  ['chartSub', 'Gigs per month over the last 12 months. The money shown is payments you received.'],
  ['bookToggle', 'On: your public page shows a “Book me” form, and requests land in Bookings as inquiries. Off: nobody can send one.', { after: true, step: 'profile' }],
  // bookings
  ['bkSearch', 'Search and filters work together, and the graph below follows them.', { after: true }],
  ['bkRange', 'Gigs per month, split by type of work. Upcoming gigs are lighter. Click a month to see only its gigs.', { after: true }],
  // calendar
  ['gcalAdd', 'One way: your bookings show in your own calendar. Change them here, not there. Fees, emails and notes are never sent.', { after: true, step: 'ready' }],
  ['calExp', 'Your gigs as a calendar file, a spreadsheet or a page to print. It’s a one-time copy. To stay up to date, use Add to Google Calendar instead.', { after: true }],
  // music (these two are on the add form; the tab itself draws its own hints)
  ['ma_artists', 'Spell names the way the artist does. Add everyone on the bill, one per line.', { step: 'music' }],
  ['ma_sc', 'With their profile link we can read their songs in the next nightly update.'],
  // money
  ['mfClear', 'These filters drive everything on this page, the export included. Filter by gig and costs not tied to a gig are left out.', { after: true, step: 'review' }],
  ['mcTitle', 'Each gig counts in the month it happened, whenever it was paid. Costs not tied to a gig use their own date.', { after: true }],
  ['expOpen', 'Takes what your filters show as Excel, CSV or a page to print. You choose the lists and columns. Every screen has its own Export, and Settings, Account downloads everything.', { after: true, step: 'review' }],
  // contacts
  ['ctKind', 'Your own contact list. Only you see it in this tool. Keep one contact per venue or company, and add its people and stages inside it.', { after: true, step: 'contacts' }],
  // import
  ['impTpl', 'One row per gig. It has columns for payment date, payment type, hours, number of DJs, stage and venue type. Leave blank what you don’t know.', { after: true, step: 'import' }],
  ['impMapH', 'We match your column headers to our fields. Same email, phone or exact name links to a contact by itself. A similar name waits for you to pick.', { step: 'import' }],
  // booking
  ['f_status', 'Inquiry: someone asked. Hold: the date is pencilled in. Confirmed: it’s happening. Played: it’s done. Declined and cancelled ask you for a reason.', { step: 'log' }],
  ['f_engagement', 'DJ set, radio show or other work. The graphs and filters use it.'],
  ['bkVenue', 'Start typing: your own venues come first, then the public venue list. Picking one from the list fills in its address and stages. The people there are yours to add.', { step: 'log' }],
  ['f_venue_room', 'Which stage or room you played. It shows with the venue, like “Elsewhere Chatroom”, and is saved on that venue for next time.'],
  ['f_venue_type', 'Saved on the venue, so you only set it once.'],
  ['f_set_start', 'When you play. Your calendar uses it, and pay per hour does too if you leave the hours blank.'],
  ['f_show_start', 'When the whole show runs, doors to close.'],
  ['bkContact', 'Whoever gave you the gig. It can be a company, a collective, a venue or a person. Then pick “who there” if one person handled it.', { step: 'log' }],
  ['custH', 'Who pays you. Invoices are made out to them. Pick “someone else” when a different company pays.'],
  ['f_pay_type', 'How you’re paid. Pick “Free gig” when there’s no pay: it asks why, and stops the reminders about a missing fee.', { step: 'money' }],
  ['f_fee', 'Your own share, not the whole budget. Blank means not agreed yet. If you fill in the total and the number of DJs, this is worked out for you.', { step: 'money' }],
  ['f_set_total', 'What the set pays all of its DJs together. We divide it by the number of DJs to get your fee.'],
  ['f_set_hours', 'Used for pay per hour. Type 1.5 or 1:30. Leave it blank to use your set times.'],
  ['f_deposit_amount', 'Money due before the gig. Set a due date and Home reminds you when it’s close or late.'],
  ['f_is_public', 'Fans see the date, event and venue on your public page. Never the fee, contacts or notes.', { host: true }],
  ['mPeopleN', 'Tag who was there: promoter, other DJs, photographer. It’s for your records, and nobody is notified.', { step: 'after' }],
  ['mLinkN', 'Photos, videos, the flyer, or handles to tag when you post.', { step: 'after' }],
  ['mCost', 'What the gig cost you, like travel or music. Attach the receipt and it counts against that gig’s profit.', { step: 'after' }],
  ['mInvH', 'An invoice you create here fills in your details, how to pay you and the next number from Settings.', { step: 'invoice' }],
  ['mBal', 'Record each payment as it arrives, deposits too. The booking shows as paid once payments reach your fee.', { step: 'paid' }],
  ['mFilesH', 'Contracts, riders, anything else for this gig. Only you see them in this tool.'],
  ['mHistN', 'Every change to this booking, with who made it and when.'],
  // contact
  ['c_kind', 'Person: someone you deal with. Company: a promoter, collective or agency. Venue: a place you play, with its own stages.', { step: 'contacts' }],
  ['c_company', 'The one place this person works. For other venues they deal with, use “Venues they work with” below.'],
  ['cStagesH', 'The rooms inside this venue. You can use a new one on your gigs right away. If the venue is on the public list, other artists only see the name if Come With approves it.', { step: 'contacts' }],
  ['cPeopleN', 'Everyone you deal with here, and their job. Only you see them in this tool.', { step: 'contacts' }],
  ['cVenuesN', 'A promoter or collective can work with many venues. Link them all here, with their job at each.'],
  ['cRolesH', 'What they do for you, not their job title. Tick as many as fit, or none.'],
  ['cMerge', 'Same contact twice? This moves gigs, invoices, people and stages onto one of them. It can’t be undone.', { after: true }],
  // cost
  ['k_booking', 'Pick the gig it was for. With no gig, it counts as a general business cost.'],
  // invoice
  ['i_to_cw', 'Use this when Come With pays you. Filing it adds it to Come With’s bills. When they pay, you confirm here that you got the money.', { host: true, step: 'invoice' }],
  ['i_booking', 'Links the invoice to a gig, so its payments and history stay together.'],
  ['iPayCount', 'Part payments are fine: add each one. The invoice shows as paid when they add up to the total.', { step: 'paid' }],
  ['iAttCount', 'Ticked files are emailed along with the PDF.'],
  ['iSendOwn', 'Use this when you’d rather it came from your own address. We can’t see whether you pressed Send, so check your Sent folder.', { after: true, step: 'invoice' }],
  ['iLink', 'The page your client sees online, with the invoice and how to pay you.', { after: true }],
  ['iVoid', 'Cancels the invoice but keeps it on record. It asks for a reason.', { after: true }],
  // settings
  ['invoicingH', 'Fill this in once and every invoice uses it: your name, address and how people pay you.', { step: 'invoice' }],
  ['s_invoice_prefix', 'The letters in front of the number, like KL-0007.'],
  ['s_default_terms_days', 'How many days clients get to pay. Sets the due date on new invoices.'],
  ['mailH', 'Used by every ✉ in the tool. We only open the message. You check it and press Send in your own email.', { step: 'contacts' }],
  ['calUrl', 'Anyone with this link can see your dates, venues and contact names, never fees. Shared it by mistake? Make a new link below and the old one stops working.'],
  // notes
  ['nNew', 'Tell us about a bug, an improvement or an idea. You can edit a note until we answer it. Our reply and the result show up right here.', { after: true, step: 'help' }],
];
// Tiles and headings the page draws itself: inf('key').
export const DRAWN = {
  earned: 'What your played and confirmed gigs are worth, in the month they happened. “Received” is the part already paid.',
  owed: 'Played gigs that aren’t fully paid, as of today.',
  profit: 'Earned minus costs.',
  perHour: 'Your fee divided by hours played, across paid gigs. Free gigs, and gigs with no hours or set times, are left out.',
  hReceived: 'Payments you actually received this year. Money & invoices also shows what your gigs are worth.',
  hComing: 'Fees on upcoming confirmed gigs, minus what’s already paid. Holds and inquiries are listed separately.',
  tidy: 'Gigs and contacts that need a quick decision, like a typed name that isn’t linked yet. We suggest, you approve.',
};

export const PHASES = [['setup', 'Set up', 'Once'], ['book', 'Get booked', 'Every gig'], ['play', 'Play', 'Every gig'], ['paid', 'Get paid', 'Every gig']];
export const STEPS = [
  { id: 'profile', phase: 'setup', icon: '🪪', name: 'Build your public page', sum: 'What fans and promoters see',
    how: ['Open Settings, then Public profile.', 'Add a photo, a short bio, where you’re based and your sound.', 'Paste in your links: Instagram, SoundCloud and the rest.', 'Press Save profile. It’s live straight away.', 'Turn on “Book me” if you want requests from your page.'], go: ['settings:profile', 'Open my profile'] },
  { id: 'import', phase: 'setup', icon: '⬆', name: 'Bring in past gigs', sum: 'From a spreadsheet, or skip it',
    how: ['Download the template and fill in one row per gig. Your own CSV or Excel file works too.', 'Upload it, or paste the rows in.', 'Check that each column landed in the right place.', 'Look through the preview. Pick a contact wherever it asks.', 'Press Import. Bringing in the same sheet again only fills in blanks.'], go: ['import', 'Open Import'] },
  { id: 'contacts', phase: 'setup', icon: '👥', name: 'Set up your contacts', sum: 'Venues, companies and people',
    how: ['Make one contact per venue or company, not one per stage.', 'Open it and add its people, and the stages you play.', 'If a promoter works with several venues, link them under “Venues they work with”.', 'If you see “To tidy”, work through it. It links old gigs and spots duplicates.', 'Click ✉ next to an email to write to them from your own mailbox. The first time, we ask which email you use.'], go: ['contacts:tidy', 'Open Contacts'] },
  { id: 'log', phase: 'book', icon: '📥', name: 'Log the booking', sum: 'As soon as someone asks',
    how: ['Press + New booking. Requests from your page arrive on their own.', 'Put in the date, event and venue. Add the stage if there is one.', 'Pick who booked you, and who there you dealt with.', 'Leave it as Inquiry or Hold until it’s certain.'], note: 'On a Come With lineup? We add the booking for you.', go: ['new-booking', '+ New booking'] },
  { id: 'money', phase: 'book', icon: '🤝', name: 'Agree the money', sum: 'Fee, deposit, who pays',
    how: ['Pick the payment type: flat fee, % of bar, hourly and so on.', 'Enter your fee. Sharing a set? Enter the total and the number of DJs instead.', 'Add the deposit and its due date, if there is one.', 'If a different company pays, set them as the customer.', 'Set the status to Confirmed.'], note: 'Playing for free? Pick “Free gig” so it isn’t counted as missing pay.', go: ['bookings', 'Open Bookings'] },
  { id: 'ready', phase: 'book', icon: '📅', name: 'Get it on your calendar', sum: 'And on your page',
    how: ['Add your set times and show times to the booking.', 'In Calendar, press Add to Google Calendar. You only do that once.', 'You can also show your personal calendars next to your gigs.', 'Tick “Show on my public profile” if fans should see the gig.'], go: ['calendar', 'Open Calendar'] },
  { id: 'music', phase: 'play', icon: '🎵', name: 'Find music for your set', sum: 'Who’s in town, and their songs',
    how: ['Open Music and choose the dates. It lists artists playing New York then.', 'Open an artist to hear their songs. Press ＋ Add, or Pass if it’s not for you.', 'Songs you’ve used or passed on before are marked, so you don’t repeat yourself.', 'Press ☆ to follow an artist and tick “Following” to see only them.', 'In My sets, put the songs in order and export the list.'], note: 'The listings are public and never complete. If something’s missing, add it or report it.', go: ['music', 'Open Music'] },
  { id: 'after', phase: 'play', icon: '🎧', name: 'Wrap up the gig', sum: 'The day after',
    how: ['Set the status to Played. Home reminds you if you forget.', 'Check the hours you played.', 'Add your costs and snap the receipts.', 'Tag who was there and save the photo and video links.'], go: ['bookings', 'Open Bookings'] },
  { id: 'invoice', phase: 'paid', icon: '🧾', name: 'Send the invoice', sum: 'We email it for you',
    how: ['First time only: fill in Settings, then Invoicing.', 'Open the booking and press + Create invoice.', 'Check it with Preview PDF.', 'Press Send. Sending it again goes out as a reminder.', 'Rather send it yourself? Choose “Open in my own email instead” and attach the PDF.'], note: 'Come With is paying? Tick “This is a bill to Come With” and file it instead.', go: ['new-invoice', '+ New invoice'] },
  { id: 'paid', phase: 'paid', icon: '💵', name: 'Record the payment', sum: 'Deposits and part payments too',
    how: ['Open the booking or the invoice and add the payment.', 'Enter the amount, the date and how it was paid.', 'It shows as paid once payments reach your fee.', 'If Come With paid you, Home asks you to confirm. Press “I received it”, or “Not received” if it isn’t there.'], go: ['money', 'Open Money & invoices'] },
  { id: 'review', phase: 'paid', icon: '📈', name: 'See how you’re doing', sum: 'And hand it to your accountant',
    how: ['Open Money & invoices and choose the dates.', 'Filter by gig, type of work or who pays.', 'Check what you earned, what’s owed and your pay per hour.', 'Press Export for a spreadsheet of what’s on screen, or email it to your accountant from there.'], go: ['money', 'Open Money & invoices'] },
];
export const HELP_STEP = { id: 'help', icon: '💬', name: 'Stuck, or have an idea?', sum: 'Tell us, and see what came of it',
  how: ['Press ＋ Log note at the top of any page.', 'Say what happened, or what would help.', 'Open Notes to see our reply and whether it’s done.', 'Not fixed? Reply to reopen it.'], go: ['note', '＋ Log note'] };
