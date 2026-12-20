# Jobo

## 0.10.2

- If an Office job (mark paid, invoice, quote) takes longer than the connection waits, Jobo says it is still working and checks the sheet again a minute later, instead of showing an error. It never sends the same job twice.
- Sheet script: paying a quote's deposit answers faster (the receipt form's job list updates a minute later).

## 0.10.1

- Office > Mark paid also lists quotes waiting on their deposit (marked QUOTE). Pick one and how they paid: the quote becomes the job (folder, client, price, quote link) and the deposit receipt is made, all in one go. Quotes with no deposit still start with + New job.
- Needs the matching sheet script.

## 0.10.0

- Office > Job board: money owed, overdue, open quotes and this week's hours (jobs and shop) at a glance.
- New quote starts with your client list: pick a returning client, or + New client to type one.
- In the sheet script: a Clients tab (filled from your jobs and documents, a client details form, and client replies to your documents). Jobs pick up a client's email and address from it, and quote drafts include the form link when details are missing.
- Needs the matching sheet script.

## 0.9.4

- A job made from a quote that asked for a deposit gets that deposit on its own: no deposit invoice to make or send. When the money comes in, Office > Mark paid lists it as DEPOSIT and the client gets a receipt "for your deposit on quote LC8-Q…". The final invoice subtracts it.
- Mark paid on an active job shows what is owed (it showed $0).
- Needs the matching sheet script.

## 0.9.3

- New quote: after the price, pick No deposit, 25%, 33%, 50% or Pay in full. With a deposit, the quote shows the amount and how to pay it (Zelle at the amount, Venmo with its fee), so the client can book without another email.
- Office > Deposit adds Pay in full (100%).
- Needs the matching sheet script.

## 0.9.2

- Add material now asks what you bought (on-screen keyboard), then "Got a receipt?": Will send it or No receipt. Every material has date, job, amount and what it was for your taxes.
- Will send it: send the photo or PDF later by the Siri Receipt shortcut or by email (same job and amount) and it fills in that same row, no double count. No receipt: the row says so and the log is the record.
- The sheet script also takes forwarded receipt emails at your +receipts address, and the Receipts tab has new What was bought and Receipt columns (Photo, PDF, Email, No receipt, Pending).
- Needs the matching sheet script.

## 0.9.1

- Office > Mark paid now lists active jobs too, so a deposit (or change order) can be marked paid before the job is done. The deposit receipt says "Deposit paid" instead of "Paid in full".
- Needs the matching sheet script.

## 0.9.0

- Office > Change order: pick any job, type what changed, dial the price. The sheet makes a separate branded invoice for just that part, logs it and emails it to you. The job's $/hr and job file count it.
- Office > Deposit: pick a job with a price, then 25%, 33% or 50%. The sheet makes the deposit invoice now, and the job's final invoice subtracts it ("Less deposit LC8-…").
- Log miles in every job's task list and in Shop: dial the miles. Trips go on the new Mileage tab and into the job file.
- Job file: price, materials and profit, hours, $/hr after materials, effective day rate, vs your day rate, $/hr before materials and miles, plus a mileage list.
- In the sheet script: quote follow-up drafts after 7 days with no answer, overdue reminder drafts made on their own, and an email to you for every draft so none sit unnoticed. A monthly summary (income, invoiced, materials, miles and mileage deduction) arrives on the 1st and fills the Months tab.
- Needs the matching sheet script.

## 0.8.1

- Close a job now saves a final job file in the job's folder (and emails it to you) about a minute after closing, so a closed job's numbers are always on hand. Jobs closed earlier get theirs on the next hourly run. Closing from the sheet's Status column does the same.
- Needs the matching sheet script.

## 0.8.0

- Office > Mark paid: pick a job with an unpaid invoice, then how they paid (Zelle, Venmo, Wire, Cash, Check, Card). The sheet makes a branded payment receipt (LC8-R…), files it in the job folder, logs it and emails it to you.
- Office > New quote: type the client, what it's for, and dial the price. The sheet makes a branded quote (LC8-Q…), files it in Quotes, logs it and emails it to you. It then shows up under + New job's "From a quote?".
- Office > Job file (was Job summary): a branded private PDF with the striped yellow mascot: price, hours, $/hr vs your day rate, documents, receipts and the time log, saved in the job folder and emailed with the job's quote, invoice and receipt PDFs.
- Office > Overdue: unpaid invoices past 14 days (the Office row shows how many). Pick one and a friendly reminder lands in your Gmail drafts, addressed to the client with the invoice attached. Nothing is sent.
- Office > Close a job: for done jobs that are finished and paid. It leaves Jobo, even the Archive, and its Drive folder moves to Jobs > Closed. The sheet keeps everything; set Status back to Done to bring it back.
- Add material in a job's task list: dial the cost, then In the price or Add to invoice. It goes on the Receipts tab like a receipt with no photo.
- Needs the matching sheet script (Code.gs and BrandedPdf.gs).

## 0.7.2

- Office > Invoice a job is instant again: the sheet script makes the branded invoice PDF right away (same layout as the ones Claude makes), files it in the job's folder, logs it on the Documents tab and emails it to you. Jobo says LC8-1001 EMAILED! When the job has no client name or price, Jobo says so and nothing is numbered.
- Needs the matching sheet script (Code.gs and BrandedPdf.gs).

## 0.7.1

- Office > Invoice a job now asks for a branded invoice: the sheet marks the job "Requested" and Claude makes the branded PDF within the hour, files it in the job folder, logs it on the Documents tab and emails it to you. Jobo says INVOICE REQUESTED! If the job already has an invoice, its PDF link is emailed again.
- Invoice a job shows just the price and Job summary just the hours.

## 0.7.0

- + New job asks "From a quote?" when the sheet has open quotes (quotes in the Documents tab not yet tied to a job). Pick one and the keyboard starts with the quote's name (change it if you like) and the price dial starts at the quote's price. Pick No quote to type a name as before.
- Rename job in a job's task list. Hours, receipts, documents and the job's Drive folder follow the new name, including time still waiting to send.
- Long job names are never cut off: they shrink and wrap onto two lines in the lists and titles.
- Needs the matching sheet script (Drive folder and Quote columns, folders made automatically).

## 0.6.5

- The timer keeps counting up for the whole sitting. It still sends time to the sheet every hour behind the scenes, but the clock on screen no longer starts over.
- Office order: Invoice a job, Week summary, Job summary.

## 0.6.4

- Archive (on the job list) goes straight to Reopen again.
- Office > Invoice a job and Office > Job summary are pick modes: choosing a job there invoices it or emails its summary, never reopens it.

## 0.6.3

- Picking a job in the Archive asks what to do: Make invoice, Job summary or Reopen job.
- Office: Week summary, Invoice a job, Job summary. Invoicing one job makes just that invoice; if it already has one, the existing invoice is emailed again.

## 0.6.2

- Office options fit on screen: Week summary / Make invoices.

## 0.6.1

- Reopen choices fit on screen: Reopen, free / Reopen + bill.
- Mark done no longer mentions a Monday invoice.
- The 10-second resume countdown shows in the mascot's banner instead of a box that got cut off.

## 0.6.0

- Price jobs on Jobo with the knob dial (right after adding a job, or Set price in its task list). Top buttons pick the step: $1, $10, $50, $500.
- Archive: done jobs live here and can be reopened. Jobo asks whether to bill the extra work and for how much; the original hours are kept separate.
- Studio clock: Clock in / Clock out at the top of the job list, separate from job and shop time. Forgetting to clock out closes it at midnight.
- Office: email this week's PDF or make invoices right from Jobo.

## 0.5.0

New Finishing task for jobs. Send to sheet: pick it at the bottom of the job list or press any top button to log the running clock so far and sync everything right away.

## 0.4.2

Keep the PEW label inside the mascot panel.

## 0.4.1

Back to finger guns (pew pew) instead of a hammer.

## 0.4.0

Layout keeps clear of the knob. Bigger, brighter text. The mascot is traced from the original drawing; it goes pew pew with its finger guns while the clock runs and naps when paused. The mascot panel and the strip under the knob turn green when running and amber when paused.

## 0.3.1

Keep the finger-gun spark inside the mascot panel.

## 0.3.0

Renamed to Jobo. New cute industrial look with the Lucky Catalog 8 star mascot. Selected rows keep the same text size. Mark jobs done or delete them (with all their hours) right on the device.

## 0.2.2

Fix syncing to the Google Sheet (the phone link rejected the request format). Clearer sync error messages.

## 0.2.1

Fast typing on the on-screen keyboard no longer drops letters.

## 0.2.0

Add jobs from the Car Thing with an on-screen keyboard. Tap rows to pick them. Long stints are logged to the sheet every hour while the clock runs.

## 0.1.0

First release: jobs and tasks on the knob, pause, 10 second grace periods, offline log with Google Sheet sync.
