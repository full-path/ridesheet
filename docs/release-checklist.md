# Release checklist

How to get a change from this repo to the production spreadsheet. The script
is bound to each spreadsheet, so pushed code is live as soon as someone reopens
the trip board or reloads the spreadsheet. There's no separate deploy step to
hold it back.

Pushes go through `scripts/clasp-env.sh`. See the comment at the top of that
script for setup (`init`) and the guardrails on production pushes.

## 1. Commit and push to GitHub

Production pushes are made from the committed code, and they refuse to run
until that commit is on GitHub.

## 2. Push to testing and check it there

```sh
scripts/clasp-env.sh testing push
```

In the **testing** spreadsheet, open NKADD Coordination → Partner agency trip
board and check what the change touches. For anything in the trip workflow,
run all of these:

- [ ] Accept an offered trip, and accept one from the open pool.
- [ ] Decline an offered trip, with and without a reason.
- [ ] Accept selected and Decline selected, with several trips checked.
- [ ] Return a claimed trip.
- [ ] Report a result for a claimed trip; it should reach Trip Archive.
- [ ] On the Trips sheet, change a Status to "Claimed" by hand; on Claimed
      Trips, enter a Trip Result by hand.
- [ ] Open the Apps Script editor's **Executions** page and check that none of
      the runs above logged errors.

## 3. Name a version of the production spreadsheet

In the **production** spreadsheet, open File → Version history → Name current
version, and name it after the commit you're about to release
(e.g. `before 266792b`). This is the restore point for the spreadsheet's data
if the release damages it.

## 4. Push to production

```sh
scripts/clasp-env.sh production push
```

You'll be shown the commit and asked to type `production`. The demo data file
(`nkadd_demo_data_local.js`) is left out, so production has no "Load ConOps 5.1
demo trips" menu item.

## 5. Check production

- [ ] Open the trip board in production and confirm it loads. Don't accept or
      decline live trips just to test.
- [ ] Confirm the NKADD Coordination menu has no demo trips item.
- [ ] Watch the Executions page for errors over the next few hours.

## Rolling back

- **Code:** check out the last good commit (it's already on GitHub) and push
  it: `git checkout <commit>`, then `scripts/clasp-env.sh production push`,
  then `git switch -` to return to your branch.
- **Data:** File → Version history → restore the version named in step 3.
  This undoes **every** change made since then, including legitimate claims
  and results. Only do it if the data is badly damaged, and tell the
  agencies. Restoring a version doesn't change the script.
