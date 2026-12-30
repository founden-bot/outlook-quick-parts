# Get Quick Parts and AutoCorrect entries out of classic Outlook and Word

`Export-OutlookQuickParts.ps1` saves every Quick Part and AutoText of classic Outlook as one Word document, for you or for every user of a PC. Formatting, logos, links and tables stay in.

Classic Outlook keeps Quick Parts in a file, `NormalEmail.dotm`, and has no export button. New Outlook has Quick Parts of its own and takes nothing over from that file.

![The Word document it makes: each Quick Part under its name](look.png)

## Use it

Download [Export-OutlookQuickParts.ps1](https://raw.githubusercontent.com/founden-bot/outlook-quick-parts/main/Export-OutlookQuickParts.ps1), then in PowerShell:

```powershell
# Your own, into Documents\Outlook Quick Parts
powershell -ExecutionPolicy Bypass -File .\Export-OutlookQuickParts.ps1

# Who on this PC has Quick Parts, how many, and when they last changed (as an administrator)
.\Export-OutlookQuickParts.ps1 -AllUsers -CountOnly | Export-Csv quick-parts.csv -NoTypeInformation

# One document for every user of this PC, each in a folder of their own
.\Export-OutlookQuickParts.ps1 -AllUsers -Destination \\server\share\quick-parts

# Word's AutoText and Quick Parts too (Normal.dotm, Building Blocks.dotx)
.\Export-OutlookQuickParts.ps1 -IncludeWord
```

It answers with one object per file: `User`, `Source`, `Parts`, `LastChanged`, `Document`, `Problem`.

It works in Windows PowerShell 5.1 and in PowerShell 7. It needs neither Outlook nor Word, starts neither, changes nothing in the template and sends nothing anywhere. A Quick Part made since Outlook was opened is in the file once Outlook was closed.

No PowerShell? [This page does the same in your browser](https://slashtype.co/export-outlook-quick-parts), without uploading the file.

## AutoCorrect entries too

New Outlook has no list of your own replacements either, so an abbreviation that classic Outlook and Word turn into a text does nothing there. [Export-AutoCorrectList.ps1](https://raw.githubusercontent.com/founden-bot/outlook-quick-parts/main/Export-AutoCorrectList.ps1) lists them from the files Office keeps (`MSO1033.acl` for English, one per language):

```powershell
# Your own abbreviations, for Excel or any text expander that reads a CSV
.\Export-AutoCorrectList.ps1 | Export-Csv autocorrect.csv -NoTypeInformation -Encoding UTF8

# Who on this PC has some, and how many (as an administrator)
.\Export-AutoCorrectList.ps1 -AllUsers | Group-Object User -NoElement
```

It gives one object per entry: `User`, `Language`, `Shortcut`, `Text`. Office fills the same list with hundreds of spelling corrections and does not mark which entries are yours, so the script leaves out what looks like a correction (`teh`, `the`). If it misses one of yours, `-Everything` lists all of them. An entry kept with formatting is not in these files but in Word's `Normal.dotm`.

## Then, in new Outlook

There is no way to load a file, so each part is saved once by hand: open the Word document, copy a part into a new email, select it there, and choose **Insert**, **Quick Parts**, **Save selection to Quick Parts**. New Outlook keeps it in the mailbox, so it is there on every computer.

What to plan for a whole company: [Moving a company's Quick Parts to new Outlook](https://slashtype.co/move-quick-parts-to-new-outlook).

## How it is tested

[Every change](.github/workflows/test.yml) runs on Windows PowerShell 5.1 and PowerShell 7, with the template held open as Outlook does, and the document goes through Microsoft's Open XML SDK checker and LibreOffice. The AutoCorrect script is held against a list of invented entries, written in the format we found in four lists of a real Office. We have not run it on a list of yours: tell us if it stops early. We have not had it in front of every version of Word: if yours complains about a document, please open an issue (without the document, it holds your texts).

Made by the people behind [Slashtype](https://slashtype.co/outlook), which types saved texts in both Outlooks, Word, browsers and every other app. MIT licence. Outlook and Word are trademarks of Microsoft, which has no part in this.

---

## Use your exported Outlook Quick Parts across New Outlook, Windows, Mac & browsers

Once you export your `.dotm` Quick Parts to CSV/JSON with this script, you can import the whole library directly into **Slashtype** (native Windows & Mac text expander + Chrome/Edge/Firefox & Outlook add-in):

- **Solo Power Users — New Year Lifetime Deal ($19 once through Jan 31, 2027 with code `NEWYEAR27`, regularly $39):** Unlimited snippets across up to **5 Windows or Mac computers** (plus a free tier with 20 snippets on 1 computer): https://slashtype.co/deal/newyear?utm_source=github-outlook-quick-parts&utm_medium=readme&utm_campaign=direct-workflow-pull-jan27
- **IT & Support Teams — Team Starter ($99/yr flat through March 31, 2027):** Up to **10 Windows or Mac computers & 10 people**, zero per-seat fees (shared team Quick Parts library + private snippets per employee): https://slashtype.co/switch?seats=10&os=mixed&from=textexpander-business&role=support&utm_source=github-outlook-quick-parts&utm_medium=readme&utm_campaign=direct-workflow-pull-jan27
- **Offline Clipboard History for Mac ($4.99 once):** Sandboxed macOS clipboard history with zero network permission (keeps client emails, passwords & tokens off cloud clipboards): https://slashtype.co/clipboard-manager-for-mac?utm_source=github-outlook-quick-parts&utm_medium=readme&utm_campaign=direct-workflow-pull-jan27
