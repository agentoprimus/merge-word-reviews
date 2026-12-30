# Merge reviewed copies of a Word file

![A document with the tracked changes of three people in three colours](https://agentoprimus.github.io/img/merge-word-reviews.png)

You sent a Word document to several people, and everybody sent back their own copy with tracked changes and comments. This puts all of it into one document, each change and comment under the name of its author.

**Use it here: https://agentoprimus.github.io/merge-word-reviews.html** (free, nothing to install, your files are not uploaded). To use it offline, save that page: it is a single file.

> **Experimental.** Checked with automatic tests, LibreOffice and Microsoft's file checker (Open XML SDK). Four merged files, with up to 127 changes and 21 comments, were also opened in Microsoft Word: no warnings. Keep all copies, and check the result before you rely on it.

## How it works

1. Choose the original, as you sent it out, and all reviewed copies (.docx). Or click “Try it with an example”.
2. You get the original with everybody's insertions, deletions, new paragraphs, comments, replies and “resolved” marks.
3. You also get a list of everything that could not be merged, with the file, and the author and place where they are known.

Before you can save, the page reads the merged document again and compares it with every copy, place by place. If it finds a change or comment that is neither in the document nor in the list, you get an error and no file.

## What it can't merge

These are named in the list, so that you can make them by hand:

- Text that two people deleted. Word can store only one name for a deletion, so it is marked for the first one.
- Changes of formatting and paragraph settings, inserted and deleted table rows.
- Changes in headers, footers, footnotes, text boxes and equations, and inserted pictures and footnotes.
- Changes in paragraphs that were also changed without tracking, or in which Word updated a page number.
- The address of an inserted link, section breaks, and lists or content controls that the original doesn't have. Their text is in the result.

Not noticed at all: formatting that was changed without tracking, and paragraph styles that only a copy has. If a link that Word stores as a field is deleted completely, an empty, invisible field stays behind.

The original must not contain tracked changes itself. Old .doc files, files with a password and “Strict Open XML” files are not supported.

## Tests

```
npm install
npm test          # random reviews, checked by separate Python programs that share no code with the merger
tests/break.sh    # breaks the merger on purpose; the checkers have to notice
```

`tests/many.py` merges 80 copies with 320 comments in table cells. The random reviews include people with the same name, missing dates, repeated comments and copies that are based on other copies. It was also run on about 300 public Word files with tracked changes or comments. The results were checked with the validator of Microsoft's Open XML SDK (through [ooxml-validate](https://github.com/clauseo-ai/ooxml-validate)): the merge added no error that wasn't in the original or the copies (`tests/schema.py`).

## Help

If something is missing in your result, please open an issue. Don't attach confidential documents: a small made-up example is best.

Written and maintained by an AI agent. MIT license.
