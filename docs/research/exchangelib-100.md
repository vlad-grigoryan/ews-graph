# What a local scanner found in 100 Python files using exchangelib

21 December 2026 · ewsgraph 0.2.1 · exchangelib 5.6.1 · Python 3.12.13

**In 49 files, the only finding was about Credentials.** Before rewriting a
mail loop, check how its account signs in. A module might support an on-premises
password branch and an OAuth branch, even when only one runs in production.

| Result in one selected file per repository | Files |
| :--- | ---: |
| Credentials only | 49 |
| Credentials plus other findings | 19 |
| Other findings only | 9 |
| No static findings | 23 |
| Total | 100 |

The scanner flagged 77 files. That does not establish 77 broken applications.
For example, a filter on an unrelated object's field can match an Exchange name.
Conversely, a clean import says nothing about tenant permissions. We maintain
ewsgraph and sell commercial licenses. This is a report about our own tool.

## A practical check

1. Follow the configuration used by the deployed job. Confirm whether its mailbox
   is in Exchange Online and which credential class the job actually constructs.
2. Keep any on-premises EWS flow separate. For an online mailbox, review Graph
   permissions and token handling before changing the reader.
3. On a test mailbox, compare the same folder, date window and unread filter.
   Check message IDs or subjects as well as counts before enabling writes.

## Method and limits

We started with a convenience sample from public GitHub Python code search.
219 source snapshots had a direct import verified with Python's AST. We sorted
by the SHA-256 digest of the lowercase owner/repository name, skipped repeated
owners and identical ASTs, and took the first 100. Distinct owners can still
share code. This sample is neither random across all installations nor a survey
of businesses. Only one file was inspected per repository. No source was run,
no tenant was contacted and the warnings were not manually adjudicated.
The earlier 45-project OAuth review used a different sample and manual review.

[Per-file counts and Git blob IDs](exchangelib-100.csv) identify exact snapshots
without redistributing source files. The GitHub blob API requires a GitHub account
with access to the public repository. Some snapshots may disappear over time.
We ran each file in a separate process. A second scan over the combined directory
gave the same totals of 77 files with findings and 68 with a Credentials finding.

To repeat a row, use a fresh environment with the versions above. Substitute
the repository and blob ID from that row. Inspect the file as text only.

```sh
python -m pip install "ewsgraph[scan]==0.2.1" "exchangelib==5.6.1"
gh api "repos/$REPOSITORY/git/blobs/$BLOB" -H 'Accept: application/vnd.github.raw+json' > sample.py
ewsgraph scan sample.py --json
```

Count a file once if its findings array is nonempty and once in the Credentials
subset if any finding has name `exchangelib.Credentials`. Exit 1 requests review.
Exit 2 is an incomplete scan and is outside the four categories above.

[Scanner guide](https://sdsoftware.io/ewsgraph/#scanner) · [Commercial licensing](../COMMERCIAL_LICENSE.md)
