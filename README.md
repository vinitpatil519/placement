# Placement tracker — shortlist matching (work in progress)

This repository currently contains a Python component for matching a NeoID in email text and Excel `.xlsx` workbooks. It checks whole identifiers case-insensitively and returns matching sheet/cell locations. A match alone does not establish that a mail is a shortlist; the calling application must verify the message context and company.

Run tests with `python -m unittest discover -s backend -v`.

This is not a deployed application. Gmail authorization, monitoring, opportunity extraction, eligibility evaluation, storage, and the website still need implementation and deployment. Do not commit Gmail messages, credentials, access tokens, or other private placement data.
