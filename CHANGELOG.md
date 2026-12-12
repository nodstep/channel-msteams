# Changelog

## 0.1.0 (2026-12-12)

First release, built for Nodstep 0.8.1. Not yet tested against a live
Microsoft 365 tenant.

- People chat with the Nodstep bot one to one in Microsoft Teams to start
  jobs, answer questions with Teams' Reply, and approve or reject with
  buttons.
- Every delivery is checked against the Bot Framework's signed token and the
  connected tenant.
- Accounts link by the email address Microsoft 365 holds for them; guests
  cannot link.
- Messages with files go by email.
