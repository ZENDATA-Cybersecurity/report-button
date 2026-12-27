# Security

Found a weakness? Write to **support@zendata.security** with "Report button security" in the subject, or call +41 22 588 65 90. Please do not open a public issue.

## Rules of this repository

- Only this button is published at `zendata-cybersecurity.github.io`. Another page at the same address could ask for the same sign-in.
- One dependency runs in Outlook: Microsoft's own sign-in library, at a fixed version. Microsoft's `office.js` is loaded from Microsoft.
- The pages accept no script from elsewhere (Content-Security-Policy). Text of an email is only ever shown and sent as text.
- An exercise is reported like any other email. The button does not say which it is, because an attacker can copy the mark of an exercise.
- The log holds a step and a number, never a token, an address or a word of an email.
- No secret belongs here. The client ID in `config.json` is public by design.
