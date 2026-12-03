# Optional supplier email configuration

The portal never sends email automatically when a workbook is edited or uploaded.
A user must review the message, choose a recorded supplier address, confirm, and
click Send. RFQ requests and follow-ups require a currently valid NDA at the
moment of sending. NDA reminders can be sent without a current NDA.

For an approved SMTP service, provide these environment variables to the app
process using your organization's approved secret-management mechanism:

- DIIC_SMTP_HOST: SMTP server hostname
- DIIC_SMTP_PORT: 587 (STARTTLS) or 465 (TLS)
- DIIC_SMTP_USER: SMTP authentication username
- DIIC_SMTP_PASSWORD: SMTP password or approved app credential
- DIIC_SMTP_FROM: authorized single sender email address

Do not put credentials in Excel, source code, or a shared ZIP. Restart Streamlit
after configuring them. The SMTP server must permit the selected sender. No
credentials are included and no email has been sent during setup or testing.
The portal uses password-based SMTP authentication; OAuth-only providers need
an approved integration, not a password workaround.

In Vendor Directory & Actions, select a vendor and open "Send a supplier email".
Select NDA reminder, RFQ request, or RFQ follow-up, select a recorded recipient,
review the preview, check the confirmation, and click Send. RFQ messages also
require a non-empty engineering requirement. Acceptance by the SMTP server is
not proof of delivery.

Changes and message actions are session-only. This demo has no authentication,
authorization, durable audit log, retry queue, delivery tracking, or scheduler.
Do not expose it to untrusted users or rely on it for unattended production
mail. Automated reminders require a separately configured secure service,
mail-provider integration, timing rules, approvals, and duplicate prevention.
