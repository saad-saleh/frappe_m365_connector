# Copyright (c) 2025, Zeke Tierney and contributors
# For license information, please see license.txt

"""
Override of frappe.core.doctype.communication.email.make for M365.

NOTE (Frappe v16): this used to be a copy of core's make/_make from Frappe v15.
On v16 that copy skipped core's newer permission checks (system-user only,
Communication create, Letter Head and Print Format read) and silently dropped
the composer's newer arguments (in_reply_to threading, letterhead,
print_settings, raw_html, add_css, print_style). It now delegates to core so
every check and argument is kept, and only adds the instant send below.

An outgoing M365 Email Account is found by core through EmailAccount.find_outgoing
(see m365email/__init__.py and email_account_override.py), so core's
"missing email account" check passes whenever M365 sending is configured.
"""

import frappe
from frappe.core.doctype.communication.email import make as CoreMake
from frappe.utils import cint


@frappe.whitelist()
def make(**kwargs) -> dict[str, str]:
	"""Core make, then deliver user-initiated emails now rather than at the next flush."""
	result = CoreMake(**kwargs)

	# NOTE: Scheduled (send_after) and already-immediate (now) sends are left to core.
	if cint(kwargs.get("send_email")) and not cint(kwargs.get("now")) and not kwargs.get("send_after"):
		frappe.enqueue(
			"m365email.m365email.email_override.FlushCommunicationEmailQueue",
			queue="short",
			enqueue_after_commit=True,
			communicationName=result["name"],
		)

	return result


def FlushCommunicationEmailQueue(communicationName: str) -> None:
	"""Send a communication's queued emails now instead of at the next scheduled flush."""
	queuedNames = frappe.get_all(
		"Email Queue",
		filters={"communication": communicationName, "status": "Not Sent"},
		pluck="name",
	)
	for queuedName in queuedNames:
		queuedDoc = frappe.get_doc("Email Queue", queuedName)
		# Re-check under this job in case the scheduled flush got there first.
		if queuedDoc.status != "Not Sent":
			continue
		try:
			queuedDoc.send()
		except Exception:
			frappe.log_error(
				title=f"Instant email send failed: {queuedName}",
				message=frappe.get_traceback(),
			)
