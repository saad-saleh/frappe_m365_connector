# Copyright (c) 2026, contributors
# For license information, please see license.txt

"""Frappe v16 compatibility of the outgoing path: queue gates and the email.make override."""

import inspect
from unittest import TestCase
from unittest.mock import Mock, patch

import frappe

from m365email.m365email.email_queue_override import M365EmailQueue

GRAPH_SEND = "m365email.m365email.send.send_via_m365"
CORE_MAKE = "m365email.m365email.email_override.CoreMake"


def NewGraphQueue(canSend: bool, claimed: bool) -> M365EmailQueue:
	queue = object.__new__(M365EmailQueue)
	queue.m365_send = 1
	queue.name = "QA-mail"
	queue.can_send_now = Mock(return_value=canSend)
	queue.claim = Mock(return_value=claimed)
	queue.db_set = Mock()
	return queue


class TestGraphQueueGates(TestCase):
	def testMutedOrSuspendedQueueIsNotSent(self) -> None:
		queue = NewGraphQueue(canSend=False, claimed=True)
		with patch("frappe.get_hooks", return_value=[]), patch(GRAPH_SEND) as sendGraph:
			queue.send()
		sendGraph.assert_not_called()
		queue.claim.assert_not_called()


	def testRowClaimedByAnotherWorkerIsNotSentTwice(self) -> None:
		queue = NewGraphQueue(canSend=True, claimed=False)
		with patch("frappe.get_hooks", return_value=[]), patch(GRAPH_SEND) as sendGraph:
			queue.send()
		sendGraph.assert_not_called()


	def testClaimedRowIsSentViaGraph(self) -> None:
		queue = NewGraphQueue(canSend=True, claimed=True)
		with patch("frappe.get_hooks", return_value=[]), patch(
			GRAPH_SEND, return_value=True
		) as sendGraph, patch("frappe.db", Mock()):
			queue.send()
		sendGraph.assert_called_once_with(queue)
		queue.db_set.assert_any_call("status", "Sent")


	def testForceSendSkipsOnlyTheCanSendGate(self) -> None:
		queue = NewGraphQueue(canSend=False, claimed=True)
		with patch("frappe.get_hooks", return_value=[]), patch(
			GRAPH_SEND, return_value=True
		) as sendGraph, patch("frappe.db", Mock()):
			queue.send(force_send=True)
		queue.claim.assert_called_once()
		sendGraph.assert_called_once_with(queue)


class TestMakeOverride(TestCase):
	def testCoreMakeAcceptsEveryArgumentTheComposerSends(self) -> None:
		from frappe.core.doctype.communication.email import make as coreMake

		for argument in ("in_reply_to", "letterhead", "print_settings", "raw_html", "add_css"):
			self.assertIn(argument, inspect.signature(coreMake).parameters)


	def testAllArgumentsReachCoreAndInstantSendIsQueued(self) -> None:
		from m365email.m365email import email_override

		arguments = {"doctype": "ToDo", "name": "1", "send_email": "1", "in_reply_to": "COMM-1", "letterhead": "LH"}
		with patch(CORE_MAKE, return_value={"name": "COMM-2", "emails_not_sent_to": ""}) as coreMake, patch(
			"frappe.enqueue"
		) as enqueue:
			result = email_override.make(**arguments)
		coreMake.assert_called_once_with(**arguments)
		self.assertEqual(result["name"], "COMM-2")
		self.assertEqual(enqueue.call_args.kwargs["communicationName"], "COMM-2")


	def testScheduledOrImmediateOrUnsentEmailIsNotFlushed(self) -> None:
		from m365email.m365email import email_override

		for arguments in ({"send_email": 0}, {"send_email": 1, "now": 1}, {"send_email": 1, "send_after": "2030-01-01"}):
			with patch(CORE_MAKE, return_value={"name": "COMM-3"}), patch("frappe.enqueue") as enqueue:
				email_override.make(**arguments)
			enqueue.assert_not_called()


	def testCorePermissionErrorIsNotSwallowed(self) -> None:
		from m365email.m365email import email_override

		with patch(CORE_MAKE, side_effect=frappe.PermissionError), patch("frappe.enqueue") as enqueue:
			with self.assertRaises(frappe.PermissionError):
				email_override.make(send_email=1)
		enqueue.assert_not_called()
