import frappe
from frappe.model.document import Document


class DagaarSoftOpenAIAuditorSettings(Document):
    def validate(self):
        if not frappe.has_role("System Manager"):
            frappe.throw("Only System Manager can change OpenAI Auditor settings.")

