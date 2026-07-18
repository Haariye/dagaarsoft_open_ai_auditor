frappe.ui.form.on("DagaarSoft Open AI Auditor Settings", {
  refresh(frm) {
    frm.dashboard.clear_headline();
    frm.dashboard.set_headline("The OpenAI API key is stored as an encrypted ERPNext password field.");
  },
});

