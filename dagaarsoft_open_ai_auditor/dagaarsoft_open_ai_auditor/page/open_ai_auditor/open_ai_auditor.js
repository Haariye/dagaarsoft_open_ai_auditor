frappe.pages["open-ai-auditor"].on_page_load = function (wrapper) {
  const page = frappe.ui.make_app_page({
    parent: wrapper,
    title: "DagaarSoft Open AI Auditor",
    single_column: true,
  });

  page.main.addClass("dagaarsoft-open-ai-auditor");
  page.set_secondary_action("Settings", () => {
    frappe.set_route("Form", "DagaarSoft Open AI Auditor Settings", "DagaarSoft Open AI Auditor Settings");
  });

  const $root = $(`
    <div class="auditor-layout">
      <section class="auditor-panel">
        <div class="auditor-header">
          <div>
            <h2>Big Company Audit Workbench</h2>
            <p>Run financial statements, ledgers, stock, invoices, payments, and journal-entry checks from one long audit prompt.</p>
          </div>
          <div class="auditor-status text-muted">Checking OpenAI configuration...</div>
        </div>
        <div class="auditor-form"></div>
        <div class="auditor-actions">
          <button class="btn btn-primary run-audit">Run Full Audit</button>
          <button class="btn btn-secondary reset-form">Reset</button>
        </div>
        <div class="auditor-result"></div>
      </section>
    </div>
  `);

  page.main.append($root);

  const fields = {};
  const form = $root.find(".auditor-form");
  const defaultPrompt = [
    "Act as a senior external auditor and forensic financial analyst.",
    "Use every available report and extract to investigate why the company made a loss or gain.",
    "Find material differences, unusual journal entries, stock valuation issues, unpaid receivables/payables, large invoices, unallocated payments, and records that need manual attention.",
    "Separate confirmed evidence from hypotheses. Give exact ERPNext records to review where possible.",
  ].join("\n\n");

  [
    {
      fieldname: "audit_mode",
      label: "Audit Mode",
      fieldtype: "Select",
      options: "Full Company Audit\nPrompt Directed Reports",
      default: "Full Company Audit",
    },
    {
      fieldname: "company",
      label: "Company",
      fieldtype: "Link",
      options: "Company",
      reqd: 1,
    },
    {
      fieldname: "period_a_from_date",
      label: "Period A From Date",
      fieldtype: "Date",
      reqd: 1,
    },
    {
      fieldname: "period_a_to_date",
      label: "Period A To Date",
      fieldtype: "Date",
      reqd: 1,
    },
    {
      fieldname: "period_b_from_date",
      label: "Period B From Date",
      fieldtype: "Date",
      reqd: 1,
    },
    {
      fieldname: "period_b_to_date",
      label: "Period B To Date",
      fieldtype: "Date",
      reqd: 1,
    },
    {
      fieldname: "materiality_amount",
      label: "Materiality Amount",
      fieldtype: "Currency",
      default: 1000,
    },
    {
      fieldname: "materiality_percent",
      label: "Materiality Percent",
      fieldtype: "Float",
      default: 10,
    },
    {
      fieldname: "periodicity",
      label: "Report Periodicity",
      fieldtype: "Select",
      options: "Monthly\nQuarterly\nYearly",
      default: "Monthly",
    },
    {
      fieldname: "max_rows_per_extract",
      label: "Max Rows Per Extract",
      fieldtype: "Int",
      default: 200,
    },
    {
      fieldname: "finance_book",
      label: "Finance Book",
      fieldtype: "Link",
      options: "Finance Book",
    },
    {
      fieldname: "cost_center",
      label: "Cost Center",
      fieldtype: "Link",
      options: "Cost Center",
    },
    {
      fieldname: "project",
      label: "Project",
      fieldtype: "Link",
      options: "Project",
    },
    {
      fieldname: "warehouse",
      label: "Warehouse",
      fieldtype: "Link",
      options: "Warehouse",
    },
    {
      fieldname: "item_code",
      label: "Item",
      fieldtype: "Link",
      options: "Item",
    },
    {
      fieldname: "model",
      label: "OpenAI Model",
      fieldtype: "Data",
      default: "gpt-5.6-terra",
    },
    {
      fieldname: "report_names",
      label: "Report Names For Prompt Directed Mode",
      fieldtype: "Small Text",
      default: "Profit and Loss Statement\nBalance Sheet\nCash Flow\nTrial Balance\nGeneral Ledger\nAccounts Receivable\nAccounts Payable\nStock Ledger\nStock Balance",
      description: "One report name per line. Full Company Audit automatically tries the built-in catalog.",
    },
    {
      fieldname: "prompt",
      label: "Long Audit Prompt",
      fieldtype: "Text",
      reqd: 1,
      default: defaultPrompt,
    },
  ].forEach((definition) => {
    const control = frappe.ui.form.make_control({
      parent: form,
      df: definition,
      render_input: true,
    });
    control.refresh();
    fields[definition.fieldname] = control;
  });

  frappe.call({
    method: "dagaarsoft_open_ai_auditor.api.audit.check_configuration",
    callback: (response) => {
      const config = response.message || {};
      if (config.has_openai_key) {
        $root.find(".auditor-status").removeClass("text-muted").addClass("text-success").text("OpenAI key configured");
      } else {
        $root
          .find(".auditor-status")
          .removeClass("text-muted")
          .addClass("text-warning")
          .html('OpenAI key missing. Open <a href="/app/dagaarsoft-open-ai-auditor-settings">Auditor Settings</a>.');
      }
    },
  });

  $root.find(".reset-form").on("click", () => {
    Object.values(fields).forEach((field) => field.set_value(field.df.default || ""));
    $root.find(".auditor-result").empty();
  });

  $root.find(".run-audit").on("click", () => {
    const payload = {
      audit_mode: fields.audit_mode.get_value(),
      company: fields.company.get_value(),
      report_names: fields.report_names.get_value(),
      period_a: {
        from_date: fields.period_a_from_date.get_value(),
        to_date: fields.period_a_to_date.get_value(),
      },
      period_b: {
        from_date: fields.period_b_from_date.get_value(),
        to_date: fields.period_b_to_date.get_value(),
      },
      materiality_amount: fields.materiality_amount.get_value(),
      materiality_percent: fields.materiality_percent.get_value(),
      periodicity: fields.periodicity.get_value(),
      max_rows_per_extract: fields.max_rows_per_extract.get_value(),
      finance_book: fields.finance_book.get_value(),
      cost_center: fields.cost_center.get_value(),
      project: fields.project.get_value(),
      warehouse: fields.warehouse.get_value(),
      item_code: fields.item_code.get_value(),
      model: fields.model.get_value(),
      prompt: fields.prompt.get_value(),
    };

    const missing = [];
    ["company", "prompt"].forEach((fieldname) => {
      if (!payload[fieldname]) missing.push(fieldname.replace("_", " "));
    });
    if (!payload.period_a.from_date || !payload.period_a.to_date) missing.push("period A dates");
    if (!payload.period_b.from_date || !payload.period_b.to_date) missing.push("period B dates");

    if (missing.length) {
      frappe.msgprint(`Please fill: ${missing.join(", ")}`);
      return;
    }

    $root.find(".run-audit").prop("disabled", true).text("Auditing...");
    $root.find(".auditor-result").html(`
      <div class="alert alert-info">
        Running ERPNext reports and investigation extracts. Large audits can take several minutes.
      </div>
    `);

    frappe.call({
      method: "dagaarsoft_open_ai_auditor.api.audit.run_audit",
      args: { payload: JSON.stringify(payload) },
      freeze: true,
      freeze_message: "DagaarSoft Open AI Auditor is investigating...",
      callback: (response) => {
        const result = response.message || {};
        const findings = result.findings || [];
        const findingList = findings
          .slice(0, 8)
          .map((finding) => `<li><strong>${frappe.utils.escape_html(finding.severity || "")}</strong> ${frappe.utils.escape_html(finding.finding_title || finding.observation || "")}</li>`)
          .join("");
        const files = result.files_to_review || [];
        const fileList = files
          .slice(0, 8)
          .map((item) => `<li>${frappe.utils.escape_html(item.record_type || "")}: ${frappe.utils.escape_html(item.record_name || "")}</li>`)
          .join("");

        $root.find(".auditor-result").html(`
          <div class="alert alert-success">
            <div><strong>Audit complete.</strong> Risk score: ${frappe.utils.escape_html(result.risk_score || "Unknown")}</div>
            <div>${frappe.utils.escape_html(result.summary || "")}</div>
            ${findingList ? `<h5>Top Findings</h5><ul class="auditor-findings">${findingList}</ul>` : ""}
            ${fileList ? `<h5>Records Needing Attention</h5><ul class="auditor-findings">${fileList}</ul>` : ""}
            <a class="btn btn-primary" href="${frappe.utils.escape_html(result.file_url)}" target="_blank" rel="noopener">Download Detailed Excel Audit File</a>
          </div>
        `);
      },
      always: () => {
        $root.find(".run-audit").prop("disabled", false).text("Run Full Audit");
      },
    });
  });
};
