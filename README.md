Project Title: Multi-Source Revenue & Billing Reconciliation Pipeline

Tools: Advanced Excel (Excel 2019)

Project Description:
This project simulates a real-world month-end financial operations workflow. You are reconciling sales orders logged by the Sales team (CRM_Orders) against invoices issued by the Accounting team (ERP_Invoices), enriched with product pricing and cost data (Product_Master).


Because Excel 2019 does not support modern dynamic arrays or XLOOKUP, this workflow relies on classic, rock-solid INDEX/MATCH, SUMIFS/COUNTIFS, PivotTables, and Power Query to build a repeatable reconciliation model.



Real-World Business Use Cases

• Month-End Close & Revenue Leakage Detection: Identify sales orders closed in CRM that Accounting forgot to invoice (Missing in ERP).
• Dispute & Variance Resolution: Flag invoices where the billed amount differs from the contracted CRM order amount (Amount Mismatch).
• Unlinked Billing Audit: Catch invoices generated in the ERP system that have no matching sales order (Orphan Invoice).
• Margin & Regional Performance Reporting: Combine product cost data with reconciled sales to analyze true gross profit by region and product category.