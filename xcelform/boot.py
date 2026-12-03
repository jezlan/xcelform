import frappe


def boot_session(bootinfo):
    """Doctypes with XcelForm export enabled, so list views know where to add the export action."""
    if frappe.session.user == "Guest":
        return
    allowed = frappe.get_all("XF Allowed Doctypes", filters={"parent": "XF Settings"}, pluck="doc_type", ignore_permissions=True)
    formats = frappe.get_all("XF Excel Format", filters={"enable": 1}, pluck="doc_type", distinct=True, ignore_permissions=True)
    bootinfo.xcelform = {"doctypes": sorted(set(allowed) | set(formats))}
