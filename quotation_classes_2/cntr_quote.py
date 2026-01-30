from docxtpl import DocxTemplate
from docx import Document
from datetime import datetime
import os


class CNTRQuote:
    """
    Container (CNTR) quotation generator – extracted from v6.
    """

    def __init__(self, base_path: str, out_folder: str, templates_folder: str):
        self.base_path = base_path
        self.out_folder = out_folder
        self.templates_folder = templates_folder

        os.makedirs(self.out_folder, exist_ok=True)

    # =====================================================
    # PUBLIC API
    # =====================================================
    def generate(
        self,
        qd,
        charges: list,
        transport_mode: str,
        quote_id: str,
        date_obj: datetime
    ) -> str:
        """
        Generates CNTR quotation document and returns output path
        """

        # -----------------------------
        # TEMPLATE
        # -----------------------------
        template_file = os.path.join(
            self.templates_folder, f"{transport_mode}.docx"
        )

        if not os.path.exists(template_file):
            raise FileNotFoundError(
                f"Missing template: {transport_mode}.docx\n"
                f"Expected in: {self.templates_folder}"
            )

        # -----------------------------
        # DATE FORMATTING
        # -----------------------------
        DATE = date_obj.strftime("%d %B %Y")
        MONTH_DIGIT = date_obj.strftime("%m")
        YEAR = date_obj.strftime("%Y")

        # -----------------------------
        # CONTEXT (CNTR ONLY)
        # -----------------------------
        context = {
            "CLIENT_NAME": qd.client_name,
            "ATTENTION": qd.attention,
            "CLIENT_TELEPHONE": qd.client_telephone,
            "CLIENT_EMAIL": qd.client_email,
            "DATE": DATE,
            "MONTH_DIGIT": MONTH_DIGIT,
            "YEAR": YEAR,
            "ID": quote_id,
            "COMMODITY": qd.commodity,
            "ORIGIN": qd.origin,
            "DESTINATION": qd.destination,
            "DELIVERY_ADDRESS": qd.delivery_address,
            "charges": charges
        }

        # -----------------------------
        # RENDER DOCUMENT
        # -----------------------------
        doc = DocxTemplate(template_file)
        doc.render(context)

        temp_file = os.path.join(self.base_path, "temp_cntr.docx")
        doc.save(temp_file)

        final_doc = Document(temp_file)

        # -----------------------------
        # CLEAN EMPTY TABLE ROWS
        # -----------------------------
        for table in final_doc.tables:
            for i in reversed(range(len(table.rows))):
                if all(c.text.strip() == "" for c in table.rows[i].cells):
                    table._tbl.remove(table.rows[i]._tr)

        # -----------------------------
        # SAVE OUTPUT
        # -----------------------------
        output_file = os.path.join(
            self.out_folder,
            f"Quotation_{quote_id}_{transport_mode}_{datetime.now().strftime('%Y%m%d_%H%M')}.docx"
        )

        final_doc.save(output_file)
        os.remove(temp_file)

        return output_file
