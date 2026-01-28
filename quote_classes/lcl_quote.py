from docxtpl import DocxTemplate
from docx import Document
import pandas as pd
from datetime import datetime
import os


class LCLQuote:
    """
    LCL quotation generator (v5 logic preserved).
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
        pkg_df: pd.DataFrame,
        charges: list,
        dims: str,
        total_volume: float,
        total_gw: float | None,
        total_cw: float | None,
        transport_mode: str,
        quote_id: str,
        date_obj: datetime
    ) -> str:
        """
        Generates LCL quotation document and returns output path
        """

        template_file = os.path.join(
            self.templates_folder, f"{transport_mode}.docx"
        )

        if not os.path.exists(template_file):
            raise FileNotFoundError(
                f"No template found for transport mode '{transport_mode}'. "
                f"Expected: {template_file}"
            )

        # -----------------------------
        # DATE FORMATTING
        # -----------------------------
        date = date_obj.strftime("%d %B %Y")
        month_digit = date_obj.strftime("%m")
        year = date_obj.strftime("%Y")

        # -----------------------------
        # CONTEXT (UNCHANGED FROM v5)
        # -----------------------------
        context = {
            "CLIENT_NAME": qd.client_name,
            "ATTENTION": qd.attention,
            "CLIENT_TELEPHONE": qd.client_telephone,
            "CLIENT_EMAIL": qd.client_email,
            "DATE": date,
            "MONTH_DIGIT": month_digit,
            "YEAR": year,
            "ID": quote_id,
            "COMMODITY": qd.commodity,
            "ORIGIN": qd.origin,
            "DESTINATION": qd.destination,
            "DELIVERY_ADDRESS": qd.delivery_address,
            "PACKAGES": int(pkg_df.quantity.sum()),
            "DIMENSIONS": dims,
            "TOTAL_VOLUME": f"{total_volume:.3f} cbm",
            "G_WEIGHT": f"{total_gw:.2f} kgs" if total_gw is not None else "",
            "C_WEIGHT": f"{total_cw:.2f} kgs" if total_cw is not None else "",
            "charges": charges,
        }

        # -----------------------------
        # RENDER DOCUMENT
        # -----------------------------
        doc = DocxTemplate(template_file)
        doc.render(context)

        temp_file = os.path.join(self.base_path, "temp_lcl.docx")
        doc.save(temp_file)

        final_doc = Document(temp_file)

        # -----------------------------
        # REMOVE EMPTY TABLE ROWS
        # -----------------------------
        for table in final_doc.tables:
            for i in reversed(range(len(table.rows))):
                if all(c.text.strip() == "" for c in table.rows[i].cells):
                    table._tbl.remove(table.rows[i]._tr)

        # -----------------------------
        # SAVE FINAL FILE
        # -----------------------------
        output_file = os.path.join(
            self.out_folder,
            f"Quotation_{quote_id}_{transport_mode}_{datetime.now().strftime('%Y%m%d_%H%M')}.docx"
        )

        final_doc.save(output_file)
        os.remove(temp_file)

        return output_file
