import unittest
from io import BytesIO
from unittest.mock import Mock, patch

from docx import Document
from openpyxl import load_workbook
from pptx import Presentation
from pypdf import PdfReader

from qoo10_page import RANKED_PRODUCT_FEATURES, _render_product_report, _render_ranked_product_summary


class ProductReportTests(unittest.TestCase):
    def test_downloads_contain_product_evidence_in_each_format(self):
        item_id = "1106927169"
        source, *features = RANKED_PRODUCT_FEATURES[item_id]
        with patch("qoo10_page.st") as ui:
            _render_product_report(
                "셀리맥스", "더 비타 레티날샷 타이트닝 부스터 15mL", item_id,
                source, features, None, section="test_report",
            )
            downloads = {
                button.kwargs["file_name"].rsplit(".", 1)[-1]: button.kwargs["data"]()
                for button in ui.download_button.call_args_list
            }

        pdf = PdfReader(BytesIO(downloads["pdf"]))
        pdf_text = "\n".join(page.extract_text() for page in pdf.pages)

        word = Document(BytesIO(downloads["docx"]))
        word_text = "\n".join(paragraph.text for paragraph in word.paragraphs)
        word_text += "\n" + "\n".join(cell.text for table in word.tables for row in table.rows for cell in row.cells)

        deck = Presentation(BytesIO(downloads["pptx"]))
        slide_text = "\n".join(shape.text for slide in deck.slides for shape in slide.shapes if shape.has_text_frame)

        for text in (pdf_text, word_text, slide_text):
            for value in ("셀리맥스", "2026-12-08", "1위", "제품 특징", "긍정", "부정", "중립", "측면별 리뷰 반응", "50건"):
                self.assertIn(value, text)

        workbook = load_workbook(BytesIO(downloads["xlsx"]))
        reactions = workbook["공개 리뷰 반응"]
        self.assertEqual(tuple(reactions.cell(row, 1).value for row in range(3, 6)), ("긍정", "부정", "중립"))
        self.assertEqual(sum(reactions.cell(row, 2).value for row in range(3, 6)), 50)
        self.assertEqual(workbook["측면별 리뷰 반응"].max_row, 8)
        self.assertIn(item_id, workbook["출처"]["B3"].hyperlink.target)

    def test_catalog_report_uses_the_catalog_rank(self):
        item_id = "1106927169"
        source, *features = RANKED_PRODUCT_FEATURES[item_id]
        with patch("qoo10_page.st") as ui:
            _render_product_report(
                "셀리맥스", "더 비타 레티날샷 타이트닝 부스터 15mL", item_id,
                source, features, None, section="catalog", catalog_ranking=True,
            )
        excel = ui.download_button.call_args_list[2].kwargs["data"]()
        rows = dict(load_workbook(BytesIO(excel))["상품과 순위"].iter_rows(min_row=3, values_only=True))
        self.assertEqual(rows["기초화장품 상품 순위"], "4위 · 2026-12-08 15:49 일본시간 확인")

    def test_product_without_saved_reviews_exports_only_after_upload_analysis(self):
        item_id = "1030985255"
        loaded = [Mock(original_text="軽くて使いやすいです。")]
        result = {"strengths": [("가벼운 사용감", 1)], "drawbacks": [], "popularity_factors": []}
        run_feature = Mock(return_value=result)
        with patch("qoo10_page.st") as ui, patch("qoo10_page._load_ranked_product_reviews") as load_reviews:
            ui.session_state = {}
            load_reviews.return_value = None
            _render_ranked_product_summary("", "테스트 세럼", item_id, "demo-model", run_feature)
            ui.download_button.assert_not_called()
            run_feature.assert_not_called()

            load_reviews.return_value = loaded
            ui.checkbox.return_value = True
            ui.button.return_value = True
            _render_ranked_product_summary("", "테스트 세럼", item_id, "demo-model", run_feature)
            run_feature.assert_called_once()
            excel = ui.download_button.call_args_list[2].kwargs["data"]()

        workbook = load_workbook(BytesIO(excel))
        self.assertNotIn("공개 리뷰 반응", workbook.sheetnames)
        self.assertEqual(workbook["업로드한 리뷰 분석"]["C3"].value, "가벼운 사용감")
        self.assertTrue(any("업로드한 리뷰 1건" in row[0] for row in workbook["자료 범위"].iter_rows(min_row=3, values_only=True)))


if __name__ == "__main__":
    unittest.main()
