# xgen_doc2chunk/core/processor/ppt_handler.py
"""
PPT Handler - PPT/PPTX Document Processor

Class-based handler for PPT/PPTX files inheriting from BaseHandler.

Options (DocumentProcessor config["presentation"]):
- include_hidden_slides (default True): keep slides hidden in the slide show. When False,
  hidden slides are left out and the other slides keep the file's slide numbers.
- cell_fill (default False): add data-fill='#RRGGBB' (or a theme color name) to table
  cells whose fill is set on the cell.
- layout_text (default False): write the text from the layout IR (reading order, sections,
  figure groups, labels on pictures, connectors, captions, legends, borderless grids). When
  the IR cannot be built the handler falls back to the default path.
- compose_figures (default False): when building the IR, also save one composed picture for
  each group of picture fragments (pictures and outline boxes only, no text is drawn).
- layout_rules (default {}): override RuleConfig values of the layout rules (EMU thresholds,
  section patterns). Unknown keys are ignored.

With every option at its default the output of extract_text is unchanged.
"""
import logging
from typing import Any, Dict, List, Optional, Set, TYPE_CHECKING

from xgen_doc2chunk.core.processor.base_handler import BaseHandler
from xgen_doc2chunk.core.functions.chart_extractor import BaseChartExtractor
from xgen_doc2chunk.core.processor.ppt_helper import (
    ElementType,
    SlideElement,
    extract_table_as_text,
    iter_leaf_shapes,
    process_shape,
    extract_slide_notes,
    merge_slide_elements,
)
from xgen_doc2chunk.core.processor.ppt_helper.ppt_chart_extractor import PPTChartExtractor
from xgen_doc2chunk.core.processor.ppt_helper.ppt_metadata import PPTMetadataExtractor
from xgen_doc2chunk.core.processor.ppt_helper.ppt_image_processor import PPTImageProcessor

if TYPE_CHECKING:
    from xgen_doc2chunk.core.document_processor import CurrentFile
    from xgen_doc2chunk.core.functions.chart_extractor import ChartData

logger = logging.getLogger("document-processor")


def is_hidden_slide(slide) -> bool:
    """True when the slide is hidden in the slide show (p:sld show="0")."""
    try:
        return slide._element.get("show") in ("0", "false")
    except Exception:
        return False


class PPTHandler(BaseHandler):
    """PPT/PPTX File Processing Handler Class"""

    def _create_file_converter(self):
        """Create PPT-specific file converter."""
        from xgen_doc2chunk.core.processor.ppt_helper.ppt_file_converter import PPTFileConverter
        return PPTFileConverter()

    def _create_preprocessor(self):
        """Create PPT-specific preprocessor."""
        from xgen_doc2chunk.core.processor.ppt_helper.ppt_preprocessor import PPTPreprocessor
        return PPTPreprocessor()

    def _create_chart_extractor(self) -> BaseChartExtractor:
        """Create PPT-specific chart extractor."""
        return PPTChartExtractor(self._chart_processor)

    def _create_metadata_extractor(self):
        """Create PPT-specific metadata extractor."""
        return PPTMetadataExtractor()

    def _create_format_image_processor(self):
        """Create PPT-specific image processor."""
        return PPTImageProcessor(
            directory_path=self._image_processor.config.directory_path,
            tag_prefix=self._image_processor.config.tag_prefix,
            tag_suffix=self._image_processor.config.tag_suffix,
            storage_backend=self._image_processor.storage_backend,
        )

    def _presentation_options(self) -> Dict[str, Any]:
        opts = {}
        try:
            opts = dict((self._config or {}).get("presentation") or {})
        except Exception:
            opts = {}
        rules = opts.get("layout_rules")
        return {
            "include_hidden_slides": bool(opts.get("include_hidden_slides", True)),
            "cell_fill": bool(opts.get("cell_fill", False)),
            "layout_text": bool(opts.get("layout_text", False)),
            "compose_figures": bool(opts.get("compose_figures", False)),
            "layout_rules": dict(rules) if isinstance(rules, dict) else {},
        }

    def _read_chart(self, chart) -> Dict[str, Any]:
        """Chart as a dict for the layout IR (values capped at 500 per series)."""
        data = self.chart_extractor.extract(chart)
        series = []
        for s in (getattr(data, "series", None) or [])[:50]:
            values = list((s or {}).get("values") or [])[:500]
            series.append({"name": (s or {}).get("name"), "values": values})
        has_data = bool(data.has_data()) if hasattr(data, "has_data") else bool(series)
        return {
            "chart_type": getattr(data, "chart_type", None),
            "title": getattr(data, "title", None),
            "categories": list(getattr(data, "categories", None) or [])[:500],
            "series": series,
            "has_data": has_data,
            "text": self._format_chart_data(data),
        }

    def _open_presentation(self, current_file: "CurrentFile"):
        """Presentation for the layout IR, or LayoutExtractionError with a code."""
        from xgen_doc2chunk.core.failure import (
            CORRUPT, LEGACY_FORMAT, LayoutExtractionError, sniff_container,
        )
        file_data = current_file.get("file_data", b"") or b""
        container = sniff_container(file_data)
        if container == "ole":
            raise LayoutExtractionError(LEGACY_FORMAT, "binary .ppt file; convert it to .pptx")
        if container != "zip":
            raise LayoutExtractionError(CORRUPT, "not a zip package")
        try:
            prs = self.file_converter.convert(file_data, self.get_file_stream(current_file))
        except Exception as e:
            raise LayoutExtractionError(CORRUPT, type(e).__name__) from e
        return self.preprocess(prs).clean_content

    def _build_layout(self, prs, current_file: "CurrentFile", options: Dict[str, Any],
                      processed_images: Set[str]) -> Dict[str, Any]:
        from xgen_doc2chunk.core.processor.ppt_helper.ppt_layout import LayoutBuilder
        builder = LayoutBuilder(
            image_processor=self.format_image_processor,
            chart_reader=self._read_chart,
            options=options,
            processed_images=processed_images,
        )
        return builder.build(prs, file_name=current_file.get("file_name"))

    def extract_layout(self, current_file: "CurrentFile") -> Dict[str, Any]:
        """
        Read a PPTX file into the layout IR (format "xgen-layout", version 1, unit "emu").

        Pictures are saved with the same image processor as extract_text, so the image tags in
        the IR are the tags extract_text writes for the same pictures.

        Raises:
            LayoutExtractionError: code "legacy_format" for a binary .ppt, "corrupt" when the
                package cannot be opened, "parser_exception" when reading fails.
        """
        from xgen_doc2chunk.core.failure import PARSER_EXCEPTION, LayoutExtractionError
        file_path = current_file.get("file_path", "unknown")
        self.logger.info(f"PPT layout: {file_path}")
        prs = self._open_presentation(current_file)
        try:
            return self._build_layout(prs, current_file, self._presentation_options(), set())
        except LayoutExtractionError:
            raise
        except Exception as e:
            raise LayoutExtractionError(PARSER_EXCEPTION, type(e).__name__) from e

    def _extract_ppt_layout_text(self, current_file: "CurrentFile", extract_metadata: bool,
                                 options: Dict[str, Any]) -> str:
        from xgen_doc2chunk.core.processor.ppt_helper.ppt_layout import render_layout_text
        prs = self._open_presentation(current_file)
        metadata_text = self.extract_and_format_metadata(prs) if extract_metadata else ""
        layout = self._build_layout(prs, current_file, options, set())
        text = render_layout_text(layout, self.create_slide_tag, metadata_text or "")
        stats = layout.get("stats") or {}
        self.logger.info(f"Layout PPT: {len(layout.get('slides') or [])} slides, "
                         f"{stats.get('warnings', 0)} warnings")
        return text

    def extract_text(
        self,
        current_file: "CurrentFile",
        extract_metadata: bool = True,
        **kwargs
    ) -> str:
        """
        Extract text from PPT/PPTX file.

        Args:
            current_file: CurrentFile dict containing file info and binary data
            extract_metadata: Whether to extract metadata
            **kwargs: Additional options

        Returns:
            Extracted text
        """
        file_path = current_file.get("file_path", "unknown")
        self.logger.info(f"PPT processing: {file_path}")
        options = self._presentation_options()
        if options["layout_text"]:
            try:
                return self._extract_ppt_layout_text(current_file, extract_metadata, options)
            except Exception as e:
                self.logger.warning(f"Layout PPT processing failed ({type(e).__name__}: {e}); "
                                    f"using the default path: {file_path}")
        return self._extract_ppt_enhanced(current_file, extract_metadata)

    def extract_text_fast(self, current_file: "CurrentFile") -> str:
        """
        Fast plain-text extraction for pre-scan.

        Iterates slides → shapes (groups expanded) → text_frame paragraphs. Skips: charts,
        embedded images, OLE objects, slide notes (slide notes 는 사용자가 발표용 메모로
        쓰는 경우가 많아 PII 가능성은 낮음 — 필요시 후속 보강). Hidden slides are always
        read here: this pass looks for text that must not be missed.
        """
        file_path = current_file.get("file_path", "unknown")
        file_data = current_file.get("file_data", b"")
        self.logger.info(f"[PPT fast] Plain text extraction: {file_path}")

        try:
            import io as _io
            from pptx import Presentation  # python-pptx
            prs = Presentation(_io.BytesIO(file_data))
            texts = []
            for slide in prs.slides:
                leaf_shapes = list(iter_leaf_shapes(slide.shapes))
                for shape in leaf_shapes:
                    if not getattr(shape, "has_text_frame", False):
                        continue
                    tf = shape.text_frame
                    for para in tf.paragraphs:
                        line = "".join(run.text or "" for run in para.runs).strip()
                        if line:
                            texts.append(line)
                # 표가 있으면 cell 텍스트도 수집
                for shape in leaf_shapes:
                    if getattr(shape, "has_table", False):
                        table = shape.table
                        for row in table.rows:
                            for cell in row.cells:
                                ctext = (cell.text_frame.text or "").strip()
                                if ctext:
                                    texts.append(ctext)
            return "\n".join(texts)
        except Exception as e:
            self.logger.warning(f"[PPT fast] Error on {file_path}: {e} — falling back to extract_text")
            return self.extract_text(current_file, extract_metadata=False)

    def _extract_ppt_enhanced(self, current_file: "CurrentFile", extract_metadata: bool = True) -> str:
        """Enhanced PPT processing with pre-extracted charts."""
        file_path = current_file.get("file_path", "unknown")
        self.logger.info(f"Enhanced PPT processing: {file_path}")

        try:
            # Step 1: Convert to Presentation using file_converter
            file_data = current_file.get("file_data", b"")
            file_stream = self.get_file_stream(current_file)
            prs = self.file_converter.convert(file_data, file_stream)

            # Step 2: Preprocess - may transform prs in the future
            preprocessed = self.preprocess(prs)
            prs = preprocessed.clean_content  # TRUE SOURCE

            options = self._presentation_options()
            result_parts = []
            processed_images: Set[str] = set()
            total_tables = 0
            total_images = 0
            total_charts = 0
            hidden_skipped = 0

            def format_chart(chart) -> str:
                """Chart content for the chart shape being processed."""
                return self._format_chart_data(self.chart_extractor.extract(chart))

            if extract_metadata:
                metadata_text = self.extract_and_format_metadata(prs)
                if metadata_text:
                    result_parts.append(metadata_text)
                    result_parts.append("")

            for slide_idx, slide in enumerate(prs.slides):
                if not options["include_hidden_slides"] and is_hidden_slide(slide):
                    hidden_skipped += 1
                    continue

                slide_tag = self.create_slide_tag(slide_idx + 1)
                result_parts.append(f"\n{slide_tag}\n")

                elements: List[SlideElement] = []

                for shape in slide.shapes:
                    try:
                        elements.extend(process_shape(
                            shape, processed_images, self.format_image_processor,
                            chart_formatter=format_chart, cell_fill=options["cell_fill"],
                        ))
                    except Exception as shape_e:
                        self.logger.warning(f"Error processing shape in slide {slide_idx + 1}: {shape_e}")
                        continue

                elements.sort(key=lambda e: e.sort_key)
                total_tables += sum(1 for e in elements if e.element_type == ElementType.TABLE)
                total_images += sum(1 for e in elements if e.element_type == ElementType.IMAGE)
                total_charts += sum(1 for e in elements if e.element_type == ElementType.CHART)
                slide_content = merge_slide_elements(elements)

                if slide_content.strip():
                    result_parts.append(slide_content)
                else:
                    result_parts.append("[Empty Slide]\n")

                notes_text = extract_slide_notes(slide)
                if notes_text:
                    result_parts.append(f"\n[Slide Notes]\n{notes_text}\n")

            result = "".join(result_parts)
            self.logger.info(f"Enhanced PPT: {len(prs.slides)} slides, {total_tables} tables, "
                           f"{total_images} images, {total_charts} charts"
                           + (f", {hidden_skipped} hidden slides skipped" if hidden_skipped else ""))

            return result

        except Exception as e:
            self.logger.error(f"Error in enhanced PPT processing: {e}")
            import traceback
            self.logger.debug(traceback.format_exc())
            return self._extract_ppt_simple(current_file)

    def _format_chart_data(self, chart_data: "ChartData") -> str:
        """Format ChartData using ChartProcessor."""
        from xgen_doc2chunk.core.functions.chart_extractor import ChartData

        if not isinstance(chart_data, ChartData):
            return ""

        if chart_data.has_data():
            return self.chart_processor.format_chart_data(
                chart_type=chart_data.chart_type,
                title=chart_data.title,
                categories=chart_data.categories,
                series=chart_data.series
            )
        else:
            return self.chart_processor.format_chart_fallback(
                chart_type=chart_data.chart_type,
                title=chart_data.title
            )

    def _extract_ppt_simple(self, current_file: "CurrentFile") -> str:
        """Simple text extraction (fallback)."""
        try:
            file_data = current_file.get("file_data", b"")
            file_stream = self.get_file_stream(current_file)
            prs = self.file_converter.convert(file_data, file_stream)
            include_hidden = self._presentation_options()["include_hidden_slides"]
            result_parts = []

            for slide_idx, slide in enumerate(prs.slides):
                if not include_hidden and is_hidden_slide(slide):
                    continue

                slide_tag = self.create_slide_tag(slide_idx + 1)
                result_parts.append(f"\n{slide_tag}\n")

                slide_texts = []
                for shape in iter_leaf_shapes(slide.shapes):
                    try:
                        if hasattr(shape, "text") and shape.text.strip():
                            slide_texts.append(shape.text.strip())
                        elif hasattr(shape, "table"):
                            table_text = extract_table_as_text(shape.table)
                            if table_text:
                                slide_texts.append(table_text)
                    except:
                        continue

                if slide_texts:
                    result_parts.append("\n".join(slide_texts) + "\n")
                else:
                    result_parts.append("[Empty Slide]\n")

            return "".join(result_parts)

        except Exception as e:
            self.logger.error(f"Error in simple PPT extraction: {e}")
            return f"[PPT file processing failed: {str(e)}]"

