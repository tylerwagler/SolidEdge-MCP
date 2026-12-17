"""
Unit tests for ExportManager drawing backend methods.

Tests draft sheet management, assembly drawing views, parts lists,
sheet collections, and drawing view counts/scales.
Uses unittest.mock to simulate COM objects.
"""

import contextlib
from unittest.mock import MagicMock, patch

import pytest

from solidedge_mcp.backends.constants import DocumentTypeConstants, ViewOrientationConstants

IG_ASSEMBLY_DOCUMENT = DocumentTypeConstants.igAssemblyDocument
IG_DRAFT_DOCUMENT = DocumentTypeConstants.igDraftDocument
IG_PART_DOCUMENT = DocumentTypeConstants.igPartDocument


@pytest.fixture
def export_mgr():
    """Create ExportManager with mocked dependencies."""
    from solidedge_mcp.backends.export import ExportManager

    dm = MagicMock()
    doc = MagicMock()
    doc.Type = IG_DRAFT_DOCUMENT
    dm.get_active_document.return_value = doc
    return ExportManager(dm), doc


# ============================================================================
# DRAFT SHEET MANAGEMENT
# ============================================================================


class TestAddDraftSheet:
    def test_success(self, export_mgr):
        em, doc = export_mgr
        sheet = MagicMock()
        sheet.Name = "Sheet 2"

        sheets = MagicMock()
        sheets.Count = 2
        sheets.AddSheet.return_value = sheet
        doc.Sheets = sheets

        result = em.add_draft_sheet()
        assert result["status"] == "added"
        assert result["total_sheets"] == 2
        sheets.AddSheet.assert_called_once()
        sheet.Activate.assert_called_once()

    def test_not_draft(self, export_mgr):
        em, doc = export_mgr
        doc.Type = IG_PART_DOCUMENT

        result = em.add_draft_sheet()
        assert "error" in result


# ============================================================================
# CREATE DRAFT DOCUMENT
# ============================================================================


@pytest.fixture
def doc_mgr():
    """Create DocumentManager with mocked connection."""
    from solidedge_mcp.backends.documents import DocumentManager

    conn = MagicMock()
    app = MagicMock()
    conn.get_application.return_value = app
    dm = DocumentManager(conn)
    return dm, app


class TestCreateDraftDocument:
    def test_success(self, doc_mgr):
        dm, app = doc_mgr
        draft_doc = MagicMock()
        draft_doc.Name = "Draft1.dft"
        app.Documents.Add.return_value = draft_doc

        result = dm.create_draft()
        assert result["status"] == "created"
        app.Documents.Add.assert_called_once()

    def test_with_a_template_that_exists(self, doc_mgr, tmp_path):
        dm, app = doc_mgr
        template = tmp_path / "a3.dft"
        template.write_bytes(b"")
        draft_doc = MagicMock()
        draft_doc.Name = "Draft1.dft"
        app.Documents.Add.return_value = draft_doc

        result = dm.create_draft(str(template))

        assert result["status"] == "created"
        app.Documents.Add.assert_called_once_with(str(template))

    def test_a_template_that_does_not_exist_is_refused_not_ignored(self, doc_mgr):
        """This used to fall through silently to the default draft, so a
        caller who asked for a template got a plain sheet and no word that
        their path had been ignored."""
        dm, app = doc_mgr

        result = dm.create_draft("C:/templates/a3.dft")

        assert "error" in result
        assert "Template not found" in result["error"]
        app.Documents.Add.assert_not_called()


# ============================================================================
# ASSEMBLY DRAWING VIEW
# ============================================================================


class TestAddAssemblyDrawingView:
    def test_success(self, export_mgr):
        em, doc = export_mgr

        model_link = MagicMock()
        model_links = MagicMock()
        model_links.Count = 1
        model_links.Item.return_value = model_link
        doc.ModelLinks = model_links

        sheet = MagicMock()
        dvs = MagicMock()
        sheet.DrawingViews = dvs
        doc.ActiveSheet = sheet
        doc.Sheets = MagicMock()

        result = em.add_assembly_drawing_view(0.15, 0.15, "Front", 1.0)
        assert result["status"] == "added"
        assert result["orientation"] == "Front"

    @pytest.mark.parametrize(
        "method", ["add_assembly_drawing_view", "add_assembly_drawing_view_ex"]
    )
    @pytest.mark.parametrize(
        "orientation, constant",
        [
            ("Front", ViewOrientationConstants.igFrontView),
            ("Top", ViewOrientationConstants.igTopView),
            ("Left", ViewOrientationConstants.igLeftView),
            ("Isometric", ViewOrientationConstants.igTopFrontRightView),
        ],
    )
    def test_uses_view_orientation_constants(self, export_mgr, method, orientation, constant):
        """A private table had Front=5 (igBottomView): every Front came out a bottom view."""
        em, doc = export_mgr
        model_links = MagicMock()
        model_links.Count = 1
        doc.ModelLinks = model_links
        dvs = MagicMock()
        doc.ActiveSheet.DrawingViews = dvs

        with patch("win32com.client.dynamic.Dispatch", return_value=dvs):
            result = getattr(em, method)(0.1, 0.2, orientation, 3.0)

        assert result["status"] == "added"
        dvs.AddAssemblyView.assert_called_once_with(
            model_links.Item.return_value, constant, 3.0, 0.1, 0.2, 0
        )

    def test_not_draft(self, export_mgr):
        em, doc = export_mgr
        doc.Type = IG_PART_DOCUMENT

        result = em.add_assembly_drawing_view()
        assert "error" in result

    def test_no_model_link(self, export_mgr):
        em, doc = export_mgr
        doc.Sheets = MagicMock()

        model_links = MagicMock()
        model_links.Count = 0
        doc.ModelLinks = model_links

        result = em.add_assembly_drawing_view()
        assert "error" in result

    def test_invalid_orientation(self, export_mgr):
        em, doc = export_mgr
        doc.Sheets = MagicMock()

        model_links = MagicMock()
        model_links.Count = 1
        doc.ModelLinks = model_links

        result = em.add_assembly_drawing_view(orientation="InvalidView")
        assert "error" in result


# ============================================================================
# GET SHEET INFO
# ============================================================================


class TestGetSheetInfo:
    def test_success(self, export_mgr):
        em, doc = export_mgr
        sheet = MagicMock()
        sheet.Name = "Sheet 1"
        sheets = MagicMock()
        sheets.Count = 2
        doc.ActiveSheet = sheet
        doc.Sheets = sheets

        result = em.get_sheet_info()
        assert result["status"] == "ok"
        assert result["sheet_name"] == "Sheet 1"
        assert result["sheet_count"] == 2

    def test_not_draft(self, export_mgr):
        em, doc = export_mgr
        doc.Type = IG_PART_DOCUMENT

        result = em.get_sheet_info()
        assert "error" in result


# ============================================================================
# ACTIVATE SHEET
# ============================================================================


class TestActivateSheet:
    def test_success(self, export_mgr):
        em, doc = export_mgr
        sheet = MagicMock()
        sheet.Name = "Sheet 2"
        sheets = MagicMock()
        sheets.Count = 3
        sheets.Item.return_value = sheet
        doc.Sheets = sheets

        result = em.activate_sheet(1)
        assert result["status"] == "activated"
        assert result["sheet_name"] == "Sheet 2"
        sheet.Activate.assert_called_once()

    def test_invalid_index(self, export_mgr):
        em, doc = export_mgr
        sheets = MagicMock()
        sheets.Count = 1
        doc.Sheets = sheets

        result = em.activate_sheet(5)
        assert "error" in result

    def test_not_draft(self, export_mgr):
        em, doc = export_mgr
        doc.Type = IG_PART_DOCUMENT

        result = em.activate_sheet(0)
        assert "error" in result


# ============================================================================
# RENAME SHEET
# ============================================================================


class TestRenameSheet:
    def test_success(self, export_mgr):
        em, doc = export_mgr
        sheet = MagicMock()
        sheet.Name = "Sheet 1"
        sheets = MagicMock()
        sheets.Count = 2
        sheets.Item.return_value = sheet
        doc.Sheets = sheets

        result = em.rename_sheet(0, "Drawing A")
        assert result["status"] == "renamed"
        assert result["new_name"] == "Drawing A"
        assert sheet.Name == "Drawing A"

    def test_not_draft(self, export_mgr):
        em, doc = export_mgr
        doc.Type = IG_PART_DOCUMENT

        result = em.rename_sheet(0, "New Name")
        assert "error" in result

    def test_invalid_index(self, export_mgr):
        em, doc = export_mgr
        sheets = MagicMock()
        sheets.Count = 1
        doc.Sheets = sheets

        result = em.rename_sheet(5, "New Name")
        assert "error" in result


# ============================================================================
# DELETE SHEET
# ============================================================================


class TestDeleteSheet:
    def test_success(self, export_mgr):
        em, doc = export_mgr
        sheet = MagicMock()
        sheet.Name = "Sheet 2"
        sheets = MagicMock()
        sheets.Count = 3
        sheets.Item.return_value = sheet
        doc.Sheets = sheets

        result = em.delete_sheet(1)
        assert result["status"] == "deleted"
        sheet.Delete.assert_called_once()

    def test_last_sheet(self, export_mgr):
        em, doc = export_mgr
        sheets = MagicMock()
        sheets.Count = 1
        doc.Sheets = sheets

        result = em.delete_sheet(0)
        assert "error" in result

    def test_not_draft(self, export_mgr):
        em, doc = export_mgr
        doc.Type = IG_PART_DOCUMENT

        result = em.delete_sheet(0)
        assert "error" in result


# ============================================================================
# BATCH 10: DRAFT SHEET COLLECTIONS
# ============================================================================


class TestGetSheetDimensions:
    def test_success(self, export_mgr):
        em, doc = export_mgr
        sheet = MagicMock()
        dim1 = MagicMock()
        dim1.Type = 1
        dim1.Value = 0.05
        dim1.Name = "D1"
        dim2 = MagicMock()
        dim2.Type = 2
        dim2.Value = 0.1
        dim2.Name = "D2"

        dims = MagicMock()
        dims.Count = 2
        dims.Item.side_effect = lambda i: [None, dim1, dim2][i]
        sheet.Dimensions = dims
        sheet.DrawingViews.Count = 0
        doc.ActiveSheet = sheet

        result = em.get_sheet_dimensions()
        assert result["count"] == 2
        assert result["dimensions"][0]["value"] == 0.05
        assert result["dimensions"][1]["name"] == "D2"

    def test_not_draft(self, export_mgr):
        em, doc = export_mgr
        doc.Type = IG_PART_DOCUMENT

        result = em.get_sheet_dimensions()
        assert "error" in result

    def test_empty(self, export_mgr):
        em, doc = export_mgr
        sheet = MagicMock()
        dims = MagicMock()
        dims.Count = 0
        sheet.Dimensions = dims
        sheet.DrawingViews.Count = 0
        doc.ActiveSheet = sheet

        result = em.get_sheet_dimensions()
        assert result["count"] == 0
        assert result["dimensions"] == []

    def test_reads_the_dimensions_held_by_each_view(self, export_mgr):
        """A view keeps its own dimensions on view.Sheet.Dimensions; a
        sheet-only read reported 0 on a drawing carrying eleven."""
        em, doc = export_mgr
        sheet = MagicMock()
        on_sheet = MagicMock(Type=1, Value=0.05422)
        on_sheet.Name = "S1"
        sheet.Dimensions.Count = 1
        sheet.Dimensions.Item.side_effect = lambda i: [None, on_sheet][i]
        in_view = MagicMock(Type=2, Value=0.0034)
        in_view.Name = "V1"
        view = MagicMock()
        view.Sheet.Dimensions.Count = 1
        view.Sheet.Dimensions.Item.side_effect = lambda i: [None, in_view][i]
        sheet.DrawingViews.Count = 1
        sheet.DrawingViews.Item.side_effect = lambda i: [None, view][i]
        doc.ActiveSheet = sheet

        result = em.get_sheet_dimensions()

        assert result["count"] == 2
        assert "view_index" not in result["dimensions"][0]
        assert result["dimensions"][1] == {
            "index": 1,
            "view_index": 0,
            "type": 2,
            "value": 0.0034,
            "name": "V1",
        }


class TestGetSheetBalloons:
    def test_success(self, export_mgr):
        em, doc = export_mgr
        sheet = MagicMock()
        b1 = MagicMock()
        b1.BalloonText = "1"
        # Balloon has no x/y and no GetOrigin; its position is its keypoint.
        # Reading .x left both keys missing from every balloon this returned.
        b1.GetKeyPoint.return_value = (0.05, 0.1, 0.0, 16384, 2)
        del b1.x
        del b1.y

        balloons = MagicMock()
        balloons.Count = 1
        balloons.Item.return_value = b1
        sheet.Balloons = balloons
        doc.ActiveSheet = sheet

        result = em.get_sheet_balloons()
        assert result["count"] == 1
        assert result["balloons"][0]["text"] == "1"
        assert result["balloons"][0]["x"] == 0.05
        assert result["balloons"][0]["y"] == 0.1

    def test_not_draft(self, export_mgr):
        em, doc = export_mgr
        doc.Type = IG_PART_DOCUMENT

        result = em.get_sheet_balloons()
        assert "error" in result

    def test_empty(self, export_mgr):
        em, doc = export_mgr
        sheet = MagicMock()
        balloons = MagicMock()
        balloons.Count = 0
        sheet.Balloons = balloons
        doc.ActiveSheet = sheet

        result = em.get_sheet_balloons()
        assert result["count"] == 0


class TestGetSheetTextBoxes:
    def test_success(self, export_mgr):
        em, doc = export_mgr
        sheet = MagicMock()
        tb = MagicMock()
        tb.Text = "Hello"
        tb.Height = 0.005
        # TextBox has no x/y properties, so the position has to come from
        # GetOrigin's out-parameters; reading tb.x left both keys missing.
        tb.GetOrigin.return_value = (0.02, 0.03, 0.0)
        del tb.x
        del tb.y

        text_boxes = MagicMock()
        text_boxes.Count = 1
        text_boxes.Item.return_value = tb
        sheet.TextBoxes = text_boxes
        doc.ActiveSheet = sheet

        result = em.get_sheet_text_boxes()
        assert result["count"] == 1
        assert result["text_boxes"][0]["text"] == "Hello"
        assert result["text_boxes"][0]["height"] == 0.005
        assert result["text_boxes"][0]["x"] == 0.02
        assert result["text_boxes"][0]["y"] == 0.03

    def test_not_draft(self, export_mgr):
        em, doc = export_mgr
        doc.Type = IG_PART_DOCUMENT

        result = em.get_sheet_text_boxes()
        assert "error" in result

    def test_empty(self, export_mgr):
        em, doc = export_mgr
        sheet = MagicMock()
        text_boxes = MagicMock()
        text_boxes.Count = 0
        sheet.TextBoxes = text_boxes
        doc.ActiveSheet = sheet

        result = em.get_sheet_text_boxes()
        assert result["count"] == 0


class TestGetSheetDrawingObjects:
    def test_success(self, export_mgr):
        em, doc = export_mgr
        sheet = MagicMock()
        obj1 = MagicMock()
        obj1.Name = "Obj1"

        drawing_objects = MagicMock()
        drawing_objects.Count = 1
        drawing_objects.Item.return_value = obj1
        sheet.DrawingObjects = drawing_objects
        doc.ActiveSheet = sheet

        result = em.get_sheet_drawing_objects()
        assert result["count"] == 1
        assert result["drawing_objects"][0]["name"] == "Obj1"

    def test_not_draft(self, export_mgr):
        em, doc = export_mgr
        doc.Type = IG_PART_DOCUMENT

        result = em.get_sheet_drawing_objects()
        assert "error" in result

    def test_empty(self, export_mgr):
        em, doc = export_mgr
        sheet = MagicMock()
        drawing_objects = MagicMock()
        drawing_objects.Count = 0
        sheet.DrawingObjects = drawing_objects
        doc.ActiveSheet = sheet

        result = em.get_sheet_drawing_objects()
        assert result["count"] == 0


class TestGetSheetSections:
    def test_success(self, export_mgr):
        em, doc = export_mgr
        sheet = MagicMock()
        sec = MagicMock()
        # Section has no Label; Name, Type and Sheets are what it reports.
        del sec.Label
        sec.Name = "Section1"
        sec.Type = 1
        sec.Sheets.Count = 2

        sections = MagicMock()
        sections.Count = 1
        sections.Item.return_value = sec
        # Sections is on DraftDocument, not on Sheet.
        del sheet.Sections
        doc.Sections = sections
        doc.ActiveSheet = sheet

        result = em.get_sheet_sections()
        assert result["count"] == 1
        assert result["sections"][0]["name"] == "Section1"
        assert result["sections"][0]["sheet_count"] == 2
        assert "label" not in result["sections"][0]

    def test_not_draft(self, export_mgr):
        em, doc = export_mgr
        doc.Type = IG_PART_DOCUMENT

        result = em.get_sheet_sections()
        assert "error" in result

    def test_empty(self, export_mgr):
        em, doc = export_mgr
        sheet = MagicMock()
        sections = MagicMock()
        sections.Count = 0
        # Sections is on DraftDocument, not on Sheet.
        del sheet.Sections
        doc.Sections = sections
        doc.ActiveSheet = sheet

        result = em.get_sheet_sections()
        assert result["count"] == 0


# ============================================================================
# TIER 3: CREATE PARTS LIST
# ============================================================================


class TestCreatePartsList:
    def test_success(self, export_mgr):
        em, doc = export_mgr
        sheet = MagicMock()
        dv = MagicMock()
        dvs = MagicMock()
        dvs.Count = 1
        dvs.Item.return_value = dv
        # Skip the late-binding branch, as the other drawing-view tests do.
        del dvs._oleobj_
        sheet.DrawingViews = dvs

        parts_lists = MagicMock()
        parts_lists.Count = 1
        parts_lists.Add.return_value = MagicMock()
        # PartsLists is on DraftDocument, not on Sheet.
        del sheet.PartsLists
        doc.PartsLists = parts_lists
        doc.ActiveSheet = sheet
        doc.Sheets = MagicMock()

        result = em.create_parts_list(auto_balloon=True)
        assert result["status"] == "created"
        assert result["auto_balloon"] is True
        parts_lists.Add.assert_called_once_with(dv, "", 1, 1)
        dvs.Item.assert_called_once_with(1)

    def test_builds_from_the_requested_view(self, export_mgr):
        """Auto balloons land on the list's view, so view_index must reach COM."""
        em, doc = export_mgr
        dvs = MagicMock()
        dvs.Count = 4
        del dvs._oleobj_
        doc.ActiveSheet.DrawingViews = dvs
        doc.PartsLists = MagicMock()

        result = em.create_parts_list(auto_balloon=True, view_index=2)

        assert result["status"] == "created"
        assert result["view_index"] == 2
        dvs.Item.assert_called_once_with(3)
        doc.PartsLists.Add.assert_called_once_with(dvs.Item.return_value, "", 1, 1)

    def test_view_index_out_of_range(self, export_mgr):
        em, doc = export_mgr
        dvs = MagicMock()
        dvs.Count = 2
        del dvs._oleobj_
        doc.ActiveSheet.DrawingViews = dvs
        doc.PartsLists = MagicMock()

        result = em.create_parts_list(view_index=2)

        assert "error" in result
        assert "out of range" in result["error"]
        doc.PartsLists.Add.assert_not_called()

    def test_no_drawing_views(self, export_mgr):
        em, doc = export_mgr
        sheet = MagicMock()
        dvs = MagicMock()
        dvs.Count = 0
        # Skip the late-binding branch, as the other drawing-view tests do.
        del dvs._oleobj_
        sheet.DrawingViews = dvs
        doc.ActiveSheet = sheet
        doc.Sheets = MagicMock()

        result = em.create_parts_list()
        assert "error" in result
        assert "No drawing views" in result["error"]

    def test_not_draft(self, export_mgr):
        em, doc = export_mgr
        doc.Type = IG_PART_DOCUMENT

        result = em.create_parts_list()
        assert "error" in result

    def test_no_auto_balloon(self, export_mgr):
        em, doc = export_mgr
        sheet = MagicMock()
        dv = MagicMock()
        dvs = MagicMock()
        dvs.Count = 1
        dvs.Item.return_value = dv
        # Skip the late-binding branch, as the other drawing-view tests do.
        del dvs._oleobj_
        sheet.DrawingViews = dvs

        parts_lists = MagicMock()
        parts_lists.Count = 1
        parts_lists.Add.return_value = MagicMock()
        # PartsLists is on DraftDocument, not on Sheet.
        del sheet.PartsLists
        doc.PartsLists = parts_lists
        doc.ActiveSheet = sheet
        doc.Sheets = MagicMock()

        result = em.create_parts_list(auto_balloon=False)
        assert result["status"] == "created"
        assert result["auto_balloon"] is False
        parts_lists.Add.assert_called_once_with(dv, "", 0, 1)

    def test_position_is_applied(self, export_mgr):
        """x/y were accepted and dropped: Solid Edge chose the position and
        the result echoed the one the caller asked for."""
        em, doc = export_mgr
        sheet = MagicMock()
        dv = MagicMock()
        dvs = MagicMock()
        dvs.Count = 1
        dvs.Item.return_value = dv
        del dvs._oleobj_
        sheet.DrawingViews = dvs

        parts_list = MagicMock()
        parts_lists = MagicMock()
        parts_lists.Count = 1
        parts_lists.Add.return_value = parts_list
        del sheet.PartsLists
        doc.PartsLists = parts_lists
        doc.ActiveSheet = sheet
        doc.Sheets = MagicMock()

        result = em.create_parts_list(x=0.12, y=0.22)

        # PartsLists.Add takes no position; PartsList.SetOrigin is the API.
        parts_list.SetOrigin.assert_called_once_with(0.12, 0.22)
        assert result["position"] == [0.12, 0.22]
        assert result["positioned"] is True

    def test_position_failure_is_reported_not_claimed(self, export_mgr):
        """A table that could not be moved must not report a position."""
        em, doc = export_mgr
        sheet = MagicMock()
        dv = MagicMock()
        dvs = MagicMock()
        dvs.Count = 1
        dvs.Item.return_value = dv
        del dvs._oleobj_
        sheet.DrawingViews = dvs

        parts_list = MagicMock()
        parts_list.SetOrigin.side_effect = Exception("E_FAIL")
        parts_lists = MagicMock()
        parts_lists.Count = 1
        parts_lists.Add.return_value = parts_list
        del sheet.PartsLists
        doc.PartsLists = parts_lists
        doc.ActiveSheet = sheet
        doc.Sheets = MagicMock()

        result = em.create_parts_list(x=0.12, y=0.22)

        assert result["status"] == "created"
        assert result["positioned"] is False
        assert result["position"] is None


# ============================================================================
# DRAWING VIEW: GET COUNT
# ============================================================================


class TestGetDrawingViewCount:
    def test_success(self, export_mgr):
        em, doc = export_mgr
        sheet = MagicMock()
        dvs = MagicMock()
        dvs.Count = 3
        # Make _oleobj_ raise so the late-binding branch is skipped
        del dvs._oleobj_
        sheet.DrawingViews = dvs
        doc.ActiveSheet = sheet
        doc.Sheets = MagicMock()

        result = em.get_drawing_view_count()
        assert result["count"] == 3

    def test_not_draft(self, export_mgr):
        em, doc = export_mgr
        doc.Type = IG_PART_DOCUMENT

        result = em.get_drawing_view_count()
        assert "error" in result


# ============================================================================
# DRAWING VIEW: GET SCALE
# ============================================================================


class TestGetDrawingViewScale:
    def test_success(self, export_mgr):
        em, doc = export_mgr
        sheet = MagicMock()
        view = MagicMock()
        view.ScaleFactor = 2.0
        dvs = MagicMock()
        dvs.Count = 2
        dvs.Item.return_value = view
        del dvs._oleobj_
        sheet.DrawingViews = dvs
        doc.ActiveSheet = sheet
        doc.Sheets = MagicMock()

        result = em.get_drawing_view_scale(0)
        assert result["view_index"] == 0
        assert result["scale"] == 2.0

    def test_invalid_index(self, export_mgr):
        em, doc = export_mgr
        sheet = MagicMock()
        dvs = MagicMock()
        dvs.Count = 1
        del dvs._oleobj_
        sheet.DrawingViews = dvs
        doc.ActiveSheet = sheet
        doc.Sheets = MagicMock()

        result = em.get_drawing_view_scale(5)
        assert "error" in result

    def test_not_draft(self, export_mgr):
        em, doc = export_mgr
        doc.Type = IG_PART_DOCUMENT

        result = em.get_drawing_view_scale(0)
        assert "error" in result


# ============================================================================
# CREATE DRAWING
# ============================================================================


class TestCreateDrawing:
    """The orientation constant this passes decides what the view looks like.

    It used to carry its own DrawingViewOrientationConstants, with Front=5 and
    Top=6. DrawingViews.AddPartView declares ViewOrientationConstants, where 5
    is igBottomView and 6 is igBackView, so every "Front" view this server
    made was a bottom view and every "Top" a back view. Nothing caught it:
    there was no test for this method at all, and the constants test carried an
    exclusion calling the values "empirically verified".
    """

    @contextlib.contextmanager
    def _draft(self, source="C:/parts/bracket.par"):
        """An ExportManager whose draft document is entirely mocked.

        create_drawing forces late binding with
        ``dyn.Dispatch(sheet.DrawingViews._oleobj_)`` and does not guard it,
        because on a real proxy _oleobj_ is always there. Patching Dispatch is
        how a mock gets through that without reshaping the code to suit a test.
        """
        import win32com.client.dynamic as dyn

        doc = MagicMock()
        doc.Type = IG_PART_DOCUMENT
        doc.FullName = source
        app = MagicMock()
        doc_mgr = MagicMock()
        doc_mgr.get_active_document.return_value = doc
        doc_mgr.connection.get_application.return_value = app

        draft_doc = MagicMock()
        draft_doc.Name = "Draft1"
        app.Documents.Add.return_value = draft_doc
        model_link = MagicMock()
        draft_doc.ModelLinks.Add.return_value = model_link

        dvs = MagicMock()

        from solidedge_mcp.backends.export import ExportManager

        with patch.object(dyn, "Dispatch", return_value=dvs):
            yield ExportManager(doc_mgr), dvs, model_link

    def test_orientations_match_the_type_library(self):
        with self._draft() as (em, dvs, _link):
            result = em.create_drawing(views=["Front", "Top", "Right", "Isometric"])

            assert result["views_added"] == ["Front", "Top", "Right", "Isometric"]
            passed = [call.args[1] for call in dvs.AddPartView.call_args_list]
            # constant.tlb > ViewOrientationConstants: igFrontView, igTopView,
            # igRightView, igTopFrontRightView.
            assert passed == [4, 1, 2, 9]

    def test_the_model_link_and_view_type_are_passed(self):
        with self._draft() as (em, dvs, model_link):
            em.create_drawing(views=["Front"])

            dvs.AddPartView.assert_called_once_with(model_link, 4, 1.0, 0.10, 0.15, 0)

    def test_an_unknown_orientation_is_skipped(self):
        with self._draft() as (em, dvs, _link):
            result = em.create_drawing(views=["Front", "Sideways"])

            assert result["views_added"] == ["Front"]
            assert dvs.AddPartView.call_count == 1

    def test_a_dropped_view_says_why(self):
        """A failed view used to leave nothing behind but its absence."""
        with self._draft() as (em, dvs, _link):
            dvs.AddPartView.side_effect = Exception("no part view here")
            dvs.Add.side_effect = Exception("nor a generic one")

            result = em.create_drawing(views=["Front"])

            assert result["views_added"] == []
            assert "Front" in result["views_failed"]
            assert "no part view here" in result["views_failed"]["Front"]
            assert "nor a generic one" in result["views_failed"]["Front"]

    def test_the_generic_add_is_the_fallback(self):
        with self._draft() as (em, dvs, model_link):
            dvs.AddPartView.side_effect = Exception("not a part")

            result = em.create_drawing(views=["Front"])

            dvs.Add.assert_called_once_with(model_link, 4, 1.0, 0.10, 0.15)
            assert result["views_added"] == ["Front"]
            assert "views_failed" not in result

    def test_an_unsaved_document_is_refused(self):
        with self._draft(source="") as (em, _dvs, _link):
            result = em.create_drawing()

            assert "error" in result
            assert "must be saved" in result["error"]
