"""Feature tree queries, editing, and extent/treatment operations."""

import contextlib
import math
from typing import Any

from solidedge_mcp.backends.errors import error_result

from ..comutil import com_get, describe_feature_type
from ..constants import DirectionConstants, FeatureStatusConstants, OffsetSideConstants
from ..features._base import feature_index_of
from ..logging import get_logger
from ._base import all_faces, body_of, dispatch_array

_logger = get_logger(__name__)

#: Part.tlb takes ``KeyPointFlags`` (constant.tlb > KeyPointExtentConstants) on
#: every ApplyDirection*Extent overload. There is no "no keypoint" member; 0 is
#: the null value Solid Edge uses when the extent is not keypoint-driven.
_NO_KEYPOINT_FLAGS = 0


def _status_code(raw: Any) -> int | None:
    """The status value out of whatever Feature.Status hands back.

    pywin32 returns it as a pair, ``(code, None)``, because the property
    carries a second out-parameter. Reading the pair as the code left every
    status decoding as "unknown".
    """
    if isinstance(raw, int):
        return raw
    try:
        first = raw[0]
    except (TypeError, IndexError, KeyError):
        return None
    return first if isinstance(first, int) else None


#: Feature.Status values, named. constant.tlb > FeatureStatusConstants.
_FEATURE_STATUS: dict[int | None, str] = {
    FeatureStatusConstants.igFeatureOK: "ok",
    FeatureStatusConstants.igFeatureFailed: "failed",
    FeatureStatusConstants.igFeatureWarned: "warned",
    FeatureStatusConstants.igFeatureSuppressed: "suppressed",
    FeatureStatusConstants.igFeatureRolledBack: "rolled_back",
}


def _is_revolved(feature: Any) -> bool:
    """A revolved feature's extent is an angle; every other feature's is a length."""
    kind = describe_feature_type(com_get(feature, "Type")).get("type", "")
    return "revolv" in str(kind).lower()


def _report_extent(result: dict[str, Any], extent_data: Any, feature: Any) -> None:
    """Name the three values GetDirection{1,2}Extent hands back.

    Part.tlb declares three out-params -- ExtentType, ExtentSide, then
    FiniteDepth (or Angle on a revolved feature, FiniteDistance on a slot)
    -- and no face reference. The code used to read slot 1 as the distance
    and slot 2 as a face, so the side constant was reported as the distance
    and the real value was stringified into face_ref. Verified on Solid Edge
    2026: an extrude read distance=2 (igRight) and face_ref='0.03'.

    A revolved feature's value is an angle in radians; it is reported in
    degrees, the unit at this boundary, with the radians alongside.
    """
    if not (isinstance(extent_data, tuple) and len(extent_data) >= 3):
        result["error_detail"] = (
            f"GetDirectionExtent returned {extent_data!r}; expected (type, side, value)"
        )
        return
    result["extent_type"] = extent_data[0]
    result["extent_side"] = extent_data[1]
    value = extent_data[2]
    if _is_revolved(feature):
        result["angle_radians"] = value
        if isinstance(value, (int, float)):
            result["angle_degrees"] = math.degrees(value)
    else:
        result["distance"] = value


def _extent_value(feature: Any, distance: float) -> float:
    """What to hand ApplyDirection{1,2}Extent: radians for a revolve, meters otherwise."""
    return math.radians(distance) if _is_revolved(feature) else distance


class FeatureQueryMixin:
    """Mixin providing feature tree query and editing methods."""

    doc_manager: Any

    def get_design_edgebar_features(self) -> dict[str, Any]:
        """
        Get the full feature tree from DesignEdgebarFeatures.

        Unlike list_features() which only shows Models, this shows the
        complete design tree including sketches, reference planes, etc.

        ``tree_position`` is the spot in that tree; ``index`` is the one every
        index-taking tool speaks, and is null for an entry that is not a
        feature. The two differ by however many reference planes come first,
        so reporting the tree position as "index" pointed callers at the wrong
        feature.

        Returns:
            Dict with list of all feature tree entries
        """
        try:
            doc = self.doc_manager.get_active_document()

            features = com_get(doc, "DesignEdgebarFeatures")
            if features is None:
                return {"error": "DesignEdgebarFeatures not available"}

            feature_list = []

            for i in range(1, features.Count + 1):
                try:
                    feat = features.Item(i)
                    entry: dict[str, Any] = {"tree_position": i - 1}
                    try:
                        entry["name"] = feat.Name
                    except Exception:
                        entry["name"] = f"Feature_{i}"
                    entry["index"] = feature_index_of(doc, entry["name"])
                    with contextlib.suppress(Exception):
                        entry.update(describe_feature_type(feat.Type))
                    with contextlib.suppress(Exception):
                        entry["suppressed"] = feat.Suppress
                    feature_list.append(entry)
                except Exception:
                    feature_list.append(
                        {"tree_position": i - 1, "index": None, "name": f"Feature_{i}"}
                    )

            return {"features": feature_list, "count": len(feature_list)}
        except Exception as e:
            return error_result(e)

    def rename_feature(self, old_name: str, new_name: str) -> dict[str, Any]:
        """
        Rename a feature in the design tree.

        Args:
            old_name: Current feature name
            new_name: New feature name

        Returns:
            Dict with status
        """
        try:
            doc = self.doc_manager.get_active_document()

            features = com_get(doc, "DesignEdgebarFeatures")
            if features is None:
                return {"error": "DesignEdgebarFeatures not available"}

            for i in range(1, features.Count + 1):
                try:
                    feat = features.Item(i)
                    if com_get(feat, "Name") == old_name:
                        feat.Name = new_name
                        return {"status": "renamed", "old_name": old_name, "new_name": new_name}
                except Exception:
                    continue

            return {"error": f"Feature '{old_name}' not found"}
        except Exception as e:
            return error_result(e)

    def suppress_feature(self, feature_name: str) -> dict[str, Any]:
        """
        Suppress a feature by name.

        Suppressed features are hidden and excluded from computation.

        Args:
            feature_name: Name of the feature to suppress

        Returns:
            Dict with status
        """
        try:
            doc = self.doc_manager.get_active_document()
            features = doc.DesignEdgebarFeatures

            for i in range(1, features.Count + 1):
                feat = features.Item(i)
                try:
                    if feat.Name == feature_name:
                        feat.Suppress = True
                        return {"status": "suppressed", "feature": feature_name}
                except Exception:
                    continue

            return {"error": f"Feature '{feature_name}' not found"}
        except Exception as e:
            return error_result(e)

    def unsuppress_feature(self, feature_name: str) -> dict[str, Any]:
        """
        Unsuppress a feature by name.

        Args:
            feature_name: Name of the feature to unsuppress

        Returns:
            Dict with status
        """
        try:
            doc = self.doc_manager.get_active_document()
            features = doc.DesignEdgebarFeatures

            for i in range(1, features.Count + 1):
                feat = features.Item(i)
                try:
                    if feat.Name == feature_name:
                        feat.Suppress = False
                        return {"status": "unsuppressed", "feature": feature_name}
                except Exception:
                    continue

            return {"error": f"Feature '{feature_name}' not found"}
        except Exception as e:
            return error_result(e)

    def delete_feature(self, feature_name: str) -> dict[str, Any]:
        """
        Delete a feature by name.

        Finds the feature in the DesignEdgebarFeatures collection and deletes it.

        Args:
            feature_name: Name of the feature to delete

        Returns:
            Dict with deletion status
        """
        try:
            doc = self.doc_manager.get_active_document()

            debf = com_get(doc, "DesignEdgebarFeatures")
            if debf is None:
                return {"error": "Document does not support feature deletion"}

            for i in range(1, debf.Count + 1):
                try:
                    feat = debf.Item(i)
                    if com_get(feat, "Name") == feature_name:
                        feat.Delete()
                        return {"status": "deleted", "feature_name": feature_name}
                except Exception:
                    continue

            return {"error": f"Feature '{feature_name}' not found"}
        except Exception as e:
            return error_result(e)

    def get_feature_status(self, feature_name: str) -> dict[str, Any]:
        """
        Get the status of a feature (OK, suppressed, failed, etc.).

        Looks up a feature by name and queries its status properties.

        Args:
            feature_name: Name of the feature

        Returns:
            Dict with feature status info
        """
        try:
            doc = self.doc_manager.get_active_document()

            features = com_get(doc, "DesignEdgebarFeatures")
            if features is None:
                return {"error": "DesignEdgebarFeatures not available"}

            for i in range(1, features.Count + 1):
                try:
                    feat = features.Item(i)
                    if com_get(feat, "Name") == feature_name:
                        # i - 1 is the position in the Pathfinder tree, which
                        # holds the reference planes too. Reporting that as
                        # "index" pointed callers at a different feature: the
                        # base extrusion read as index 3, and renaming index 3
                        # hit the third cutout instead.
                        result: dict[str, Any] = {
                            "feature_name": feature_name,
                            "index": feature_index_of(doc, feature_name),
                            "tree_position": i - 1,
                        }
                        with contextlib.suppress(Exception):
                            code = _status_code(feat.Status)
                            result["status_code"] = code
                            # 1216476310 on its own says nothing; the enum
                            # turns it into "ok", "failed", "warned",
                            # "suppressed" or "rolled_back".
                            result["status"] = _FEATURE_STATUS.get(code, "unknown")
                        with contextlib.suppress(Exception):
                            result["is_suppressed"] = feat.Suppress
                        try:
                            status_ex = feat.GetStatusEx()
                            result["status_ex"] = status_ex
                        except Exception:
                            pass
                        with contextlib.suppress(Exception):
                            result.update(describe_feature_type(feat.Type))
                        return result
                except Exception:
                    continue

            return {"error": f"Feature '{feature_name}' not found"}
        except Exception as e:
            return error_result(e)

    def get_feature_profiles(self, feature_name: str) -> dict[str, Any]:
        """
        Get the sketch profiles associated with a feature.

        Uses Feature.GetProfiles() to find which sketches drive the feature.

        Args:
            feature_name: Name of the feature

        Returns:
            Dict with profile info
        """
        try:
            doc = self.doc_manager.get_active_document()

            features = com_get(doc, "DesignEdgebarFeatures")
            if features is None:
                return {"error": "DesignEdgebarFeatures not available"}

            target = None
            for i in range(1, features.Count + 1):
                try:
                    feat = features.Item(i)
                    if com_get(feat, "Name") == feature_name:
                        target = feat
                        break
                except Exception:
                    continue

            if target is None:
                return {"error": f"Feature '{feature_name}' not found"}

            profiles = []
            try:
                result = target.GetProfiles()
                if result is not None:
                    if isinstance(result, tuple) and len(result) >= 2:
                        result[0]
                        profile_array = result[1]
                    else:
                        profile_array = result

                    if profile_array is not None and hasattr(profile_array, "__iter__"):
                        for p in profile_array:
                            p_info = {}
                            with contextlib.suppress(Exception):
                                p_info["name"] = p.Name
                            with contextlib.suppress(Exception):
                                p_info["status"] = p.Status
                            profiles.append(p_info)
            except Exception as e:
                return {
                    "feature_name": feature_name,
                    "profiles": [],
                    "note": f"GetProfiles not supported: {str(e)}",
                }

            return {"feature_name": feature_name, "profiles": profiles, "count": len(profiles)}
        except Exception as e:
            return error_result(e)

    def get_feature_parents(self, feature_name: str) -> dict[str, Any]:
        """Report that a feature's parents are not exposed through COM.

        This read ``feature.Parents``. No Solid Edge interface has a
        ``Parents`` member, so the read raised and the method returned an
        empty list with a "not available" note that read like a quirk of the
        document rather than a call that could never work. Verified against
        every scraped type library.

        Args:
            feature_name: The feature that was to be inspected.

        Returns:
            Dict with an ``unsupported`` error naming what can be read instead.
        """
        return {
            "error": (
                "Solid Edge does not expose a feature's parent features through "
                "COM; no interface has a Parents member. Read the sketches a "
                "feature was built from with "
                "solidedge://model/feature/{name}/profiles, and the whole "
                "Pathfinder tree in order with "
                "solidedge://model/edgebar-features."
            ),
            "unsupported": True,
            "feature_name": feature_name,
        }

    def get_feature_dimensions(self, feature_name: str) -> dict[str, Any]:
        """
        Get the dimensions/parameters of a specific feature.

        Uses Feature.GetDimensions() to retrieve all dimension objects
        associated with a feature, then reads their names and values.

        Args:
            feature_name: Name of the feature (from list_features)

        Returns:
            Dict with feature dimensions (name, value, units)
        """
        try:
            doc = self.doc_manager.get_active_document()

            # Find the feature by name
            features = doc.DesignEdgebarFeatures
            target_feature = None
            for i in range(1, features.Count + 1):
                feat = features.Item(i)
                try:
                    if feat.Name == feature_name:
                        target_feature = feat
                        break
                except Exception:
                    continue

            if target_feature is None:
                return {"error": f"Feature '{feature_name}' not found"}

            dimensions = []
            try:
                # Part.tlb <feature>.GetDimensions(
                #   NumDimensions VT_I4* [out],
                #   Dimensions SAFEARRAY(VT_DISPATCH)* [in,out])
                # NumDimensions precedes the buffer, so Dimensions goes in by
                # keyword; Solid Edge resizes the array it is handed.
                result = target_feature.GetDimensions(Dimensions=dispatch_array([]))
                if result is not None:
                    # result may be a tuple (count, array) or just an array
                    if isinstance(result, tuple) and len(result) >= 2:
                        result[0]
                        dim_array = result[1]
                    else:
                        dim_array = result

                    # Process dimension objects
                    if dim_array is not None:
                        try:
                            # Try iterating as a collection
                            if hasattr(dim_array, "__iter__"):
                                for dim in dim_array:
                                    dim_info = {}
                                    with contextlib.suppress(Exception):
                                        dim_info["name"] = dim.Name
                                    with contextlib.suppress(Exception):
                                        dim_info["value"] = dim.Value
                                    with contextlib.suppress(Exception):
                                        dim_info["formula"] = dim.Formula
                                    dimensions.append(dim_info)
                        except Exception:
                            dimensions.append({"raw": str(dim_array)})
            except Exception as e:
                # Some features may not support GetDimensions
                return {
                    "feature_name": feature_name,
                    "dimensions": [],
                    "note": f"GetDimensions not supported: {str(e)}",
                }

            return {
                "feature_name": feature_name,
                "dimensions": dimensions,
                "count": len(dimensions),
            }
        except Exception as e:
            return error_result(e)

    def get_vertex_count(self) -> dict[str, Any]:
        """
        Get the total vertex count on the model body.

        Enumerates vertices via faces (same approach as edge counting).

        Returns:
            Dict with vertex count
        """
        try:
            doc, model = self._get_first_model()
            body = body_of(model)

            faces = all_faces(body, model)
            total_vertices = 0

            for fi in range(1, faces.Count + 1):
                try:
                    face = faces.Item(fi)
                    vertices = face.Vertices
                    total_vertices += com_get(vertices, "Count", 0)
                except Exception:
                    pass

            return {
                "total_vertex_references": total_vertices,
                "face_count": faces.Count,
                "note": "Shared vertices are counted once per face",
            }
        except Exception as e:
            return error_result(e)

    # =================================================================
    # EXTENTS
    # =================================================================

    def get_direction1_extent(self, feature_name: str) -> dict[str, Any]:
        """
        Get Direction 1 extent data from a named feature.

        Calls feature.GetDirection1Extent() which returns extent type,
        distance, and optionally a face reference.

        Args:
            feature_name: Name of the feature in the design tree

        Returns:
            Dict with extent_type, distance, and feature_name
        """
        try:
            feature, doc = self._find_feature(feature_name)
            if feature is None:
                return {"error": f"Feature '{feature_name}' not found"}

            result: dict[str, Any] = {"feature_name": feature_name}
            try:
                extent_data = feature.GetDirection1Extent()
                _report_extent(result, extent_data, feature)
            except Exception as e:
                result["error_detail"] = f"GetDirection1Extent failed: {e}"

            return result
        except Exception as e:
            return error_result(e)

    def set_direction1_extent(
        self,
        feature_name: str,
        extent_type: int,
        distance: float = 0.0,
        extent_side: int = DirectionConstants.igRight,
    ) -> dict[str, Any]:
        """
        Set Direction 1 extent on a named feature.

        Part.tlb <feature>.ApplyDirection1Extent(
            ExtentType FeaturePropertyConstants [in],
            ExtentSide FeaturePropertyConstants [in],
            FiniteDepth/Angle VT_R8 [in],
            KeyPointOrTangentFace VT_DISPATCH [in],
            KeyPointFlags KeyPointExtentConstants [in])

        All five arguments are required. The keypoint slots are only used by
        keypoint-driven extents; this server cannot select a KeyPoint, so it
        passes None/0 and supports the distance-driven extents.

        Args:
            feature_name: Name of the feature in the design tree
            extent_type: Extent type constant (13=Finite, 16=ThroughAll, 44=None)
            distance: Extent distance in meters when extent_type is Finite. For a
                revolved feature this is the angle in DEGREES; it is converted to
                radians before COM.
            extent_side: Side constant (1=Left/Reverse, 2=Right/Normal, 3=Symmetric)

        Returns:
            Dict with status
        """
        try:
            feature, doc = self._find_feature(feature_name)
            if feature is None:
                return {"error": f"Feature '{feature_name}' not found"}

            feature.ApplyDirection1Extent(
                extent_type, extent_side, _extent_value(feature, distance), None, _NO_KEYPOINT_FLAGS
            )

            return {
                "status": "updated",
                "feature_name": feature_name,
                "extent_type": extent_type,
                "extent_side": extent_side,
                "distance": distance,
            }
        except Exception as e:
            return error_result(e)

    def get_direction2_extent(self, feature_name: str) -> dict[str, Any]:
        """
        Get Direction 2 extent data from a named feature.

        Calls feature.GetDirection2Extent() which returns extent type,
        distance, and optionally a face reference.

        Args:
            feature_name: Name of the feature in the design tree

        Returns:
            Dict with extent_type, distance, and feature_name
        """
        try:
            feature, doc = self._find_feature(feature_name)
            if feature is None:
                return {"error": f"Feature '{feature_name}' not found"}

            result: dict[str, Any] = {"feature_name": feature_name}
            try:
                extent_data = feature.GetDirection2Extent()
                _report_extent(result, extent_data, feature)
            except Exception as e:
                result["error_detail"] = f"GetDirection2Extent failed: {e}"

            return result
        except Exception as e:
            return error_result(e)

    def set_direction2_extent(
        self,
        feature_name: str,
        extent_type: int,
        distance: float = 0.0,
        extent_side: int = DirectionConstants.igRight,
    ) -> dict[str, Any]:
        """
        Set Direction 2 extent on a named feature.

        Part.tlb <feature>.ApplyDirection2Extent(
            ExtentType FeaturePropertyConstants [in],
            ExtentSide FeaturePropertyConstants [in],
            FiniteDepth/Angle VT_R8 [in],
            KeyPointOrTangentFace VT_DISPATCH [in],
            KeyPointFlags KeyPointExtentConstants [in])

        All five arguments are required; see set_direction1_extent for why the
        keypoint slots are None/0.

        Args:
            feature_name: Name of the feature in the design tree
            extent_type: Extent type constant (13=Finite, 16=ThroughAll, 44=None)
            distance: Extent distance in meters when extent_type is Finite. For a
                revolved feature this is the angle in DEGREES; it is converted to
                radians before COM.
            extent_side: Side constant (1=Left/Reverse, 2=Right/Normal, 3=Symmetric)

        Returns:
            Dict with status
        """
        try:
            feature, doc = self._find_feature(feature_name)
            if feature is None:
                return {"error": f"Feature '{feature_name}' not found"}

            feature.ApplyDirection2Extent(
                extent_type, extent_side, _extent_value(feature, distance), None, _NO_KEYPOINT_FLAGS
            )

            return {
                "status": "updated",
                "feature_name": feature_name,
                "extent_type": extent_type,
                "extent_side": extent_side,
                "distance": distance,
            }
        except Exception as e:
            return error_result(e)

    # =================================================================
    # THIN WALL OPTIONS
    # =================================================================

    def get_thin_wall_options(self, feature_name: str) -> dict[str, Any]:
        """
        Report the thin-wall features currently on the model.

        There is no feature.GetThinWallOptions() in part.tlb. A thin wall is
        its own feature: the Model.Thinwalls collection holds Thinwall objects,
        each with read-write Thickness and ThicknessSide properties. This reads
        that collection back.

        Args:
            feature_name: Name of the feature in the design tree (reported
                back for identification; the Thinwalls collection is per-model)

        Returns:
            Dict with thinwall_count and a list of {name, thickness,
            thickness_side} entries
        """
        try:
            feature, doc = self._find_feature(feature_name)
            if feature is None:
                return {"error": f"Feature '{feature_name}' not found"}

            try:
                _doc, model = self._get_first_model()
            except Exception as e:
                return {"error": f"Model not reachable: {e}"}

            result: dict[str, Any] = {"feature_name": feature_name}
            try:
                thinwalls = model.Thinwalls
                entries = []
                for i in range(1, com_get(thinwalls, "Count", 0) + 1):
                    tw = thinwalls.Item(i)
                    entries.append(
                        {
                            "name": com_get(tw, "Name", f"Thinwall_{i}"),
                            "thickness": com_get(tw, "Thickness"),
                            "thickness_side": com_get(tw, "ThicknessSide"),
                        }
                    )
                result["thinwall_count"] = len(entries)
                result["thinwalls"] = entries
            except Exception as e:
                result["error_detail"] = f"Reading Model.Thinwalls failed: {e}"

            return result
        except Exception as e:
            return error_result(e)

    def set_thin_wall_options(
        self,
        feature_name: str,
        thickness: float,
        thickness_side: int = DirectionConstants.igRight,
        thin_wall: bool = True,
        add_end_caps: bool = False,
        remove_inside_material: bool = False,
    ) -> dict[str, Any]:
        """
        Add or remove a thin wall on the model.

        There is no feature.SetThinWallOptions() in part.tlb. The real object
        model is Model.Thinwalls.Add(ThicknessSide, CommonThickness, ...),
        which returns a Thinwall feature; Thinwall.Delete removes it. The
        per-feature extent API (edit_feature_extent set_thin_wall) remains the
        way to drive the ThinWall flag on an individual protrusion.

        Args:
            feature_name: Name of the feature in the design tree (validated to
                exist; the thin wall itself is added at model level)
            thickness: Wall thickness in meters
            thickness_side: Side constant (1=Left, 2=Right, 3=Symmetric)
            thin_wall: True adds a thinwall, False deletes existing ones
            add_end_caps: Accepted for compatibility; Thinwalls.Add has no
                end-cap argument
            remove_inside_material: Accepted for compatibility; not consumed

        Returns:
            Dict with status
        """
        try:
            feature, doc = self._find_feature(feature_name)
            if feature is None:
                return {"error": f"Feature '{feature_name}' not found"}

            try:
                _doc, model = self._get_first_model()
            except Exception as e:
                return {"error": f"Model not reachable: {e}"}

            if thin_wall:
                tw = model.Thinwalls.Add(thickness_side, thickness)
                applied = {
                    "name": com_get(tw, "Name", None),
                    "thickness": com_get(tw, "Thickness", thickness),
                    "thickness_side": com_get(tw, "ThicknessSide", thickness_side),
                }
            else:
                removed = 0
                thinwalls = model.Thinwalls
                # Delete backwards so Item indices stay valid.
                for i in range(com_get(thinwalls, "Count", 0), 0, -1):
                    with contextlib.suppress(Exception):
                        thinwalls.Item(i).Delete()
                        removed += 1
                applied = {"removed": removed}

            return {
                "status": "updated",
                "feature_name": feature_name,
                "thin_wall": thin_wall,
                "add_end_caps": add_end_caps,
                "remove_inside_material": remove_inside_material,
                "thickness": thickness,
                "thickness_side": thickness_side,
                "thinwall": applied,
                "implementation": "Model.Thinwalls.Add/Delete (no SetThinWallOptions in part.tlb)",
            }
        except Exception as e:
            return error_result(e)

    # =================================================================
    # FACE OFFSET DATA
    # =================================================================

    def get_from_face_offset(self, feature_name: str) -> dict[str, Any]:
        """
        Get the 'from face' offset data from a named feature.

        Calls feature.GetFromFaceOffsetData() which returns the offset
        distance and optionally a face reference.

        Args:
            feature_name: Name of the feature in the design tree

        Returns:
            Dict with offset distance and face reference info
        """
        try:
            feature, doc = self._find_feature(feature_name)
            if feature is None:
                return {"error": f"Feature '{feature_name}' not found"}

            result: dict[str, Any] = {"feature_name": feature_name}
            try:
                offset_data = feature.GetFromFaceOffsetData()
                if isinstance(offset_data, tuple):
                    result["offset"] = offset_data[0] if len(offset_data) > 0 else None
                    has_face = len(offset_data) > 1 and offset_data[1] is not None
                    result["face_ref"] = str(offset_data[1]) if has_face else None
                else:
                    result["offset"] = offset_data
            except Exception as e:
                result["error_detail"] = f"GetFromFaceOffsetData failed: {e}"

            return result
        except Exception as e:
            return error_result(e)

    def set_from_face_offset(
        self, feature_name: str, offset: float, offset_side: int | None = None
    ) -> dict[str, Any]:
        """
        Set the 'from face' offset on a named feature.

        Part.tlb <feature>.SetFromFaceOffsetData(
            FromFaceOrPlane VT_DISPATCH [in],
            FromFaceOffsetSide OffsetSideConstants [in],
            FromFaceOffsetDistance VT_R8 [in])

        All three arguments are required. This server cannot select a Face or
        reference plane, so the face already attached to the feature is read
        back with GetFromFaceOffsetData() and re-applied with the new offset.
        A feature with no from-face cannot be edited here.

        Args:
            feature_name: Name of the feature in the design tree
            offset: Offset distance in meters
            offset_side: OffsetSideConstants (1=Left, 2=Right, 44=None);
                None keeps the side already on the feature

        Returns:
            Dict with status
        """
        try:
            feature, doc = self._find_feature(feature_name)
            if feature is None:
                return {"error": f"Feature '{feature_name}' not found"}

            # GetFromFaceOffsetData(FromFaceOrPlane [out], FromFaceOffsetSide
            # [out], FromFaceOffsetDistance [out]) - no arguments to pass.
            current = feature.GetFromFaceOffsetData()
            from_face = current[0] if isinstance(current, tuple) and current else None
            if from_face is None:
                return {
                    "error": (
                        f"Feature '{feature_name}' has no from-face to offset. "
                        "SetFromFaceOffsetData needs a Face or reference plane "
                        "object, which this server cannot select. Create the "
                        "from-to extent in the Solid Edge UI first."
                    ),
                    "unsupported": True,
                }

            side = offset_side
            if side is None:
                side = current[1] if len(current) > 1 else OffsetSideConstants.seOffsetNone

            feature.SetFromFaceOffsetData(from_face, side, offset)

            return {
                "status": "updated",
                "feature_name": feature_name,
                "offset": offset,
                "offset_side": side,
            }
        except Exception as e:
            return error_result(e)

    def get_to_face_offset(self, feature_name: str) -> dict[str, Any]:
        """
        Get the 'to face' offset data from a feature.

        Complementary to get_from_face_offset. Returns the to-face/plane,
        offset side, and offset distance for from-to extrusions.

        Args:
            feature_name: Name of the feature

        Returns:
            Dict with to-face offset info (side, distance)
        """
        try:
            feature, doc = self._find_feature(feature_name)
            if feature is None:
                return {"error": f"Feature '{feature_name}' not found"}

            result = feature.GetToFaceOffsetData()
            # Returns (ToFaceOrPlane, ToFaceOffsetSide, ToFaceOffsetDistance)
            info: dict[str, Any] = {"feature": feature_name}
            if isinstance(result, tuple) and len(result) >= 3:
                info["to_face_offset_side"] = result[1]
                info["to_face_offset_distance"] = result[2]
            else:
                info["raw_result"] = str(result)

            return info
        except Exception as e:
            return error_result(e)

    def set_to_face_offset(
        self, feature_name: str, offset_side: int, distance: float
    ) -> dict[str, Any]:
        """
        Set the 'to face' offset data on a feature.

        Args:
            feature_name: Name of the feature
            offset_side: Offset side constant (1=igLeft, 2=igRight)
            distance: Offset distance in meters

        Returns:
            Dict with status
        """
        try:
            feature, doc = self._find_feature(feature_name)
            if feature is None:
                return {"error": f"Feature '{feature_name}' not found"}

            # Get current to-face to pass it back
            current = feature.GetToFaceOffsetData()
            to_face = current[0] if isinstance(current, tuple) else None

            feature.SetToFaceOffsetData(to_face, offset_side, distance)
            return {
                "status": "set",
                "feature": feature_name,
                "offset_side": offset_side,
                "distance": distance,
            }
        except Exception as e:
            return error_result(e)

    # =================================================================
    # BODY ARRAY
    # =================================================================

    def get_body_array(self, feature_name: str) -> dict[str, Any]:
        """
        Get the body array from a named feature.

        Calls feature.GetBodyArray() to retrieve the array of body
        references associated with a multi-body feature.

        Args:
            feature_name: Name of the feature in the design tree

        Returns:
            Dict with body count and body info
        """
        try:
            feature, doc = self._find_feature(feature_name)
            if feature is None:
                return {"error": f"Feature '{feature_name}' not found"}

            result: dict[str, Any] = {"feature_name": feature_name}
            try:
                body_array = feature.GetBodyArray()
                bodies: list[dict[str, Any]] = []
                if body_array is not None:
                    if isinstance(body_array, (list, tuple)):
                        for idx, body in enumerate(body_array):
                            body_info: dict[str, Any] = {"index": idx}
                            with contextlib.suppress(Exception):
                                body_info["name"] = body.Name
                            with contextlib.suppress(Exception):
                                body_info["volume"] = body.Volume
                            bodies.append(body_info)
                    else:
                        bodies.append({"index": 0, "raw": str(body_array)})
                result["bodies"] = bodies
                result["count"] = len(bodies)
            except Exception as e:
                result["error_detail"] = f"GetBodyArray failed: {e}"
                result["bodies"] = []
                result["count"] = 0

            return result
        except Exception as e:
            return error_result(e)

    def set_body_array(
        self, feature_name: str, body_indices: list[int], multi_body_cut: bool = True
    ) -> dict[str, Any]:
        """
        Set the body array on a named feature.

        Part.tlb <feature>.SetBodyArray(
            MultiBodyCut VT_BOOL [in], NumberOfBodies VT_I4 [in],
            BodyArray SAFEARRAY(VT_DISPATCH)* [in])

        All three arguments are required; the earlier single-argument call left
        the body list in the MultiBodyCut slot.

        Args:
            feature_name: Name of the feature in the design tree
            body_indices: List of 0-based body indices from the Models collection
            multi_body_cut: Whether the feature cuts across multiple bodies

        Returns:
            Dict with status
        """
        try:
            feature, doc = self._find_feature(feature_name)
            if feature is None:
                return {"error": f"Feature '{feature_name}' not found"}

            # Resolve body references from Models collection
            models = doc.Models
            body_array = []
            for idx in body_indices:
                com_idx = idx + 1  # Convert 0-based to 1-based
                if com_idx < 1 or com_idx > models.Count:
                    return {"error": f"Invalid body index: {idx}. Models count: {models.Count}"}
                model = models.Item(com_idx)
                body_array.append(model.Body)

            feature.SetBodyArray(multi_body_cut, len(body_array), dispatch_array(body_array))

            return {
                "status": "updated",
                "feature_name": feature_name,
                "body_indices": body_indices,
                "body_count": len(body_array),
                "multi_body_cut": multi_body_cut,
            }
        except Exception as e:
            return error_result(e)

    # =================================================================
    # DIRECTION 1 TREATMENT (CROWN/DRAFT)
    # =================================================================

    def get_direction1_treatment(self, feature_name: str) -> dict[str, Any]:
        """
        Get Direction 1 treatment (crown/draft) from a feature.

        Returns treatment type, draft side/angle, crown type/side/curvature/radius/angle.

        Args:
            feature_name: Name of the feature

        Returns:
            Dict with treatment parameters
        """
        try:
            feature, doc = self._find_feature(feature_name)
            if feature is None:
                return {"error": f"Feature '{feature_name}' not found"}

            result = feature.GetDirection1Treatment()
            # Returns 8-element tuple:
            # (TreatmentType, DraftSide, DraftAngle, CrownType,
            #  CrownSide, CrownCurvatureSide, CrownRadiusOrOffset, CrownTakeOffAngle)
            info: dict[str, Any] = {"feature": feature_name}
            if isinstance(result, tuple) and len(result) >= 8:
                info["treatment_type"] = result[0]
                info["draft_side"] = result[1]
                info["draft_angle"] = result[2]
                info["crown_type"] = result[3]
                info["crown_side"] = result[4]
                info["crown_curvature_side"] = result[5]
                info["crown_radius_or_offset"] = result[6]
                info["crown_takeoff_angle"] = result[7]
            else:
                info["raw_result"] = str(result)

            return info
        except Exception as e:
            return error_result(e)

    def apply_direction1_treatment(
        self,
        feature_name: str,
        treatment_type: int = 0,
        draft_side: int = 0,
        draft_angle: float = 0.0,
        crown_type: int = 0,
        crown_side: int = 0,
        crown_curvature_side: int = 0,
        crown_radius_or_offset: float = 0.0,
        crown_takeoff_angle: float = 0.0,
    ) -> dict[str, Any]:
        """
        Apply Direction 1 treatment (crown/draft) to a feature.

        Args:
            feature_name: Name of the feature
            treatment_type: Treatment type constant
            draft_side: Draft side constant
            draft_angle: Draft angle in radians
            crown_type: Crown type constant
            crown_side: Crown side constant
            crown_curvature_side: Crown curvature side constant
            crown_radius_or_offset: Crown radius or offset in meters
            crown_takeoff_angle: Crown takeoff angle in radians

        Returns:
            Dict with status
        """
        try:
            feature, doc = self._find_feature(feature_name)
            if feature is None:
                return {"error": f"Feature '{feature_name}' not found"}

            feature.ApplyDirection1Treatment(
                treatment_type,
                draft_side,
                draft_angle,
                crown_type,
                crown_side,
                crown_curvature_side,
                crown_radius_or_offset,
                crown_takeoff_angle,
            )
            return {
                "status": "applied",
                "feature": feature_name,
                "treatment_type": treatment_type,
            }
        except Exception as e:
            return error_result(e)
