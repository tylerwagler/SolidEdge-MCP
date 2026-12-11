"""Reference plane creation operations."""

from typing import Any

from solidedge_mcp.backends.errors import error_result

from ..constants import (
    DirectionConstants,
    FaceQueryConstants,
    KeyPointTypeConstants,
    ReferenceElementConstants,
)
from ..logging import get_logger
from ._base import verify_collection_growth_on_creators

_logger = get_logger(__name__)


# Every creator here ends in a RefPlanes.Add*, and a plane is not a solid,
# so the face count that verifies_geometry watches never moves for them.
# The plane collection is what has to grow.
@verify_collection_growth_on_creators("RefPlanes")
class RefPlaneMixin:
    """Mixin providing reference plane creation methods."""

    def create_ref_plane_by_offset(
        self, parent_plane_index: int, distance: float, normal_side: str = "Normal"
    ) -> dict[str, Any]:
        """
        Create a reference plane parallel to an existing plane at an offset distance.

        Uses RefPlanes.AddParallelByDistance(ParentPlane, Distance, NormalSide).
        Useful for creating sketches at different heights/positions.

        Args:
            parent_plane_index: Index of parent plane (1=Top/XY, 2=Right/YZ, 3=Front/XZ,
                                or higher for user-created planes)
            distance: Offset distance in meters
            normal_side: 'Normal' (igRight=2) or 'Reverse' (igLeft=1)

        Returns:
            Dict with status and new plane index
        """
        try:
            doc = self.doc_manager.get_active_document()
            ref_planes = doc.RefPlanes

            if parent_plane_index < 1 or parent_plane_index > ref_planes.Count:
                return {
                    "error": f"Invalid plane index: {parent_plane_index}. Count: {ref_planes.Count}"
                }

            parent = ref_planes.Item(parent_plane_index)

            side_map = {
                "Normal": DirectionConstants.igRight,
                "Reverse": DirectionConstants.igLeft,
            }
            side_const = side_map.get(normal_side, DirectionConstants.igRight)

            ref_planes.AddParallelByDistance(parent, distance, side_const)

            return {
                "status": "created",
                "type": "reference_plane",
                "method": "parallel_by_distance",
                "parent_plane": parent_plane_index,
                "distance": distance,
                "normal_side": normal_side,
                "new_plane_index": ref_planes.Count,
            }
        except Exception as e:
            return error_result(e)

    def create_ref_plane_normal_at_distance(
        self, distance: float, curve_end: str = "End", pivot_plane_index: int = 2
    ) -> dict[str, Any]:
        """
        Create a reference plane normal to a curve at a specified distance from an endpoint.

        Full signature: AddNormalToCurveAtDistance(Curve, PlanePoint,
        OrientationPlaneOrPivot, PivotOrigin, Distance, [Local], [ParentCurve]).
        Requires an active sketch profile that defines the curve.

        Args:
            distance: Distance from the curve endpoint in meters
            curve_end: Which end to measure from - 'Start' or 'End'
            pivot_plane_index: 1-based index of the pivot reference plane (default: 2 = Front)

        Returns:
            Dict with status and new plane index
        """
        try:
            doc = self.doc_manager.get_active_document()
            profile = self.sketch_manager.get_active_sketch()

            if not profile:
                return {"error": "No active sketch profile. Create and close a sketch first."}

            ref_planes = doc.RefPlanes

            if pivot_plane_index < 1 or pivot_plane_index > ref_planes.Count:
                return {
                    "error": f"Invalid pivot_plane_index: {pivot_plane_index}. "
                    f"Document has {ref_planes.Count} reference planes."
                }
            pivot_plane = ref_planes.Item(pivot_plane_index)

            plane_point = (
                ReferenceElementConstants.igCurveEnd
                if curve_end == "End"
                else ReferenceElementConstants.igCurveStart
            )

            ref_planes.AddNormalToCurveAtDistance(
                profile,
                plane_point,
                pivot_plane,
                ReferenceElementConstants.igPivotStart,
                distance,
            )

            return {
                "status": "created",
                "type": "ref_plane_normal_at_distance",
                "distance": distance,
                "curve_end": curve_end,
                "new_plane_index": ref_planes.Count,
            }
        except Exception as e:
            return error_result(e)

    def create_ref_plane_normal_at_arc_ratio(
        self, ratio: float, curve_end: str = "End", pivot_plane_index: int = 2
    ) -> dict[str, Any]:
        """
        Create a reference plane normal to a curve at an arc-length ratio.

        Uses RefPlanes.AddNormalToCurveAtArcLengthRatio(pCurve, Ratio, bIgnoreNatural,
        NormalSide, PivotPlane, PivotEnd, [bFlip], [bOrient]).
        Ratio is 0.0 (start) to 1.0 (end) of the curve arc length.

        Args:
            ratio: Arc length ratio (0.0 to 1.0)
            curve_end: Which end is pivot - 'Start' or 'End'
            pivot_plane_index: 1-based index of the pivot reference plane (default: 2 = Front)

        Returns:
            Dict with status and new plane index
        """
        try:
            doc = self.doc_manager.get_active_document()
            profile = self.sketch_manager.get_active_sketch()

            if not profile:
                return {"error": "No active sketch profile. Create and close a sketch first."}

            if ratio < 0.0 or ratio > 1.0:
                return {"error": f"Ratio must be between 0.0 and 1.0, got {ratio}"}

            ref_planes = doc.RefPlanes
            pivot_plane = ref_planes.Item(pivot_plane_index)

            ignore_natural = curve_end == "End"
            normal_side = DirectionConstants.igRight
            # igPivotEnd is 4. This was 2, which is igNormalSide -- a side of
            # a plane, not an end of the pivot.
            pivot_end_const = ReferenceElementConstants.igPivotEnd

            ref_planes.AddNormalToCurveAtArcLengthRatio(
                profile, ratio, ignore_natural, normal_side, pivot_plane, pivot_end_const
            )

            return {
                "status": "created",
                "type": "ref_plane_normal_at_arc_ratio",
                "ratio": ratio,
                "curve_end": curve_end,
                "new_plane_index": ref_planes.Count,
            }
        except Exception as e:
            return error_result(e)

    def create_ref_plane_normal_at_distance_along(
        self, distance_along: float, curve_end: str = "End", pivot_plane_index: int = 2
    ) -> dict[str, Any]:
        """
        Create a reference plane normal to a curve at a distance along the curve.

        Uses RefPlanes.AddNormalToCurveAtDistanceAlongCurve(pCurve, DistAlong,
        bIgnoreNatural, NormalSide, PivotPlane, PivotEnd, [bFlip], [bOrient]).

        Args:
            distance_along: Distance along the curve in meters
            curve_end: Which end to measure from - 'Start' or 'End'
            pivot_plane_index: 1-based index of the pivot reference plane (default: 2 = Front)

        Returns:
            Dict with status and new plane index
        """
        try:
            doc = self.doc_manager.get_active_document()
            profile = self.sketch_manager.get_active_sketch()

            if not profile:
                return {"error": "No active sketch profile. Create and close a sketch first."}

            ref_planes = doc.RefPlanes
            pivot_plane = ref_planes.Item(pivot_plane_index)

            ignore_natural = curve_end == "End"
            normal_side = DirectionConstants.igRight
            # igPivotEnd is 4. This was 2, which is igNormalSide -- a side of
            # a plane, not an end of the pivot.
            pivot_end_const = ReferenceElementConstants.igPivotEnd

            ref_planes.AddNormalToCurveAtDistanceAlongCurve(
                profile, distance_along, ignore_natural, normal_side, pivot_plane, pivot_end_const
            )

            return {
                "status": "created",
                "type": "ref_plane_normal_at_distance_along",
                "distance_along": distance_along,
                "curve_end": curve_end,
                "new_plane_index": ref_planes.Count,
            }
        except Exception as e:
            return error_result(e)

    def create_ref_plane_parallel_by_tangent(
        self, parent_plane_index: int, face_index: int, normal_side: str = "Normal"
    ) -> dict[str, Any]:
        """
        Create a reference plane parallel to a parent plane and tangent to a face.

        Uses RefPlanes.AddParallelByTangent(pParentPlane, pFace, NormalSide,
        [bFlip], [bOrient], [orientSurface]).

        Args:
            parent_plane_index: 1-based index of the parent reference plane
            face_index: 0-based index of the face to be tangent to
            normal_side: 'Normal' (igRight=2) or 'Reverse' (igLeft=1)

        Returns:
            Dict with status and new plane index
        """
        try:
            doc = self.doc_manager.get_active_document()
            ref_planes = doc.RefPlanes

            if parent_plane_index < 1 or parent_plane_index > ref_planes.Count:
                return {
                    "error": "Invalid parent_plane_index: "
                    f"{parent_plane_index}. "
                    f"Count: {ref_planes.Count}"
                }

            models = doc.Models
            if models.Count == 0:
                return {"error": "No base feature exists."}

            model = models.Item(1)
            body = model.Body
            faces = body.Faces(FaceQueryConstants.igQueryAll)

            if face_index < 0 or face_index >= faces.Count:
                return {"error": f"Invalid face_index: {face_index}. Body has {faces.Count} faces."}

            parent_plane = ref_planes.Item(parent_plane_index)
            face = faces.Item(face_index + 1)

            side_map = {
                "Normal": DirectionConstants.igRight,
                "Reverse": DirectionConstants.igLeft,
            }
            side_const = side_map.get(normal_side, DirectionConstants.igRight)

            ref_planes.AddParallelByTangent(parent_plane, face, side_const)

            return {
                "status": "created",
                "type": "ref_plane_parallel_by_tangent",
                "parent_plane_index": parent_plane_index,
                "face_index": face_index,
                "normal_side": normal_side,
                "new_plane_index": ref_planes.Count,
            }
        except Exception as e:
            return error_result(e)

    def create_ref_plane_normal_to_curve(
        self, curve_end: str = "End", pivot_plane_index: int = 2
    ) -> dict[str, Any]:
        """
        Create a reference plane normal (perpendicular) to a curve at its endpoint.

        Useful for creating sweep cross-section sketches perpendicular to a path.
        Requires an active sketch profile that defines the curve.

        Args:
            curve_end: Which end of the curve to place the plane at - 'Start' or 'End'
            pivot_plane_index: 1-based index of the pivot reference plane (default: 2 = Front)

        Returns:
            Dict with status and new plane index
        """
        try:
            doc = self.doc_manager.get_active_document()
            profile = self.sketch_manager.get_active_sketch()

            if not profile:
                return {"error": "No active sketch profile. Create and close a sketch first."}

            ref_planes = doc.RefPlanes
            pivot_plane = ref_planes.Item(pivot_plane_index)

            # igCurveStart is 14 and igCurveEnd is 15. These were 1 and 2,
            # which are igReverseNormalSide and igNormalSide -- sides of a
            # plane, not ends of a curve, so the call answered E_FAIL.
            curve_end_const = (
                ReferenceElementConstants.igCurveEnd
                if curve_end == "End"
                else ReferenceElementConstants.igCurveStart
            )
            # igPivotEnd = 2
            # igPivotEnd is 4. This was 2, which is igNormalSide -- a side of
            # a plane, not an end of the pivot.
            pivot_end_const = ReferenceElementConstants.igPivotEnd

            ref_planes.AddNormalToCurve(
                profile, curve_end_const, pivot_plane, pivot_end_const, True
            )

            new_index = ref_planes.Count

            return {
                "status": "created",
                "type": "ref_plane_normal_to_curve",
                "curve_end": curve_end,
                "pivot_plane_index": pivot_plane_index,
                "new_plane_index": new_index,
            }
        except Exception as e:
            return error_result(e)

    def create_ref_plane_by_angle(
        self, parent_plane_index: int, angle: float, normal_side: str = "Normal"
    ) -> dict[str, Any]:
        """
        Create a reference plane at an angle to an existing plane.

        NOT AVAILABLE via COM automation. The real signature is
        AddAngularByAngle(ParentPlane, Angle, NormalSide, Pivot, PivotOrigin,
        [Local]). Pivot is the linear element the new plane rotates about (an
        edge or reference axis, with PivotOrigin naming its start or end), and
        that is a user selection this server cannot make. Guessing a pivot would
        put the plane at the wrong place, so the call is never made.

        Args:
            parent_plane_index: Index of parent plane (1=Top/XY, 2=Right/YZ, 3=Front/XZ)
            angle: Angle in degrees from the parent plane
            normal_side: 'Normal' (igRight=2) or 'Reverse' (igLeft=1)

        Returns:
            Dict with an unsupported error
        """
        return {
            "error": (
                "Angular reference planes are not available through this server: "
                "RefPlanes.AddAngularByAngle needs a Pivot linear element (an "
                "edge or reference axis) to rotate about, which cannot be "
                "selected here. Use create_ref_plane(method='by_offset') or "
                "create the angled plane in the Solid Edge UI."
            ),
            "unsupported": True,
            "type": "reference_plane",
            "method": "angular_by_angle",
            "parent_plane": parent_plane_index,
            "angle_degrees": angle,
            "normal_side": normal_side,
        }

    def create_ref_plane_by_3_points(
        self,
        x1: float,
        y1: float,
        z1: float,
        x2: float,
        y2: float,
        z2: float,
        x3: float,
        y3: float,
        z3: float,
    ) -> dict[str, Any]:
        """
        Create a reference plane through 3 points in space.

        NOT AVAILABLE via COM automation. AddBy3Points does not take nine
        coordinates: its real signature is (NumEdges, EdgeSet,
        KeyPointTypeConstants, [Local]), so the plane is built through three
        keypoints of existing edges rather than through free XYZ points. This
        server has no way to turn coordinates into those edge keypoints, so the
        call is never made.

        Args:
            x1, y1, z1: First point coordinates (meters)
            x2, y2, z2: Second point coordinates (meters)
            x3, y3, z3: Third point coordinates (meters)

        Returns:
            Dict with an unsupported error
        """
        return {
            "error": (
                "A reference plane through three free points is not available "
                "through this server: RefPlanes.AddBy3Points(NumEdges, EdgeSet, "
                "KeyPointTypeConstants) builds the plane from keypoints of "
                "existing edges, not from XYZ coordinates. Use "
                "create_ref_plane(method='by_offset') or place the plane in the "
                "Solid Edge UI."
            ),
            "unsupported": True,
            "type": "reference_plane",
            "method": "by_3_points",
            "point1": [x1, y1, z1],
            "point2": [x2, y2, z2],
            "point3": [x3, y3, z3],
        }

    def create_ref_plane_midplane(self, plane1_index: int, plane2_index: int) -> dict[str, Any]:
        """
        Create a reference plane midway between two existing parallel planes.

        Type library: there is no RefPlanes.AddMidPlane -- none of the
        RefPlanes Add* methods builds a mid-plane. The mid-plane is
        therefore computed and placed with the real
        RefPlanes.AddParallelByDistance(ParentPlane, Distance, NormalSide,
        [Pivot], [PivotOrigin], [Local], [FlipNormal]): each plane's own
        GetRootPoint()/GetNormal() give the signed spacing along plane1's
        normal, and the new plane goes parallel to plane1 at half of it,
        on the side facing plane2.

        Args:
            plane1_index: Index of first plane (1=Top/XY, 2=Right/YZ, 3=Front/XZ)
            plane2_index: Index of second plane

        Returns:
            Dict with status, new plane index and the computed offset
        """
        try:
            doc = self.doc_manager.get_active_document()
            ref_planes = doc.RefPlanes

            if plane1_index < 1 or plane1_index > ref_planes.Count:
                return {"error": f"Invalid plane1 index: {plane1_index}. Count: {ref_planes.Count}"}
            if plane2_index < 1 or plane2_index > ref_planes.Count:
                return {"error": f"Invalid plane2 index: {plane2_index}. Count: {ref_planes.Count}"}

            plane1 = ref_planes.Item(plane1_index)
            plane2 = ref_planes.Item(plane2_index)

            def _xyz(res: Any) -> list[float]:
                # win32com hands a ByRef Double() back either as the array or
                # wrapped in the tuple of byref returns, depending on shape.
                if isinstance(res, tuple):
                    res = res[-1]
                return [float(v) for v in res[:3]]

            p1 = _xyz(plane1.GetRootPoint())
            p2 = _xyz(plane2.GetRootPoint())
            n1 = _xyz(plane1.GetNormal())
            n2 = _xyz(plane2.GetNormal())

            # A mid-plane only exists between parallel planes: |n1 . n2| ~ 1.
            dot_n = sum(a * b for a, b in zip(n1, n2))
            if abs(abs(dot_n) - 1.0) > 1e-6:
                return {
                    "error": (
                        f"Plane {plane1_index} and plane {plane2_index} are not "
                        "parallel, so no mid-plane exists between them."
                    )
                }

            # Signed spacing of plane2's root point along plane1's normal.
            spacing = sum((b - a) * n for a, b, n in zip(p1, p2, n1))
            if abs(spacing) < 1e-12:
                return {
                    "error": (
                        f"Plane {plane1_index} and plane {plane2_index} are "
                        "coincident, so there is no mid-plane to create."
                    )
                }

            distance = abs(spacing) / 2.0
            side_const = (
                ReferenceElementConstants.igNormalSide
                if spacing > 0
                else ReferenceElementConstants.igReverseNormalSide
            )

            ref_planes.AddParallelByDistance(plane1, distance, side_const)

            return {
                "status": "created",
                "type": "reference_plane",
                "method": "mid_plane",
                "implementation": "AddParallelByDistance (half spacing; no AddMidPlane in the type library)",
                "plane1_index": plane1_index,
                "plane2_index": plane2_index,
                "spacing": abs(spacing),
                "offset_distance": distance,
                "normal_side": "Normal" if spacing > 0 else "Reverse",
                "new_plane_index": ref_planes.Count,
            }
        except Exception as e:
            return error_result(e)

    def create_ref_plane_normal_at_keypoint(
        self, keypoint_type: str = "End", pivot_plane_index: int = 2
    ) -> dict[str, Any]:
        """
        Create a reference plane normal to a curve at a keypoint (start or end).

        Uses RefPlanes.AddNormalToCurveAtKeyPoint(Curve, OrientationPlane, KeyPoint,
        KeyPointTypeConstant, XAxisRotation, normalOrientation, selectedCurveEnd).
        Requires an active sketch profile that defines the curve.

        Args:
            keypoint_type: 'Start' or 'End' of the curve
            pivot_plane_index: 1-based index of the orientation reference plane (default: 2 = Front)

        Returns:
            Dict with status and new plane index
        """
        try:
            doc = self.doc_manager.get_active_document()
            profile = self.sketch_manager.get_active_sketch()

            if not profile:
                return {"error": "No active sketch profile. Create and close a sketch first."}

            ref_planes = doc.RefPlanes

            if pivot_plane_index < 1 or pivot_plane_index > ref_planes.Count:
                return {
                    "error": f"Invalid pivot_plane_index: {pivot_plane_index}. "
                    f"Count: {ref_planes.Count}"
                }

            orientation_plane = ref_planes.Item(pivot_plane_index)

            # KeyPointTypeConstant: igKeyPointStart=1, igKeyPointEnd=2
            kp_const = (
                KeyPointTypeConstants.igKeyPointStart
                if keypoint_type == "Start"
                else KeyPointTypeConstants.igKeyPointEnd
            )

            # selectedCurveEnd: igCurveStart=14, igCurveEnd=15
            curve_end_const = (
                ReferenceElementConstants.igCurveStart
                if keypoint_type == "Start"
                else ReferenceElementConstants.igCurveEnd
            )

            ref_planes.AddNormalToCurveAtKeyPoint(
                profile,  # Curve
                orientation_plane,  # OrientationPlane
                profile,  # KeyPoint (same as curve for endpoint)
                kp_const,  # KeyPointTypeConstant
                0.0,  # XAxisRotation
                ReferenceElementConstants.igNormalSide,  # normalOrientation
                curve_end_const,  # selectedCurveEnd
            )

            return {
                "status": "created",
                "type": "ref_plane_normal_at_keypoint",
                "keypoint_type": keypoint_type,
                "pivot_plane_index": pivot_plane_index,
                "new_plane_index": ref_planes.Count,
            }
        except Exception as e:
            return error_result(e)

    def create_ref_plane_tangent_cylinder_angle(
        self, face_index: int, angle: float, parent_plane_index: int = 1
    ) -> dict[str, Any]:
        """
        Create a reference plane tangent to a cylindrical or conical face at an angle.

        Uses RefPlanes.AddTangentToCylinderOrConeAtAngle(Face, ParentPlane,
        AngleOfRotation, XAxisAngle, ExtentSide, normalOrientation).

        Args:
            face_index: 0-based index of the cylindrical/conical face
            angle: Angle of rotation in degrees
            parent_plane_index: 1-based index of the parent reference plane (default: 1 = Top)

        Returns:
            Dict with status and new plane index
        """
        try:
            import math

            doc = self.doc_manager.get_active_document()
            ref_planes = doc.RefPlanes

            if parent_plane_index < 1 or parent_plane_index > ref_planes.Count:
                return {
                    "error": f"Invalid parent_plane_index: {parent_plane_index}. "
                    f"Count: {ref_planes.Count}"
                }

            models = doc.Models
            if models.Count == 0:
                return {"error": "No base feature exists. Create a feature first."}

            model = models.Item(1)
            body = model.Body
            faces = body.Faces(FaceQueryConstants.igQueryAll)

            if face_index < 0 or face_index >= faces.Count:
                return {"error": f"Invalid face_index: {face_index}. Body has {faces.Count} faces."}

            face = faces.Item(face_index + 1)
            parent_plane = ref_planes.Item(parent_plane_index)

            angle_rad = math.radians(angle)

            ref_planes.AddTangentToCylinderOrConeAtAngle(
                face,  # Face
                parent_plane,  # ParentPlane
                angle_rad,  # AngleOfRotation
                0.0,  # XAxisAngle
                DirectionConstants.igRight,  # ExtentSide
                ReferenceElementConstants.igNormalSide,  # normalOrientation
            )

            return {
                "status": "created",
                "type": "ref_plane_tangent_cylinder_angle",
                "face_index": face_index,
                "angle_degrees": angle,
                "parent_plane_index": parent_plane_index,
                "new_plane_index": ref_planes.Count,
            }
        except Exception as e:
            return error_result(e)

    def create_ref_plane_tangent_cylinder_keypoint(
        self, face_index: int, keypoint_type: str = "End", parent_plane_index: int = 1
    ) -> dict[str, Any]:
        """
        Create a reference plane tangent to a cylindrical or conical face at a keypoint.

        Uses RefPlanes.AddTangentToCylinderOrConeAtKeyPoint(Face, ParentPlane,
        KeyPoint, KeyPointTypeConstant, XAxisAngle, ExtentSide, normalOrientation).

        Args:
            face_index: 0-based index of the cylindrical/conical face
            keypoint_type: 'Start' or 'End' keypoint on the face
            parent_plane_index: 1-based index of the parent reference plane (default: 1 = Top)

        Returns:
            Dict with status and new plane index
        """
        try:
            doc = self.doc_manager.get_active_document()
            ref_planes = doc.RefPlanes

            if parent_plane_index < 1 or parent_plane_index > ref_planes.Count:
                return {
                    "error": f"Invalid parent_plane_index: {parent_plane_index}. "
                    f"Count: {ref_planes.Count}"
                }

            models = doc.Models
            if models.Count == 0:
                return {"error": "No base feature exists. Create a feature first."}

            model = models.Item(1)
            body = model.Body
            faces = body.Faces(FaceQueryConstants.igQueryAll)

            if face_index < 0 or face_index >= faces.Count:
                return {"error": f"Invalid face_index: {face_index}. Body has {faces.Count} faces."}

            face = faces.Item(face_index + 1)
            parent_plane = ref_planes.Item(parent_plane_index)

            kp_const = (
                KeyPointTypeConstants.igKeyPointStart
                if keypoint_type == "Start"
                else KeyPointTypeConstants.igKeyPointEnd
            )

            ref_planes.AddTangentToCylinderOrConeAtKeyPoint(
                face,  # Face
                parent_plane,  # ParentPlane
                face,  # KeyPoint (use face itself as keypoint reference)
                kp_const,  # KeyPointTypeConstant
                0.0,  # XAxisAngle
                DirectionConstants.igRight,  # ExtentSide
                ReferenceElementConstants.igNormalSide,  # normalOrientation
            )

            return {
                "status": "created",
                "type": "ref_plane_tangent_cylinder_keypoint",
                "face_index": face_index,
                "keypoint_type": keypoint_type,
                "parent_plane_index": parent_plane_index,
                "new_plane_index": ref_planes.Count,
            }
        except Exception as e:
            return error_result(e)

    def create_ref_plane_tangent_surface_keypoint(
        self, face_index: int, keypoint_type: str = "End", parent_plane_index: int = 1
    ) -> dict[str, Any]:
        """
        Create a reference plane tangent to a curved surface at a keypoint.

        Uses RefPlanes.AddTangentToCurvedSurfaceAtKeyPoint(Face, ParentPlane,
        KeyPoint, KeyPointTypeConstant, XAxisAngle, normalOrientation).

        Args:
            face_index: 0-based index of the curved surface face
            keypoint_type: 'Start' or 'End' keypoint on the face
            parent_plane_index: 1-based index of the parent reference plane (default: 1 = Top)

        Returns:
            Dict with status and new plane index
        """
        try:
            doc = self.doc_manager.get_active_document()
            ref_planes = doc.RefPlanes

            if parent_plane_index < 1 or parent_plane_index > ref_planes.Count:
                return {
                    "error": f"Invalid parent_plane_index: {parent_plane_index}. "
                    f"Count: {ref_planes.Count}"
                }

            models = doc.Models
            if models.Count == 0:
                return {"error": "No base feature exists. Create a feature first."}

            model = models.Item(1)
            body = model.Body
            faces = body.Faces(FaceQueryConstants.igQueryAll)

            if face_index < 0 or face_index >= faces.Count:
                return {"error": f"Invalid face_index: {face_index}. Body has {faces.Count} faces."}

            face = faces.Item(face_index + 1)
            parent_plane = ref_planes.Item(parent_plane_index)

            kp_const = (
                KeyPointTypeConstants.igKeyPointStart
                if keypoint_type == "Start"
                else KeyPointTypeConstants.igKeyPointEnd
            )

            ref_planes.AddTangentToCurvedSurfaceAtKeyPoint(
                face,  # Face
                parent_plane,  # ParentPlane
                face,  # KeyPoint (use face itself as keypoint reference)
                kp_const,  # KeyPointTypeConstant
                0.0,  # XAxisAngle
                ReferenceElementConstants.igNormalSide,  # normalOrientation
            )

            return {
                "status": "created",
                "type": "ref_plane_tangent_surface_keypoint",
                "face_index": face_index,
                "keypoint_type": keypoint_type,
                "parent_plane_index": parent_plane_index,
                "new_plane_index": ref_planes.Count,
            }
        except Exception as e:
            return error_result(e)

    def create_ref_plane_normal_at_distance_v2(
        self,
        curve_edge_index: int,
        orientation_plane_index: int,
        distance: float,
        normal_side: int = 2,
    ) -> dict[str, Any]:
        """
        Create a reference plane normal to a curve at a distance from the curve.

        Full signature: AddNormalToCurveAtDistance(Curve, PlanePoint,
        OrientationPlaneOrPivot, PivotOrigin, Distance, [Local], [ParentCurve]).
        There is no NormalSide argument, so normal_side is echoed back but not
        passed to COM.

        Args:
            curve_edge_index: 0-based edge index on the body to use as curve
            orientation_plane_index: 1-based index of the orientation reference plane
            distance: Distance from curve endpoint in meters
            normal_side: Kept for backwards compatibility; not used by this call

        Returns:
            Dict with status and new plane index
        """
        try:
            doc = self.doc_manager.get_active_document()
            models = doc.Models
            if models.Count == 0:
                return {"error": "No base feature exists. Create a base feature first."}

            model = models.Item(1)
            body = model.Body
            edges = body.Edges(FaceQueryConstants.igQueryAll)

            if curve_edge_index < 0 or curve_edge_index >= edges.Count:
                return {
                    "error": f"Invalid curve_edge_index: {curve_edge_index}. "
                    f"Edge count: {edges.Count}"
                }

            ref_planes = doc.RefPlanes
            curve = edges.Item(curve_edge_index + 1)
            orient_plane = ref_planes.Item(orientation_plane_index)

            ref_planes.AddNormalToCurveAtDistance(
                curve,
                ReferenceElementConstants.igCurveEnd,
                orient_plane,
                ReferenceElementConstants.igPivotStart,
                distance,
            )

            return {
                "status": "created",
                "type": "ref_plane_normal_at_distance_v2",
                "curve_edge_index": curve_edge_index,
                "distance": distance,
                "normal_side": normal_side,
                "new_plane_index": ref_planes.Count,
            }
        except Exception as e:
            return error_result(e)

    def create_ref_plane_normal_at_arc_ratio_v2(
        self,
        curve_edge_index: int,
        orientation_plane_index: int,
        ratio: float,
        normal_side: int = 2,
    ) -> dict[str, Any]:
        """
        Create a reference plane normal to a curve at an arc-length ratio.

        Full signature: AddNormalToCurveAtArcLengthRatio(Curve, OrientationPlane,
        ArcLengthRatio, XAxisRotation, normalOrientation, arcLengthRatioOrigin,
        [Local], [ParentCurve]). XAxisRotation is passed as 0.0.

        Args:
            curve_edge_index: 0-based edge index on the body to use as curve
            orientation_plane_index: 1-based index of the orientation reference plane
            ratio: Arc length ratio (0.0 to 1.0)
            normal_side: Normal orientation (1=igLeft, 2=igRight)

        Returns:
            Dict with status and new plane index
        """
        try:
            if ratio < 0.0 or ratio > 1.0:
                return {"error": f"Ratio must be between 0.0 and 1.0, got {ratio}"}

            doc = self.doc_manager.get_active_document()
            models = doc.Models
            if models.Count == 0:
                return {"error": "No base feature exists. Create a base feature first."}

            model = models.Item(1)
            body = model.Body
            edges = body.Edges(FaceQueryConstants.igQueryAll)

            if curve_edge_index < 0 or curve_edge_index >= edges.Count:
                return {
                    "error": f"Invalid curve_edge_index: {curve_edge_index}. "
                    f"Edge count: {edges.Count}"
                }

            ref_planes = doc.RefPlanes
            curve = edges.Item(curve_edge_index + 1)
            orient_plane = ref_planes.Item(orientation_plane_index)

            ref_planes.AddNormalToCurveAtArcLengthRatio(
                curve,
                orient_plane,
                ratio,
                0.0,
                normal_side,
                ReferenceElementConstants.igCurveEnd,
            )

            return {
                "status": "created",
                "type": "ref_plane_normal_at_arc_ratio_v2",
                "curve_edge_index": curve_edge_index,
                "ratio": ratio,
                "new_plane_index": ref_planes.Count,
            }
        except Exception as e:
            return error_result(e)

    def create_ref_plane_normal_at_distance_along_v2(
        self,
        curve_edge_index: int,
        orientation_plane_index: int,
        distance: float,
        normal_side: int = 2,
    ) -> dict[str, Any]:
        """
        Create a reference plane normal to a curve at a distance along the curve.

        Full signature: AddNormalToCurveAtDistanceAlongCurve(Curve,
        OrientationPlane, Distance, XAxisRotation, normalOrientation,
        distanceOrigin, [Local], [ParentCurve]). XAxisRotation is passed as 0.0.

        Args:
            curve_edge_index: 0-based edge index on the body to use as curve
            orientation_plane_index: 1-based index of the orientation reference plane
            distance: Distance along the curve in meters
            normal_side: Normal orientation (1=igLeft, 2=igRight)

        Returns:
            Dict with status and new plane index
        """
        try:
            doc = self.doc_manager.get_active_document()
            models = doc.Models
            if models.Count == 0:
                return {"error": "No base feature exists. Create a base feature first."}

            model = models.Item(1)
            body = model.Body
            edges = body.Edges(FaceQueryConstants.igQueryAll)

            if curve_edge_index < 0 or curve_edge_index >= edges.Count:
                return {
                    "error": f"Invalid curve_edge_index: {curve_edge_index}. "
                    f"Edge count: {edges.Count}"
                }

            ref_planes = doc.RefPlanes
            curve = edges.Item(curve_edge_index + 1)
            orient_plane = ref_planes.Item(orientation_plane_index)

            ref_planes.AddNormalToCurveAtDistanceAlongCurve(
                curve,
                orient_plane,
                distance,
                0.0,
                normal_side,
                ReferenceElementConstants.igCurveEnd,
            )

            return {
                "status": "created",
                "type": "ref_plane_normal_at_distance_along_v2",
                "curve_edge_index": curve_edge_index,
                "distance": distance,
                "new_plane_index": ref_planes.Count,
            }
        except Exception as e:
            return error_result(e)

    def create_ref_plane_tangent_parallel(
        self,
        face_index: int,
        parent_plane_index: int,
        normal_side: int = 2,
    ) -> dict[str, Any]:
        """
        Create a reference plane parallel to parent and tangent to a curved surface.

        Uses RefPlanes.AddParallelByTangent(Surface, ParentPlane, NormalSide).

        Args:
            face_index: 0-based face index of the curved surface
            parent_plane_index: 1-based index of the parent reference plane
            normal_side: Normal orientation (1=igLeft, 2=igRight)

        Returns:
            Dict with status and new plane index
        """
        try:
            doc = self.doc_manager.get_active_document()
            ref_planes = doc.RefPlanes

            if parent_plane_index < 1 or parent_plane_index > ref_planes.Count:
                return {
                    "error": f"Invalid parent_plane_index: {parent_plane_index}. "
                    f"Count: {ref_planes.Count}"
                }

            models = doc.Models
            if models.Count == 0:
                return {"error": "No base feature exists."}

            model = models.Item(1)
            body = model.Body
            faces = body.Faces(FaceQueryConstants.igQueryAll)

            if face_index < 0 or face_index >= faces.Count:
                return {"error": f"Invalid face_index: {face_index}. Body has {faces.Count} faces."}

            parent_plane = ref_planes.Item(parent_plane_index)
            face = faces.Item(face_index + 1)

            ref_planes.AddParallelByTangent(face, parent_plane, normal_side)

            return {
                "status": "created",
                "type": "ref_plane_tangent_parallel",
                "face_index": face_index,
                "parent_plane_index": parent_plane_index,
                "new_plane_index": ref_planes.Count,
            }
        except Exception as e:
            return error_result(e)
