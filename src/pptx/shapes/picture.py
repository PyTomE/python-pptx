"""Shapes based on the `p:pic` element, including Picture and Movie."""

from __future__ import annotations

from typing import TYPE_CHECKING, cast

from pptx.dml.line import LineFormat
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE, PP_MEDIA_TYPE
from pptx.shapes.base import BaseShape
from pptx.shared import ParentedElementProxy
from pptx.util import lazyproperty

if TYPE_CHECKING:
    from pptx.oxml.shapes.picture import CT_Picture
    from pptx.oxml.shapes.shared import CT_LineProperties
    from pptx.oxml.slide import CT_Slide, CT_TLMediaNodeVideo
    from pptx.types import ProvidesPart


class _BasePicture(BaseShape):
    """Base class for shapes based on a `p:pic` element."""

    def __init__(self, pic: CT_Picture, parent: ProvidesPart):
        super(_BasePicture, self).__init__(pic, parent)
        self._pic = pic

    @property
    def crop_bottom(self) -> float:
        """|float| representing relative portion cropped from shape bottom.

        Read/write. 1.0 represents 100%. For example, 25% is represented by 0.25. Negative values
        are valid as are values greater than 1.0.
        """
        return self._pic.srcRect_b

    @crop_bottom.setter
    def crop_bottom(self, value: float):
        self._pic.srcRect_b = value

    @property
    def crop_left(self) -> float:
        """|float| representing relative portion cropped from left of shape.

        Read/write. 1.0 represents 100%. A negative value extends the side beyond the image
        boundary.
        """
        return self._pic.srcRect_l

    @crop_left.setter
    def crop_left(self, value: float):
        self._pic.srcRect_l = value

    @property
    def crop_right(self) -> float:
        """|float| representing relative portion cropped from right of shape.

        Read/write. 1.0 represents 100%.
        """
        return self._pic.srcRect_r

    @crop_right.setter
    def crop_right(self, value: float):
        self._pic.srcRect_r = value

    @property
    def crop_top(self) -> float:
        """|float| representing relative portion cropped from shape top.

        Read/write. 1.0 represents 100%.
        """
        return self._pic.srcRect_t

    @crop_top.setter
    def crop_top(self, value: float):
        self._pic.srcRect_t = value

    def get_or_add_ln(self):
        """Return the `a:ln` element for this `p:pic`-based image.

        The `a:ln` element contains the line format properties XML.
        """
        return self._pic.get_or_add_ln()

    @lazyproperty
    def line(self) -> LineFormat:
        """Provides access to properties of the picture outline, such as its color and width."""
        return LineFormat(self)

    @property
    def ln(self) -> CT_LineProperties | None:
        """The `a:ln` element for this `p:pic`.

        Contains the line format properties such as line color and width. |None| if no `a:ln`
        element is present.
        """
        return self._pic.ln


class Movie(_BasePicture):
    """A movie shape, one that places a video on a slide.

    Like |Picture|, a movie shape is based on the `p:pic` element. A movie is composed of a video
    and a *poster frame*, the placeholder image that represents the video before it is played.
    """

    @property
    def full_screen(self) -> bool:
        """|True| when the movie plays full screen. Read/write, default |False|."""
        video = self._video
        return False if video is None else video.fullScrn

    @full_screen.setter
    def full_screen(self, value: bool):
        self._get_or_add_video().fullScrn = value

    @property
    def hide_when_not_playing(self) -> bool:
        """|True| when the movie is hidden except while it plays. Read/write, default |False|.

        The "Hide While Not Playing" option of PowerPoint's Playback tab.
        """
        video = self._video
        return False if video is None else not video.cMediaNode.showWhenStopped

    @hide_when_not_playing.setter
    def hide_when_not_playing(self, value: bool):
        self._get_or_add_video().cMediaNode.showWhenStopped = not value

    @property
    def loop(self) -> bool:
        """|True| when the movie repeats until stopped. Read/write, default |False|.

        The "Loop until Stopped" option of PowerPoint's Playback tab.
        """
        video = self._video
        return False if video is None else video.cMediaNode.cTn.repeatCount == "indefinite"

    @loop.setter
    def loop(self, value: bool):
        self._get_or_add_video().cMediaNode.cTn.repeatCount = "indefinite" if value else None

    @lazyproperty
    def media_format(self) -> _MediaFormat:
        """The |_MediaFormat| object for this movie.

        The |_MediaFormat| object provides access to formatting properties for the movie.
        """
        return _MediaFormat(self._pic, self)

    @property
    def media_type(self) -> PP_MEDIA_TYPE:
        """Member of :ref:`PpMediaType` describing this shape.

        The return value is unconditionally `PP_MEDIA_TYPE.MOVIE` in this case.
        """
        return PP_MEDIA_TYPE.MOVIE

    @property
    def muted(self) -> bool:
        """|True| when the movie plays without sound. Read/write, default |False|."""
        video = self._video
        return False if video is None else video.cMediaNode.mute

    @muted.setter
    def muted(self, value: bool):
        self._get_or_add_video().cMediaNode.mute = value

    @property
    def start_automatically(self) -> bool:
        """|True| when the movie starts by itself when its slide appears. Read/write.

        The "Start: Automatically" option of PowerPoint's Playback tab. It is not an attribute but
        an effect in the slide's main sequence, which is added when this is set |True| (together
        with the main sequence itself, if the slide has none) and removed when it is set |False|.
        An effect that starts the movie *on click* does not count, and is left alone.
        """
        return bool(self._slide_elm.autoplay_effects(self._pic.shape_id))

    @start_automatically.setter
    def start_automatically(self, value: bool):
        slide = self._slide_elm
        if value:
            if not slide.autoplay_effects(self._pic.shape_id):
                self._get_or_add_video()  # ---the effect plays what the video node controls---
                slide.get_or_add_childTnLst().add_autoplay(self._pic.shape_id)
            return
        slide.remove_autoplay(self._pic.shape_id)

    @property
    def poster_frame(self):
        """Return |Image| object containing poster frame for this movie.

        Returns |None| if this movie has no poster frame (uncommon).
        """
        slide_part, rId = self.part, self._pic.blip_rId
        if rId is None:
            return None
        return slide_part.get_image(rId)

    @property
    def shape_type(self) -> MSO_SHAPE_TYPE:
        """Return member of :ref:`MsoShapeType` describing this shape.

        The return value is unconditionally `MSO_SHAPE_TYPE.MEDIA` in this
        case.
        """
        return MSO_SHAPE_TYPE.MEDIA

    @property
    def volume(self) -> float:
        """Playback volume as a float between 0.0 (silent) and 1.0 (full). Read/write.

        A movie added by `add_movie()` starts at 0.8. Assigning a value outside 0.0 to 1.0 raises
        `ValueError`.
        """
        video = self._video
        return 0.5 if video is None else video.cMediaNode.vol

    @volume.setter
    def volume(self, value: float):
        self._get_or_add_video().cMediaNode.vol = value

    def _get_or_add_video(self) -> CT_TLMediaNodeVideo:
        """The `p:video` timing element of this movie, added to the slide when it has none."""
        slide = self._slide_elm
        video = slide.get_video(self._pic.shape_id)
        if video is None:
            slide.get_or_add_childTnLst().add_video(self._pic.shape_id)
            video = cast("CT_TLMediaNodeVideo", slide.get_video(self._pic.shape_id))
        return video

    @property
    def _slide_elm(self) -> CT_Slide:
        """The `p:sld` root element this movie lives in."""
        return cast("CT_Slide", self._pic.xpath("/p:sld")[0])

    @property
    def _video(self) -> CT_TLMediaNodeVideo | None:
        """The `p:video` timing element of this movie, `None` when it has none."""
        return self._slide_elm.get_video(self._pic.shape_id)


class Picture(_BasePicture):
    """A picture shape, one that places an image on a slide.

    Based on the `p:pic` element.
    """

    @property
    def auto_shape_type(self) -> MSO_SHAPE | None:
        """Member of MSO_SHAPE indicating masking shape.

        A picture can be masked by any of the so-called "auto-shapes" available in PowerPoint,
        such as an ellipse or triangle. When a picture is masked by a shape, the shape assumes the
        same dimensions as the picture and the portion of the picture outside the shape boundaries
        does not appear. Note the default value for a newly-inserted picture is
        `MSO_AUTO_SHAPE_TYPE.RECTANGLE`, which performs no cropping because the extents of the
        rectangle exactly correspond to the extents of the picture.

        The available shapes correspond to the members of :ref:`MsoAutoShapeType`.

        The return value can also be |None|, indicating the picture either has no geometry (not
        expected) or has custom geometry, like a freeform shape. A picture with no geometry will
        have no visible representation on the slide, although it can be selected. This is because
        without geometry, there is no "inside-the-shape" for it to appear in.
        """
        prstGeom = self._pic.spPr.prstGeom
        if prstGeom is None:  # ---generally means cropped with freeform---
            return None
        return prstGeom.prst

    @auto_shape_type.setter
    def auto_shape_type(self, member: MSO_SHAPE):
        MSO_SHAPE.validate(member)
        spPr = self._pic.spPr
        prstGeom = spPr.prstGeom
        if prstGeom is None:
            spPr._remove_custGeom()  # pyright: ignore[reportPrivateUsage]
            prstGeom = spPr._add_prstGeom()  # pyright: ignore[reportPrivateUsage]
        prstGeom.prst = member

    @property
    def image(self):
        """The |Image| object for this picture.

        Provides access to the properties and bytes of the image in this picture shape.
        """
        slide_part, rId = self.part, self._pic.blip_rId
        if rId is None:
            raise ValueError("no embedded image")
        return slide_part.get_image(rId)

    @property
    def shape_type(self) -> MSO_SHAPE_TYPE:
        """Unconditionally `MSO_SHAPE_TYPE.PICTURE` in this case."""
        return MSO_SHAPE_TYPE.PICTURE


class _MediaFormat(ParentedElementProxy):
    """Provides access to formatting properties for a Media object.

    Media format properties are things like start point, volume, and
    compression type.
    """
