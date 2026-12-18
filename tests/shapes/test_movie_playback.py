"""Unit tests for the playback options of `pptx.shapes.picture.Movie`."""

from __future__ import annotations

import io
from typing import TYPE_CHECKING

import pytest

from pptx import Presentation
from pptx.util import Inches

if TYPE_CHECKING:
    from pptx.shapes.picture import Movie

@pytest.fixture
def slide():
    prs = Presentation()
    return prs.slides.add_slide(prs.slide_layouts[6])


def add_movie(slide, **kwargs) -> Movie:
    return slide.shapes.add_movie(
        io.BytesIO(b"video"), 0, 0, Inches(2), Inches(2), mime_type="video/mp4", **kwargs
    )


def slide_xpath(slide, expression: str):
    """Result of `expression` on the slide's XML."""
    return slide._element.xpath(expression)  # pyright: ignore[reportPrivateUsage]


def media_node(movie: Movie):
    return movie._video.cMediaNode  # pyright: ignore[reportPrivateUsage]


class DescribeMoviePlayback:
    """Unit-test suite for the playback properties of |Movie|."""

    def it_has_PowerPoints_defaults_for_a_new_movie(self, slide):
        movie = add_movie(slide)

        assert movie.loop is False
        assert movie.muted is False
        assert movie.hide_when_not_playing is False
        assert movie.full_screen is False
        assert movie.start_automatically is False
        assert movie.volume == 0.8

    @pytest.mark.parametrize(
        ("prop", "value", "xpath"),
        [
            ("loop", True, "p:cMediaNode/p:cTn/@repeatCount"),
            ("muted", True, "p:cMediaNode/@mute"),
            ("hide_when_not_playing", True, "p:cMediaNode/@showWhenStopped"),
            ("full_screen", True, "@fullScrn"),
        ],
    )
    def it_writes_each_flag_where_PowerPoint_reads_it(self, slide, prop, value, xpath):
        movie = add_movie(slide)

        setattr(movie, prop, value)

        written = movie._video.xpath(xpath)  # pyright: ignore[reportPrivateUsage]
        assert written == [
            {
                "loop": "indefinite",
                "muted": "1",
                "hide_when_not_playing": "0",
                "full_screen": "1",
            }[prop]
        ]
        assert getattr(movie, prop) is value

    @pytest.mark.parametrize("prop", ["loop", "muted", "hide_when_not_playing", "full_screen"])
    def and_it_removes_the_attribute_again_when_the_flag_is_turned_off(self, slide, prop):
        movie = add_movie(slide)
        original = movie._video.xml  # pyright: ignore[reportPrivateUsage]
        setattr(movie, prop, True)

        setattr(movie, prop, False)

        assert getattr(movie, prop) is False
        assert movie._video.xml == original  # pyright: ignore[reportPrivateUsage]

    def it_stores_the_volume_in_1000ths_of_a_percent(self, slide):
        movie = add_movie(slide)

        movie.volume = 0.3

        assert media_node(movie).get("vol") == "30000"
        assert movie.volume == 0.3

    @pytest.mark.parametrize("volume", [-0.1, 1.5])
    def it_rejects_a_volume_outside_0_to_1(self, slide, volume):
        movie = add_movie(slide)

        with pytest.raises(ValueError):
            movie.volume = volume

        assert movie.volume == 0.8

    def it_changes_only_its_own_video_when_a_slide_has_several(self, slide):
        first, second = add_movie(slide), add_movie(slide)

        second.loop = True

        assert first.loop is False
        assert second.loop is True

    def it_accepts_the_options_as_add_movie_arguments(self, slide):
        movie = add_movie(
            slide,
            loop=True,
            volume=0.0,
            muted=True,
            hide_when_not_playing=True,
            full_screen=True,
            start_automatically=True,
        )

        assert (movie.loop, movie.volume, movie.muted) == (True, 0.0, True)
        assert (movie.hide_when_not_playing, movie.full_screen) == (True, True)
        assert movie.start_automatically is True


class DescribeMovieStartAutomatically:
    """Unit-test suite for `Movie.start_automatically`, "Start: Automatically"."""

    def it_adds_a_mediacall_effect_to_the_main_sequence(self, slide):
        movie = add_movie(slide)

        movie.start_automatically = True

        assert movie.start_automatically is True
        sld = slide._element  # pyright: ignore[reportPrivateUsage]
        main_seq_id = sld.xpath("//p:cTn[@nodeType='mainSeq']/@id")
        assert len(main_seq_id) == 1
        assert sld.xpath("//p:cTn[@presetClass='mediacall']/@nodeType") == ["afterEffect"]
        assert sld.xpath("//p:cmd[@type='call']/@cmd") == ["playFrom(0.0)"]
        assert sld.xpath("//p:cmd//p:spTgt/@spid") == [str(movie.shape_id)]
        # ---the effect waits for the main sequence it was added to---
        assert sld.xpath("//p:cond[@evt='onBegin']/p:tn/@val") == main_seq_id

    def it_creates_the_main_sequence_in_front_of_the_video_node(self, slide):
        movie = add_movie(slide)

        movie.start_automatically = True

        childTnLst = movie._video.getparent()  # pyright: ignore[reportPrivateUsage]
        assert [child.tag.split("}")[1] for child in childTnLst] == ["seq", "video"]

    def it_adds_only_one_effect_however_often_it_is_set(self, slide):
        movie = add_movie(slide)

        movie.start_automatically = True
        movie.start_automatically = True

        assert len(slide_xpath(slide, "//p:cTn[@presetClass='mediacall']")) == 1

    def it_gives_every_new_node_an_id_of_its_own(self, slide):
        add_movie(slide, start_automatically=True)
        add_movie(slide, start_automatically=True, loop=True)

        ids = slide_xpath(slide, "//p:cTn/@id")
        assert len(ids) == len(set(ids))
        assert len(slide_xpath(slide, "//p:seq")) == 1
        assert len(slide_xpath(slide, "//p:cTn[@presetClass='mediacall']")) == 2

    def and_it_removes_the_effect_and_the_empty_sequence_again(self, slide):
        movie = add_movie(slide)
        original = slide._element.xml  # pyright: ignore[reportPrivateUsage]
        movie.start_automatically = True

        movie.start_automatically = False

        assert movie.start_automatically is False
        assert slide._element.xml == original  # pyright: ignore[reportPrivateUsage]

    def it_keeps_the_sequence_while_another_movie_still_starts_by_itself(self, slide):
        first = add_movie(slide, start_automatically=True)
        second = add_movie(slide, start_automatically=True)

        first.start_automatically = False

        assert first.start_automatically is False
        assert second.start_automatically is True
        assert len(slide_xpath(slide, "//p:seq")) == 1

    def it_does_not_count_an_effect_that_starts_on_click(self, slide):
        movie = add_movie(slide, start_automatically=True)
        for cTn in slide_xpath(slide, "//p:cTn[@presetClass='mediacall']"):
            cTn.set("nodeType", "clickEffect")

        assert movie.start_automatically is False

        movie.start_automatically = False  # ---and setting it False leaves the click effect---

        assert len(slide_xpath(slide, "//p:cTn[@nodeType='clickEffect']")) == 1
