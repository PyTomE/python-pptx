"""Gherkin step implementations for the playback options of a movie shape."""

from __future__ import annotations

import io

from behave import given, then, when
from behave.runner import Context

from pptx import Presentation
from pptx.shapes.picture import Movie
from pptx.util import Inches

# ---- the playback options of a movie, as the feature files name them ----

OPTIONS = (
    "loop",
    "volume",
    "muted",
    "hide_when_not_playing",
    "full_screen",
    "start_automatically",
)

ALL_SET = {
    "loop": True,
    "volume": 0.25,
    "muted": True,
    "hide_when_not_playing": True,
    "full_screen": True,
    "start_automatically": True,
}


def _add_movie(context: Context, **options) -> Movie:
    context.prs = Presentation()
    slide = context.prs.slides.add_slide(context.prs.slide_layouts[6])
    return slide.shapes.add_movie(  # pyright: ignore[reportReturnType]
        io.BytesIO(b"not really a video"),
        0,
        0,
        Inches(2),
        Inches(2),
        mime_type="video/mp4",
        **options,
    )


def _reloaded_movie(context: Context) -> Movie:
    stream = io.BytesIO()
    context.prs.save(stream)
    stream.seek(0)
    shapes = Presentation(stream).slides[0].shapes
    movies = [shape for shape in shapes if isinstance(shape, Movie)]
    assert len(movies) == 1, "expected exactly one movie, got %d" % len(movies)
    return movies[0]


def _as_python(text: str):
    """The literal in a step text: True, False or a number."""
    if text in ("True", "False"):
        return text == "True"
    return float(text)


# given ===================================================


@given("a new movie shape")
def given_a_new_movie_shape(context: Context):
    context.movie = _add_movie(context)


@given("a movie added with all playback options set")
def given_a_movie_added_with_all_playback_options_set(context: Context):
    context.movie = _add_movie(context, **ALL_SET)


# when ====================================================


@when("I assign {value} to the {name} playback option of the movie")
def when_I_assign_value_to_the_name_playback_option_of_the_movie(
    context: Context, value: str, name: str
):
    setattr(context.movie, name, _as_python(value))


@when("I save the presentation and load the movie back")
def when_I_save_the_presentation_and_load_the_movie_back(context: Context):
    context.movie = _reloaded_movie(context)


# then ====================================================


@then("the {name} playback option of the movie is {value}")
def then_the_name_playback_option_of_the_movie_is_value(context: Context, name: str, value: str):
    assert name in OPTIONS, "no playback option %r" % name
    actual, expected = getattr(context.movie, name), _as_python(value)
    assert actual == expected, "expected movie.%s == %r, got %r" % (name, expected, actual)


@then("every playback option of the movie is the one that was set")
def then_every_playback_option_of_the_movie_is_the_one_that_was_set(context: Context):
    for name, expected in ALL_SET.items():
        actual = getattr(context.movie, name)
        assert actual == expected, "expected movie.%s == %r, got %r" % (name, expected, actual)
