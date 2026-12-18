Feature: Movie shape properties
  In order to interact with movie shapes
  As a developer using python-pptx
  I need a set of properties describing a movie shape


  Scenario: Movie shape
    Given a movie shape
     Then movie is a Movie object


  Scenario: Movie.shape_type
    Given a movie shape
     Then movie.shape_type is MSO_SHAPE_TYPE.MEDIA


  Scenario: Movie.media_type
    Given a movie shape
     Then movie.media_type is PP_MEDIA_TYPE.MOVIE


  Scenario: Movie.media_format
    Given a movie shape
     Then movie.media_format is a _MediaFormat object


  Scenario Outline: Movie playback option defaults
    Given a new movie shape
     Then the <option> playback option of the movie is <default>

    Examples: playback options of a movie that was just added
      | option                | default |
      | loop                  | False   |
      | volume                | 0.8     |
      | muted                 | False   |
      | hide_when_not_playing | False   |
      | full_screen           | False   |
      | start_automatically    | False   |


  Scenario Outline: Assign a playback option of a movie
    Given a new movie shape
     When I assign <value> to the <option> playback option of the movie
     Then the <option> playback option of the movie is <value>

    Examples: playback options
      | option                | value |
      | loop                  | True  |
      | volume                | 0.3   |
      | muted                 | True  |
      | hide_when_not_playing | True  |
      | full_screen           | True  |
      | start_automatically    | True  |


  Scenario: Playback options passed to add_movie()
    Given a movie added with all playback options set
     Then every playback option of the movie is the one that was set


  Scenario: Playback options survive saving and loading
    Given a movie added with all playback options set
     When I save the presentation and load the movie back
     Then every playback option of the movie is the one that was set
