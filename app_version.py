"""SoilDBBuilder's version number - the one place it is set.

The window title, the report files, the exe's Windows file properties and the
release file name (SoilDBBuilder-v<VERSION>.exe) all read it from here.

Releasing a new version:
  1. Set VERSION below and add its entry to CHANGELOG.md.
  2. Merge into main.
  3. Publish a GitHub release whose tag is 'v' + VERSION (e.g. v1.1.0). The
     build stops if the tag and VERSION disagree.

MAJOR.MINOR.PATCH: PATCH for fixes only, MINOR for new features, MAJOR when
existing files or folders have to be used differently.
"""

VERSION = "1.3.1"
