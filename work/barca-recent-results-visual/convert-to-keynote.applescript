on run argv
  set inputPath to POSIX file (item 1 of argv)
  set outputPath to POSIX file (item 2 of argv)
  set pdfPath to POSIX file (item 3 of argv)

  tell application "Keynote"
    activate
    set importedDoc to open inputPath
    delay 2
    save importedDoc in outputPath
    export importedDoc to pdfPath as PDF
    close importedDoc saving yes
  end tell
end run
