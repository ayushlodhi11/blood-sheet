-- The .app's front door. macOS hands a double-clicked .xlsx to an app as an
-- "open documents" event; the Blood UI shell does not receive those yet, so this
-- small applet takes the event and starts the Blood binary with the file path.
on run
	launch_sheet("")
end run

on open theFiles
	repeat with f in theFiles
		launch_sheet(POSIX path of f)
	end repeat
end open

on launch_sheet(p)
	set bin to POSIX path of (path to me) & "Contents/MacOS/blood-sheet"
	if p is "" then
		do shell script quoted form of bin & " > /dev/null 2>&1 &"
	else
		do shell script quoted form of bin & " " & quoted form of p & " > /dev/null 2>&1 &"
	end if
end launch_sheet
