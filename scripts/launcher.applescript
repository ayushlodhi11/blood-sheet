-- The .app's front door. macOS hands a double-clicked or dropped file to an app as an
-- "open documents" event; the Blood UI shell does not receive those yet, so this small
-- applet takes the event and starts the Blood binary with the file's path.
--
-- It also loads our drop helper (Contents/MacOS/libbloodsheet-drop.dylib, built from
-- scripts/drop_shim.m) into the binary, so files dropped on the window, or on the running
-- app's Dock icon, open too.
on run
	launch_sheet("")
end run

on open theFiles
	repeat with f in theFiles
		launch_sheet(POSIX path of f)
	end repeat
end open

on launch_sheet(p)
	set dir to POSIX path of (path to me) & "Contents/MacOS/"
	set bin to quoted form of (dir & "blood-sheet")
	set env to "BLOOD_SHEET_SHIM=1 DYLD_INSERT_LIBRARIES=" & quoted form of (dir & "libbloodsheet-drop.dylib") & " "
	if p is "" then
		do shell script env & bin & " > /dev/null 2>&1 &"
	else
		do shell script env & bin & " " & quoted form of p & " > /dev/null 2>&1 &"
	end if
end launch_sheet
