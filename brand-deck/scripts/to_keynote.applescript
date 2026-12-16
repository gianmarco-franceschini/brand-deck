-- Convert a .pptx into a Keynote (.key) file. Mac with Keynote only.
-- Usage: osascript to_keynote.applescript input.pptx output.key
on run argv
	if (count of argv) is not 2 then error "Usage: to_keynote.applescript input.pptx output.key"
	set inputFile to my absolutePath(item 1 of argv)
	set outputFile to my absolutePath(item 2 of argv)
	do shell script "test -f " & quoted form of inputFile
	-- Never overwrite an existing file.
	do shell script "test ! -e " & quoted form of outputFile
	set baseName to do shell script "f=$(basename " & quoted form of inputFile & "); echo \"${f%.*}\""
	-- Keynote's AppleScript "open" can reject the file, so open it as a double click would.
	do shell script "open -g -b com.apple.Keynote " & quoted form of inputFile
	with timeout of 90 seconds
		tell application id "com.apple.Keynote"
			set theDocument to missing value
			repeat 60 times
				repeat with candidate in documents
					set candidateName to name of candidate
					if candidateName is baseName or candidateName starts with (baseName & ".") then set theDocument to contents of candidate
				end repeat
				if theDocument is not missing value then exit repeat
				delay 1
			end repeat
			if theDocument is missing value then error "Keynote did not open the file: check whether it is showing a notice."
			save theDocument in (POSIX file outputFile)
			close theDocument saving no
		end tell
	end timeout
	return outputFile
end run

on absolutePath(thePath)
	if thePath starts with "/" then return thePath
	return (do shell script "pwd") & "/" & thePath
end absolutePath
