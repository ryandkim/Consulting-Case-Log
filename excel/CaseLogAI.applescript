-- Case Log AI bridge. Excel's "Update Tags" macro calls this through AppleScriptTask
-- (the only way Mac Excel may run outside programs). It hands the case data to
-- tools/case_log_ai.py and returns that tool's answer to Excel.
-- Installed (compiled) at: ~/Library/Application Scripts/com.microsoft.Excel/CaseLogAI.scpt

property projectDir : "/Users/ryandkim/Projects/Claude/case-log/"
property pythonPath : "/usr/local/bin/python3"

on Ping(arg)
	return "pong"
end Ping

on RunCaseLogUpdate(payload)
	set workDir to projectDir & ".tmp/"
	set inPath to workDir & "excel_payload.txt"
	-- Save the payload with a shell command, NOT AppleScript's "open for access":
	-- inside Excel's AppleScriptTask, "close access" fails with error -50 (Parameter error)
	-- even though the write itself succeeded. Very large payloads (over ~400k characters,
	-- roughly 700+ cases) would exceed the shell's argument limit, so those fall back to
	-- AppleScript file writing and tolerate a failed close.
	set stepName to "making the .tmp folder"
	try
		do shell script "mkdir -p " & quoted form of workDir
		if (length of payload) < 400000 then
			set stepName to "writing the file"
			do shell script "printf '%s' " & quoted form of payload & " > " & quoted form of inPath
		else
			set stepName to "opening the file"
			set fh to open for access (POSIX file inPath) with write permission
			set stepName to "writing the file"
			set eof fh to 0
			write payload to fh as «class utf8»
			try
				close access fh
			end try
		end if
		set stepName to "checking the file"
		if (do shell script "test -s " & quoted form of inPath & " && echo ok || echo empty") is not "ok" then error "the saved file is empty"
	on error errMsg number errNum
		try
			close access (POSIX file inPath)
		end try
		return "STATUS" & tab & "ERROR" & tab & "Couldn't save the case data for Claude (" & stepName & ", error " & errNum & "): " & errMsg
	end try
	set cmd to quoted form of pythonPath & " " & quoted form of (projectDir & "tools/case_log_ai.py") & " --input " & quoted form of inPath
	try
		with timeout of 900 seconds
			return do shell script cmd without altering line endings
		end timeout
	on error errMsg
		return "STATUS" & tab & "ERROR" & tab & errMsg
	end try
end RunCaseLogUpdate
