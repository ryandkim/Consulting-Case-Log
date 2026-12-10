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
	try
		do shell script "mkdir -p " & quoted form of workDir
		set fh to open for access (POSIX file inPath) with write permission
		set eof fh to 0
		write payload to fh as «class utf8»
		close access fh
	on error errMsg
		try
			close access (POSIX file inPath)
		end try
		return "STATUS" & tab & "ERROR" & tab & "Couldn't save the case data for Claude: " & errMsg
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
