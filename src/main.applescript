-- new-markdown
-- 双击：新建一个 .md 文件（原有行为）。
-- 拖入 .md/.markdown：按固定版式规则导出 Word；
-- 拖入 .doc/.docx：还原为 Markdown；
--                 输出到源文件同目录（同名，已存在则加 (1)、(2)…），
--                 完成后在访达中选中结果并弹通知。

on run
	-- 1. Determine target folder
	tell application "Finder"
		try
			set targetFolder to (folder of front Finder window) as alias
		on error
			set targetFolder to (path to desktop folder)
		end try
		set folderPath to POSIX path of targetFolder
	end tell

	if folderPath does not end with "/" then set folderPath to folderPath & "/"

	-- 2. Resolve unique filename
	set baseName to "new-markdown-file"
	set ext to "md"
	set candidate to folderPath & baseName & "." & ext
	set counter to 2
	repeat while (do shell script "[ -e " & quoted form of candidate & " ] && echo 1 || echo 0") is "1"
		set candidate to folderPath & baseName & " " & counter & "." & ext
		set counter to counter + 1
	end repeat

	-- 3. Create the empty file and reveal it in Finder
	do shell script "/usr/bin/touch " & quoted form of candidate & " && /usr/bin/open -R " & quoted form of candidate

	-- 4. Enter rename mode by sending Return on the selected file.
	--    Requires Accessibility permission for System Events on first run.
	--    Wrapped in try so the file creation still succeeds even if denied.
	delay 0.3
	try
		tell application "System Events"
			tell process "Finder"
				set frontmost to true
				key code 36 -- Return key triggers rename on selected Finder item
			end tell
		end tell
	end try
end run

on open theFiles
	set convertedCount to 0
	set skippedList to ""
	set failureList to ""
	set lastTarget to ""

	repeat with droppedItem in theFiles
		try
			set sourcePath to POSIX path of (droppedItem as alias)
		on error
			set sourcePath to ""
		end try
		if sourcePath is "" then
			set end of skippedList to "无法读取的拖入项目" & linefeed
		else if not my isConvertible(sourcePath) then
			set end of skippedList to my displayName(sourcePath) & "（暂不支持的格式，已跳过）" & linefeed
		else
			try
				set targetPath to my convertFile(sourcePath)
				set convertedCount to convertedCount + 1
				set lastTarget to targetPath
			on error errText
				set end of failureList to my displayName(sourcePath) & "：" & my cleanError(errText) & linefeed
			end try
		end if
	end repeat

	if convertedCount > 0 then
		do shell script "/usr/bin/open -R " & quoted form of lastTarget
		if failureList is "" then
			set noticeText to "已生成：" & my displayName(lastTarget)
			if convertedCount > 1 then set noticeText to "已生成 " & convertedCount & " 个文档：" & my displayName(lastTarget)
			if skippedList is not "" then set noticeText to noticeText & "（已跳过不支持的文件）"
			display notification noticeText with title "New Markdown"
		else
			activate
			display dialog "已生成 " & convertedCount & " 个文档。" & linefeed & linefeed & ¬
				"未处理项目：" & linefeed & my trim(failureList & skippedList) ¬
				buttons {"好"} default button 1 with icon note
		end if
	else
		activate
		display dialog "没有生成文档。" & linefeed & linefeed & ¬
			"未处理项目：" & linefeed & my trim(failureList & skippedList) ¬
			buttons {"好"} default button 1 with icon caution
	end if
end open

on isConvertible(sourcePath)
	set lowerPath to do shell script "echo " & quoted form of sourcePath & " | /usr/bin/tr 'A-Z' 'a-z'"
	return lowerPath ends with ".md" or lowerPath ends with ".markdown" ¬
		or lowerPath ends with ".docx" or lowerPath ends with ".doc"
end isConvertible

-- 目标扩展名：Markdown 去 Word，Word 回 Markdown。
on targetExtension(sourcePath)
	set lowerPath to do shell script "echo " & quoted form of sourcePath & " | /usr/bin/tr 'A-Z' 'a-z'"
	if lowerPath ends with ".md" or lowerPath ends with ".markdown" then return "docx"
	return "md"
end targetExtension

on displayName(sourcePath)
	set baseText to do shell script "p=" & quoted form of sourcePath & "; echo ${p##*/}"
	return baseText
end displayName

on cleanError(errText)
	set cleaned to do shell script "printf '%s' " & quoted form of errText & " | /usr/bin/tr '\\n' ' '"
	return cleaned
end cleanError

on trim(sourceText)
	repeat while sourceText ends with linefeed
		set sourceText to text 1 thru -2 of sourceText
	end repeat
	return sourceText
end trim

on convertFile(sourcePath)
	set sourceDir to do shell script "p=" & quoted form of sourcePath & "; echo ${p%/*}"
	set stem to do shell script "p=" & quoted form of sourcePath & "; b=${p##*/}; echo ${b%.*}"
	if stem is "" then error "无法识别文件名。"

	-- 同名文档已存在时按 (1)、(2)… 递增
	set targetExt to my targetExtension(sourcePath)
	set candidate to sourceDir & "/" & stem & "." & targetExt
	set counter to 2
	repeat while (do shell script "[ -e " & quoted form of candidate & " ] && echo 1 || echo 0") is "1"
		set candidate to sourceDir & "/" & stem & " (" & counter & ")." & targetExt
		set counter to counter + 1
	end repeat

	set converter to my converterPath()
	do shell script quoted form of converter & " --input " & quoted form of sourcePath & " --target " & quoted form of candidate
	return candidate
end convertFile

on converterPath()
	try
		set resourcePath to POSIX path of (path to resource "convert.sh")
		if resourcePath ends with "convert.sh" then return resourcePath
	end try
	set appPath to POSIX path of (path to me)
	return appPath & "Contents/Resources/Scripts/convert.sh"
end converterPath
