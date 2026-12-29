-- Derived from aphtech/brailleblaster, commit 438c5dfbca274f9150196a5417b8286a4fbdb709.
-- Modified for BANA style coverage and Word page-marker integration.
-- SPDX-License-Identifier: GPL-3.0-only


-- reusible log function for testing.
-- for testing filter use by :
-- pandoc -t bbx.lua file.docx >file.bbx 
-- this log function will make a log.txt in the file you run the above command in
-- delete file each time because this just appends.
-- todo check for file and delete if exists.
local function logToFile(msg)
  local file, err = io.open("log.txt","a")
  if not file then
      print("Failed to open file: " .. err)
      return
  end
  file:write(msg .. "\n")
  file:close()
end

---roman and alpha functions

--[[
-- for setting ordered list values
Roman conversion section 
    Rules:
    I = 1
    V = 5
    X = 10
    L = 50
    C = 100
    D = 500
    M = 1000

    The symbols "I", "X", "C", and "M" can be repeated 3 times in succession, but no more.
    They may appear more than three times if they appear non-sequentially, such as XXXIX.
    "D", "L", and "V" can never be repeated.
]]--


--roman numerals possible based on order (placement in number - units, tens, hundreds, thousands)
local roman_nums_order = { {"I", "V", "X"}, {"X", "L", "C"}, {"C", "D", "M"}, {"M", "M", "M"} }

local function number_roman(str)
    local result = ""
    if str and type(str) == 'string' and (string.len(str) <= 4) then
        local strLen = string.len(str)
        local revStr = string.reverse(str)

        for i=1,strLen do
            local letter = string.sub(revStr, i, i)
            --probably there's a better way to transform a letter to a digit, but i don't know now
            local digit = string.byte(letter,1) - string.byte('0',1)
            local orderRes = ""

            local symbolReps = 0 --num of times symbol has repeated (must not be > 3)
            local substSymbol = 1 --symbol to substitute with (from roman_nums_order table)
            local substSymbolIncrement = 1 --can be 1 or 2, depending if we are before 5 or after 5 (e.g. if we need to use V or X)
            local j=1
            while j <= digit do
            	orderRes = orderRes .. roman_nums_order[i][substSymbol]
            	symbolReps = symbolReps + 1
            	if symbolReps > 3 then
            	    if i >= 4 then --max number of order thousands supported is 3
            	        orderRes = "MMM"
            	        break
            	    end
            	    orderRes = roman_nums_order[i][substSymbol]
            	    substSymbol = substSymbol + substSymbolIncrement
                 	orderRes = orderRes .. roman_nums_order[i][substSymbol]
                 	symbolReps = 0
			--check if next digit exists in advance  -> to remove substraction possibility
			if j+1 <= digit then
			    orderRes = roman_nums_order[i][substSymbol]
                            j = j+1 --go to next numeral ( e.g. IV -> V )
			    substSymbol = substSymbol - substSymbolIncrement --go back to small units
			    substSymbolIncrement = substSymbolIncrement + 1
			end
            	end
            	j=j+1
            end
            substSymbolIncrement = 1 -- reset increment for next order digit
	    result = string.format("%s%s", orderRes, result)
        end
    end
    return result
end


local function  get_pos_nums(num)
    local pos_nums = {}
    while num ~= 0 do
            table.insert(pos_nums,((num % 26)))
        num = num // 26
        end
    if #pos_nums==0 then 
        return {1}
                  end
        return pos_nums
        end

local function number_alpha(num)
local vals={}
            local letters = {"a", "b", "c", "d", "e", "f", "g", "h", "i", "j", "k", "l", "m", "n", "o", "p", "q", "r", "s", "t", "u", "v", "w", "x", "y", "z"}
            if num <=26 then
                return  letters[num]
            end
            vals=get_pos_nums(num)
local             rev_vals={}
for k, v in pairs(vals) do
table.insert(rev_vals,1,letters[v])
end
 return table.concat(rev_vals,"")
end

-- pick type of margin label
function list_number_by_style(style,num)
  local val=""
if style == "Decimal" then
val=num
elseif style == "LowerAlpha" then
val=number_alpha(num)
elseif style == "UpperAlpha" then
val=string.upper(number_alpha(num))
elseif style == "LowerRoman" then
val=string.lower(number_roman(tostring(num)))
elseif style == "UpperRoman" then
val=number_roman(tostring(num))
end
return val
end

--end roman and alpha functions

-- Character escaping
local function escape(s, in_attribute)
  return s:gsub("[<>&\"']",
    function(x)
      if x == '<' then
        return '&lt;'
      elseif x == '>' then
        return '&gt;'
      elseif x == '&' then
        return '&amp;'
      elseif x == '"' then
        return '&quot;'
      elseif x == "'" then
        return '&#39;'
      else
        return x
      end
    end)
end

-- Helper function to convert an attributes table into
-- a string that can be put into HTML tags.
local function attributes(attr)
  local attr_table = {}
  for x,y in pairs(attr) do
    if y and y ~= "" then
      table.insert(attr_table, ' ' .. x .. '="' .. escape(y,true) .. '"')
    end
  end
  return table.concat(attr_table)
end

-- Run cmd on a temporary file containing inp and return result.
local function pipe(cmd, inp)
  local tmp = assert(os.tmpname())
  local tmph = assert(io.open(tmp, "w"))
  if tmph then
    tmph:write(inp)
    tmph:close()
  end
  local outh = io.popen(cmd .. " " .. tmp,"r")
  if outh then
    local result = outh:read("*all")
    outh:close()
    os.remove(tmp)
    return result
  end
end
-- Table to store footnotes, so they can be included at the end.
local notes = {}

-- Blocksep is used to separate block elements.
function Blocksep()
  return ''
end

-- count the number of images
local nImages = 0

_PROMPT = '>'
_PROMPT2 = '>>'


-- get the pandoc command for OS platform
local PANDOCCMD = os.getenv('PANDOCCMD')
if nil == PANDOCCMD then PANDOCCMD='pandoc' end


-- This function is called once for the whole document. Parameters:
-- body is a string, metadata is a table, variables is a table.
-- This gives you a fragment.  You could use the metadata table to
-- fill variables in a custom lua template.  Or, pass `--template=...`
-- to pandoc, and pandoc will add do the template processing as
-- usual.

function Doc(body, metadata, variables)
  local buffer = {}
  local function add(s)
    table.insert(buffer, s)
  end

-- add the appropriate header to the document
local hdr = '<?xml version="1.0" encoding="UTF-8"?>'
hdr = hdr .. '<bbdoc xmlns="http://brailleblaster.org/ns/bb" xmlns:bb="http://brailleblaster.org/ns/bb" xmlns:utd="http://brailleblaster.org/ns/utd">'
hdr = hdr .. '<head><bb:version>6</bb:version><utd:isNormalised>false</utd:isNormalised></head>'
hdr = hdr .. '<SECTION bb:type="ROOT"><SECTION bb:type="OTHER">'
add(hdr)
add(body)
if #notes > 0 then
    add(LineBreak(4))
    add(Header(1,'Footnotes',nil))
    for i,item in pairs(notes) do
    add('<BLOCK utd:overrideStyle="Footnote" bb:type="STYLE">' .. item .. '</BLOCK>')
    end
end
local tail = "</SECTION></SECTION></bbdoc>"
add(tail)
return table.concat(buffer,'\n')
end

function sp()
   return ' '
end

-- The functions that follow render corresponding pandoc elements.
-- s is always a string, attr is always a table of attributes, and
-- items is always an array of strings (the items in a list).
-- Comments indicate the types of other variables.

function Str(s)
  local x,_ = escape(s,nil)
  return x
end

function Space()
  return ' '
end

function SoftBreak()
  return ' '
end

function LineBreak(cnt)
  if cnt == 0 then return '' end
  if nil == cnt then
    cnt = 1
  end
  local lb = '<utd:newLine />'
  return  string.rep(lb,cnt)
end

  -- function to allow for the overlapping of emphases
function CheckBoldItalics(s)
  local targBold    =  'bb:emphasis="BOLD"'
  local targItalics =  'bb:emphasis="ITALICS"'
  local replStr     =  'bb:emphasis="BOLD ITALICS"'
  s = string.gsub(s,targBold,replStr)
  s = string.gsub(s,targItalics,replStr)
  return s
end

function Emph(s)
  s = CheckBoldItalics(s)
  return '<INLINE bb:type="EMPHASIS" bb:emphasis="ITALICS">' .. s .. '</INLINE>'
end

function Strong(s)
  s = CheckBoldItalics(s)
  return '<INLINE bb:type="EMPHASIS" bb:emphasis="BOLD">' .. s .. '</INLINE>'
end

function Subscript(s)
  return '_'.. s
end

function Superscript(s)
  return '^'.. s
end

function SmallCaps(s)
  return Strong(s)
end

function Underline(s)
  return '<INLINE bb:type="EMPHASIS" bb:emphasis="UNDERLINE">' .. s .. '</INLINE>'
end

function Strikeout(s)
  return s
end

function Link(s, src, title, attr)
  local x,_=escape(src,nil)
  local tag = '<SPAN bb:type="OTHER" href="' .. x .. '" '
  tag = tag .. '>' .. s .. '</SPAN>'
  return tag
end

function Image(s, src, title, attr)
  local x,_=escape(src,nil)
  nImages = nImages+1
  local  imgId = 'img-' .. nImages
  local  beginTag = '<IMAGE bb:id="' .. imgId .. '" bb:type="IMAGE"'
  local altxt = ''
  if nil == s then s = '' end
  if nil == title then title = '' end
  if string.len(s) > 0 then altxt = s end
  if string.len(title) > 0 then
     if string.len(altxt) > 0 then
        altxt = altxt..' and '..title
     else
        altxt = title
     end
  end
  altxt = removeGenericTags(altxt)
  return beginTag .. ' bb:source="' .. x .. '" alt="' .. altxt .. '"/>'
end

function CaptionedImage(src, title, caption, attr)
    return Image(title,src,caption,attr)
end

function Code(s, attr)
  local t = LineBreak(2)
    t = t .. '<BLOCK utd:overrideStyle="Displayed Blocked Text" '
    t = t .. 'bb:type="STYLE">' .. escape(s) .. '</BLOCK>' .. LineBreak(1)
    return t
end

function InlineMath(s)
     local inp = '\\(' .. s .. '\\)'
     local mml = pandoc.pipe(PANDOCCMD, {"--from=latex", "--to=html", "--mathml"}, inp)
     local a,b = string.find(mml,'<math.*</math>')
     if nil ~= a then
        mml = string.sub(mml,a,b)
     end
     return '<INLINE bb:type="MATHML">' .. mml .. '</INLINE>'
end

function DisplayMath(s)
     local inp = '\\(' .. s .. '\\)'
local mml = pandoc.pipe(PANDOCCMD, {"--from=latex", "--to=html", "--mathml"}, inp)
     local a,b = string.find(mml,'<math.*</math>')
     if nil ~= a then mml = string.sub(mml,a,b) end
     return '<INLINE bb:type="MATHML">' .. mml .. '</INLINE>'
end

function Note(s)
  local num = #notes + 1
  table.insert(notes,num .. '. ' .. removeTags(s))
  return Superscript(num)
end

function Span(s, attr)
  if string.len(s) == 0 then return '' end
  return s
end

function RawInline(format, str)
    return RawBlock(format,str)
end

function Cite(s, cs)
  local ids = {}
  for _,cit in ipairs(cs) do
    table.insert(ids, cit.citationId)
  end
  --return "<span class=\"cite\" data-citation-ids=\"" .. table.concat(ids, ",") ..
  --  "\">" .. s .. "</span>"
  return '<BLOCK bb:type="DEFAULT">(' .. table.concat(ids,",") .. ') ' .. s  .. '</BLOCK>'
end

function Plain(s)
  local t = s
  if (nil == t) or
     (string.len(string.gsub(t,'%s+','')) == 0) or
     (startsWith(t,':::')) then
        t = ''
  else
    t = '<BLOCK bb:type="DEFAULT">' .. s .. '</BLOCK>'
  end
  return t
end

function Para(s)
  local t = s
  if nil == t then t = '' end
  if startsWith(t,':::') then
       t = string.gsub(t,':::','',1)
  end
  local n = string.len(string.gsub(t,'%s+',''))
  if n == 0 then
    t = '<utd:newLine /><utd:newLine />'
  elseif not startsWith(t,'<BLOCK')  then
        t = '<BLOCK bb:type="DEFAULT">' .. s .. '</BLOCK>'
  end
  return t
end

-- Like removeTags, but keeps the line breaks inside a list item and
-- drops any at its start or end.
function listItemText(item)
  if item == nil then return '' end
  local nl = '\1'
  local t = string.gsub(item, '<utd:newLine%s*/>', nl)
  t = removeTags(t)
  t = string.gsub(t, '^[%s\1]+', '')
  t = string.gsub(t, '[%s\1]+$', '')
  t = string.gsub(t, nl, '<utd:newLine />')
  return t
end

function rmUtdNewLine(item)
    local t = item
    if nil == t then t = '' end
    t = string.gsub(t,'<utd:newLine%s*/>', ' ')
    return t
end

-- lev is an integer, the header level.
function Header(lev, s, attr)
  local t = rmUtdNewLine(s)
  N = 1 -- number of line breaks
  if string.len(t) == 0 then return '' end
  local strTag
  local endTag = '</BLOCK>'
  if lev > 2 then
     strTag = '<BLOCK utd:overrideStyle="Cell 7 Heading" bb:type="STYLE">'
  elseif lev > 1 then
       strTag = '<BLOCK utd:overrideStyle="Cell 5 Heading" bb:type="STYLE">'
  else
     strTag = '<BLOCK utd:overrideStyle="Centered Heading" bb:type="STYLE">'
     N = 1
  end
  return strTag .. t .. endTag
end

function BlockQuote(s)
  local t = LineBreak(2)
  t = t .. '<BLOCK utd:overrideStyle="Displayed Blocked Text" '
  t = t .. 'bb:type="STYLE">' .. s .. '</BLOCK>' .. LineBreak(1)
  return t
end

function HorizontalRule()
  return '<utd:span class="sepline">-----------</utd:span>'
end

function LineBlock(ls)
    return  BlockQuote(ls)
end

function CodeBlock(s, attr)
  -- If code block has class 'dot', pipe the contents through dot
  -- and base64, and include the base64-encoded png as a data: URL.
  if attr.class and string.match(' ' .. attr.class .. ' ',' dot ') then
    local png = pipe("base64", pipe("dot -Tpng", s))
    return Image(s, "data:image/png;base64," .. png, '', attr)
  -- otherwise treat as code (one could pipe through a highlighter)
  else
    return  Code(s, attr)
  end
end

function BulletList(items)
  local listItems = ''
  local beginTag  = '<CONTAINER bb:type="LIST" bb:listType="NORMAL" bb:listLevel="0">'
  local endTag    = '</CONTAINER>'
  local bullet    = items.bullet ~= nil
  for j,item in pairs(items) do
    if j ~= 'bullet' then
        if not bullet then 
            if item ~= nil and string.len(item) > 0 then
                item = listItemText(item)
                listItems = listItems .. '<BLOCK bb:type="LIST_ITEM" bb:itemLevel="0">&#8226;&#32;' .. item .. '</BLOCK>'
            end
        else
            listItems = listItems .. item
        end 
    end
  end
  local val = ''
  if string.len(listItems) > 0 then
    val = beginTag .. listItems .. endTag
  end
  return val
end

function OrderedList(items,start,style)
  local newItems = {}
  local listItems = ''
  local itemCtr = start
  local beginTag  = '<CONTAINER bb:type="LIST" bb:listType="NORMAL" bb:listLevel="0">'
   local endTag    = '</CONTAINER>'
  for _, item in pairs(items) do
    if nil ~= item and string.len(item) > 0 then
      item = listItemText(item)
      local lev = list_number_by_style(style,itemCtr) 
      table.insert(newItems,'<BLOCK bb:type="LIST_ITEM" bb:itemLevel="0">'.. lev .. '. ' .. item .. '</BLOCK>')
      itemCtr = itemCtr + 1
    end
  end
  local val = ''
 -- if string.len(listItems) > 0 then
 --   val = beginTag .. listItems .. endTag
 -- end
  newItems.bullet = true

  return BulletList(newItems)
end

-- Render a definition list. Pandoc passes items as an array of {term, defs}
-- pairs where term is a string and defs is an array of strings.
-- Delegating directly to BulletList crashed because BulletList expects
-- items to be an array of strings, not {term, defs} tables.
-- Uses the proper BBX DEFINITION list type with DEFINITION_TERM spans,
-- matching how the NIMAS importer handles <dl>/<dt>/<dd> elements.
-- In Pandoc 3.x, DefinitionList items are structured as an array of single-key tables:
-- each element is { ["term string"] = { def1_string, def2_string, ... } }
-- (Pandoc 2.x used { term_string, { def1_string, ... } } with numeric indices)
function DefinitionList(items)
    local buffer = {}
    -- bb:listLevel="0" is required by FixNestedList (getAttribute("listLevel") crashes without it)
    local beginTag = '<CONTAINER bb:type="LIST" bb:listType="DEFINITION" bb:listLevel="0">'
    local endTag   = '</CONTAINER>'
    for _, item in ipairs(items) do
        -- In Pandoc 3.x each item is {[term_string] = defs_table}
        for term, defs in pairs(item) do
            local termText = ''
            if term ~= nil then
                termText = removeTags(term)
            end
            if defs ~= nil then
                local firstDef = true
                for _, def in ipairs(defs) do
                    if def ~= nil then
                        local d = removeTags(def)
                        if d ~= nil and string.len(string.gsub(d, '%s+', '')) > 0 then
                            if firstDef and string.len(termText) > 0 then
                                -- First definition: include the term as a DEFINITION_TERM span
                                -- bb:itemLevel="0" is required by FixNestedList
                                buffer[#buffer+1] = '<BLOCK bb:type="LIST_ITEM" bb:itemLevel="0">'
                                    .. '<SPAN bb:type="DEFINITION_TERM">' .. termText .. '</SPAN>'
                                    .. ' ' .. d
                                    .. '</BLOCK>'
                            else
                                -- Continuation definitions (no term)
                                buffer[#buffer+1] = '<BLOCK bb:type="LIST_ITEM" bb:itemLevel="0">' .. d .. '</BLOCK>'
                            end
                            firstDef = false
                        end
                    end
                end
                -- Term with no definitions still needs to be emitted
                if firstDef and string.len(termText) > 0 then
                    buffer[#buffer+1] = '<BLOCK bb:type="LIST_ITEM" bb:itemLevel="0">'
                        .. '<SPAN bb:type="DEFINITION_TERM">' .. termText .. '</SPAN>'
                        .. '</BLOCK>'
                end
            elseif string.len(termText) > 0 then
                buffer[#buffer+1] = '<BLOCK bb:type="LIST_ITEM" bb:itemLevel="0">'
                    .. '<SPAN bb:type="DEFINITION_TERM">' .. termText .. '</SPAN>'
                    .. '</BLOCK>'
            end
        end
    end
    local val = ''
    if #buffer > 0 then
        val = beginTag .. table.concat(buffer) .. endTag
    end
    return val
end

-- Convert pandoc alignment to something HTML can use.
-- align is AlignLeft, AlignRight, AlignCenter, or AlignDefault.
function html_align(align)
       return ''
end

-- Caption is a string, aligns is an array of strings,
-- widths is an array of floats, headers is an array of
-- strings, rows is an array of arrays of strings.
function head_row(str)
    return str
end

function Table(caption, aligns, widths, headers, rows)
  local buffer = {}
  local utdBuffer = {}
  local function add(s)
    table.insert(buffer, s)
  end
  local function utdAdd(s)
    table.insert(utdBuffer, s)
  end
  -- put the beginning of the table in place
  add('<CONTAINER bb:type="TABLE" format="simple">')
  local utd = '<CONTAINER bb:type="TABLE" format="simple" '
  utd = utd .. 'utd:tableCopy="true" class="utd:tableSimple">'
  utdAdd(utd)
  -- now deal with headers
  local header_row = {}
  if headers ~= nil or #headers > 0 then
     for _,h in pairs(headers) do
        h = removeTags(h)
        table.insert(header_row,h)
     end
     table.insert(rows,1,header_row)
  end
  local hdrline = '<utd:span class="sepline">------------</utd:span>'
  local tr      = '<CONTAINER bb:type="TABLE_ROW" bb:rowType="NORMAL">'
  local tr_end  = '</CONTAINER>'
  local rcell   = '<BLOCK bb:type="TABLE_CELL">'
  local rcell_end = '</BLOCK>'
  local empty_cell = '<BLOCK bb:type="TABLE_CELL"/>'
  local rcell_utd  = '<BLOCK bb:type="TABLE_CELL" row-col="'
  local rcell_utd_empty = '/>'

  local j,k,rowcol,rcend

  j = 0 -- row counter
  k = 0 -- col counter
  for _, row in pairs(rows) do
    add(tr)
    utdAdd(tr)
    for i,c in pairs(row) do
        c = removeTags(c)
        rowcol = j .. '-' .. k .. '"'
        if nil == c or c == "" then -- an empty cell
           add(empty_cell)
           utdAdd(rcell_utd .. rowcol .. rcell_utd_empty)
        else
           rowcol = rowcol .. '>'
           add(rcell .. c .. rcell_end)
           if j == 0 then
              utdAdd(rcell_utd .. rowcol .. c .. hdrline .. rcell_end)
           else
              utdAdd(rcell_utd .. rowcol .. c .. rcell_end)
           end
        end
        k = k + 1
    end
    add(tr_end)
    utdAdd(tr_end)
    j = j + 1
    k = 0
  end
  add('</CONTAINER>')
  utdAdd('</CONTAINER>')
  for _,x in pairs(utdBuffer) do
    table.insert(buffer,x)
  end
  return table.concat(buffer)
end

function RawBlock(format, str)
    local t = '<BLOCK bb:type="DEFAULT">'
    local x = removeGenericTags(str)
    local y = string.gsub(x,'%s+','')
    local w = string.len(y)
    if w > 0 then
        t = t..x..'</BLOCK>'
    else
        t = ''
    end
    return t
end

  -- Pandoc 3 passes classic-writer attributes as an AttributeList userdata,
  -- not a plain table, so index it directly rather than checking the type.
  local function getCustomStyle(attr)
    if attr == nil then
      return nil
    end

    local ok, style = pcall(function()
      if type(attr) == "table" and type(attr.attributes) == "table" then
        return attr.attributes["custom-style"]
      end
      return attr["custom-style"]
    end)
    if ok then
      return style
    end
    return nil
  end

  local function isListParagraphStyle(customStyle)
    if customStyle == nil then
      return false
    end

    local normalized = string.lower(customStyle)
    return normalized == "list paragraph" or normalized == "paragraph list"
  end

  -- Word's unnumbered list styles: "List", "List 2".."List 9",
  -- "List Continue", "List Continue 2".."List Continue 9".
  -- Each paragraph becomes a bullet-less list item; FixNestedList merges
  -- the adjacent containers into one list.
  local function isPlainListStyle(customStyle)
    if customStyle == nil then
      return false
    end

    local normalized = string.lower(customStyle)
    return normalized:match("^list$") ~= nil
      or normalized:match("^list [2-9]$") ~= nil
      or normalized:match("^list continue$") ~= nil
      or normalized:match("^list continue [2-9]$") ~= nil
  end

  -- Word styles named for a braille indent, as Duxbury's templates name
  -- them: "1-3" is cell 1, runovers at cell 3. Only the numeric styles in
  -- BANA.styleDefs.xml (first line at cell 1 to 11, runovers no more than
  -- two cells to its left, up to cell 11).
  local function indentStyle(customStyle)
    if customStyle == nil then
      return nil
    end

    local first, runover = string.match(customStyle, "^(%d+)%-(%d+)$")
    first, runover = tonumber(first), tonumber(runover)
    if first == nil or first % 2 == 0 or runover % 2 == 0
      or first > 11 or runover > 11 or runover < first - 2 then
      return nil
    end
    return first .. "-" .. runover
  end

-- BEGIN GENERATED BANA STYLE MAP (tools/generate_bbx_style_map.py)
local BANA_STYLE_MAP = {
  ["1-1"] = "1-1",
  ["1-11"] = "1-11",
  ["1-3"] = "1-3",
  ["1-5"] = "1-5",
  ["1-7"] = "1-7",
  ["1-9"] = "1-9",
  ["11-11"] = "11-11",
  ["11-9"] = "11-9",
  ["3-1"] = "3-1",
  ["3-11"] = "3-11",
  ["3-3"] = "3-3",
  ["3-5"] = "3-5",
  ["3-7"] = "3-7",
  ["3-9"] = "3-9",
  ["5-11"] = "5-11",
  ["5-3"] = "5-3",
  ["5-5"] = "5-5",
  ["5-7"] = "5-7",
  ["5-9"] = "5-9",
  ["7-11"] = "7-11",
  ["7-5"] = "7-5",
  ["7-7"] = "7-7",
  ["7-9"] = "7-9",
  ["9-11"] = "9-11",
  ["9-7"] = "9-7",
  ["9-9"] = "9-9",
  ["Alphabetic Division"] = "Alphabetic Division",
  ["Attribution"] = "Attribution",
  ["Base Glossary Term"] = "Base Glossary Term",
  ["Base Play"] = "Base Play",
  ["Base box"] = "Base box",
  ["Blocked Text"] = "Blocked Text",
  ["Blocked Text Skip"] = "Blocked Text Skip",
  ["Body Text"] = "Body Text",
  ["Box"] = "Box",
  ["Caption"] = "Caption",
  ["Cell 5 Heading"] = "Cell 5 Heading",
  ["Cell 7 Heading"] = "Cell 7 Heading",
  ["Centered Heading"] = "Centered Heading",
  ["Centered Text"] = "Centered Text",
  ["Color Box"] = "Color Box",
  ["Color Full Box"] = "Color Full Box",
  ["DEFAULT"] = "DEFAULT",
  ["Description"] = "Description",
  ["Directions"] = "Directions",
  ["Directions 7-5"] = "Directions 7-5",
  ["Displayed 3-5"] = "Displayed 3-5",
  ["Displayed Blocked Text"] = "Displayed Blocked Text",
  ["Displayed Body Text"] = "Displayed Body Text",
  ["Dont Split"] = "Dont Split",
  ["Double Spaced"] = "Double Spaced",
  ["E1-11"] = "E1-11",
  ["E1-13"] = "E1-13",
  ["E1-15"] = "E1-15",
  ["E1-17"] = "E1-17",
  ["E1-3"] = "E1-3",
  ["E1-5"] = "E1-5",
  ["E1-7"] = "E1-7",
  ["E1-9"] = "E1-9",
  ["E11-13"] = "E11-13",
  ["E11-15"] = "E11-15",
  ["E11-17"] = "E11-17",
  ["E13-15"] = "E13-15",
  ["E13-17"] = "E13-17",
  ["E15-17"] = "E15-17",
  ["E3-11"] = "E3-11",
  ["E3-13"] = "E3-13",
  ["E3-15"] = "E3-15",
  ["E3-17"] = "E3-17",
  ["E3-5"] = "E3-5",
  ["E3-7"] = "E3-7",
  ["E3-9"] = "E3-9",
  ["E5-11"] = "E5-11",
  ["E5-13"] = "E5-13",
  ["E5-15"] = "E5-15",
  ["E5-17"] = "E5-17",
  ["E5-7"] = "E5-7",
  ["E5-9"] = "E5-9",
  ["E7-11"] = "E7-11",
  ["E7-13"] = "E7-13",
  ["E7-15"] = "E7-15",
  ["E7-17"] = "E7-17",
  ["E7-9"] = "E7-9",
  ["E9-11"] = "E9-11",
  ["E9-13"] = "E9-13",
  ["E9-15"] = "E9-15",
  ["E9-17"] = "E9-17",
  ["Exercise 1"] = "E1-3",
  ["Exercise 2a"] = "E1-5",
  ["Exercise 2b"] = "E3-5",
  ["Exercise 3a"] = "E1-7",
  ["Exercise 3b"] = "E3-7",
  ["Exercise 3c"] = "E5-7",
  ["Exercise 4a"] = "E1-9",
  ["Exercise 4b"] = "E3-9",
  ["Exercise 4c"] = "E5-9",
  ["Exercise 4d"] = "E7-9",
  ["Exercise 5a"] = "E1-11",
  ["Exercise 5b"] = "E3-11",
  ["Exercise 5c"] = "E5-11",
  ["Exercise 5d"] = "E7-11",
  ["Exercise 5e"] = "E9-11",
  ["Exercise 6a"] = "E1-13",
  ["Exercise 6b"] = "E3-13",
  ["Exercise 6c"] = "E5-13",
  ["Exercise 6d"] = "E7-13",
  ["Exercise 6e"] = "E9-13",
  ["Exercise 6f"] = "E11-13",
  ["Exercise 7a"] = "E1-15",
  ["Exercise 7b"] = "E3-15",
  ["Exercise 7c"] = "E5-15",
  ["Exercise 7d"] = "E7-15",
  ["Exercise 7e"] = "E9-15",
  ["Exercise 7f"] = "E11-15",
  ["Exercise 7g"] = "E13-15",
  ["Exercise 8a"] = "E1-17",
  ["Exercise 8b"] = "E3-17",
  ["Exercise 8c"] = "E5-17",
  ["Exercise 8d"] = "E7-17",
  ["Exercise 8e"] = "E9-17",
  ["Exercise 8f"] = "E11-17",
  ["Exercise 8g"] = "E13-17",
  ["Exercise 8h"] = "E15-17",
  ["Exercise Item"] = "Exercise Item",
  ["Facing Table"] = "Facing Table",
  ["Footnote"] = "Footnote",
  ["Full Box"] = "Full Box",
  ["G1-11"] = "G1-11",
  ["G1-13"] = "G1-13",
  ["G1-15"] = "G1-15",
  ["G1-17"] = "G1-17",
  ["G1-3"] = "G1-3",
  ["G1-5"] = "G1-5",
  ["G1-7"] = "G1-7",
  ["G1-9"] = "G1-9",
  ["G11-13"] = "G11-13",
  ["G11-15"] = "G11-15",
  ["G11-17"] = "G11-17",
  ["G13-15"] = "G13-15",
  ["G13-17"] = "G13-17",
  ["G15-17"] = "G15-17",
  ["G3-11"] = "G3-11",
  ["G3-13"] = "G3-13",
  ["G3-15"] = "G3-15",
  ["G3-17"] = "G3-17",
  ["G3-5"] = "G3-5",
  ["G3-7"] = "G3-7",
  ["G3-9"] = "G3-9",
  ["G5-11"] = "G5-11",
  ["G5-13"] = "G5-13",
  ["G5-15"] = "G5-15",
  ["G5-17"] = "G5-17",
  ["G5-7"] = "G5-7",
  ["G5-9"] = "G5-9",
  ["G7-11"] = "G7-11",
  ["G7-13"] = "G7-13",
  ["G7-15"] = "G7-15",
  ["G7-17"] = "G7-17",
  ["G7-9"] = "G7-9",
  ["G9-11"] = "G9-11",
  ["G9-13"] = "G9-13",
  ["G9-15"] = "G9-15",
  ["G9-17"] = "G9-17",
  ["Glossary 1"] = "G1-3",
  ["Glossary 2a"] = "G1-5",
  ["Glossary 2b"] = "G3-5",
  ["Glossary 3a"] = "G1-7",
  ["Glossary 3b"] = "G3-7",
  ["Glossary 3c"] = "G5-7",
  ["Glossary 4a"] = "G1-9",
  ["Glossary 4b"] = "G3-9",
  ["Glossary 4c"] = "G5-9",
  ["Glossary 4d"] = "G7-9",
  ["Glossary 5a"] = "G1-11",
  ["Glossary 5b"] = "G3-11",
  ["Glossary 5c"] = "G5-11",
  ["Glossary 5d"] = "G7-11",
  ["Glossary 5e"] = "G9-11",
  ["Glossary 6a"] = "G1-13",
  ["Glossary 6b"] = "G3-13",
  ["Glossary 6c"] = "G5-13",
  ["Glossary 6d"] = "G7-13",
  ["Glossary 6e"] = "G9-13",
  ["Glossary 6f"] = "G11-13",
  ["Glossary 7a"] = "G1-15",
  ["Glossary 7b"] = "G3-15",
  ["Glossary 7c"] = "G5-15",
  ["Glossary 7d"] = "G7-15",
  ["Glossary 7e"] = "G9-15",
  ["Glossary 7f"] = "G11-15",
  ["Glossary 7g"] = "G13-15",
  ["Glossary 8a"] = "G1-17",
  ["Glossary 8b"] = "G3-17",
  ["Glossary 8c"] = "G5-17",
  ["Glossary 8d"] = "G7-17",
  ["Glossary 8e"] = "G9-17",
  ["Glossary 8f"] = "G11-17",
  ["Glossary 8g"] = "G13-17",
  ["Glossary 8h"] = "G15-17",
  ["Guide Word"] = "Guide Word",
  ["Heading"] = "Heading",
  ["Heading 1"] = "Centered Heading",
  ["Heading 2"] = "Cell 5 Heading",
  ["Heading 3"] = "Cell 7 Heading",
  ["I1-11"] = "I1-11",
  ["I1-13"] = "I1-13",
  ["I1-15"] = "I1-15",
  ["I1-17"] = "I1-17",
  ["I1-3"] = "I1-3",
  ["I1-5"] = "I1-5",
  ["I1-7"] = "I1-7",
  ["I1-9"] = "I1-9",
  ["I11-13"] = "I11-13",
  ["I11-15"] = "I11-15",
  ["I11-17"] = "I11-17",
  ["I13-15"] = "I13-15",
  ["I13-17"] = "I13-17",
  ["I15-17"] = "I15-17",
  ["I3-11"] = "I3-11",
  ["I3-13"] = "I3-13",
  ["I3-15"] = "I3-15",
  ["I3-17"] = "I3-17",
  ["I3-5"] = "I3-5",
  ["I3-7"] = "I3-7",
  ["I3-9"] = "I3-9",
  ["I5-11"] = "I5-11",
  ["I5-13"] = "I5-13",
  ["I5-15"] = "I5-15",
  ["I5-17"] = "I5-17",
  ["I5-7"] = "I5-7",
  ["I5-9"] = "I5-9",
  ["I7-11"] = "I7-11",
  ["I7-13"] = "I7-13",
  ["I7-15"] = "I7-15",
  ["I7-17"] = "I7-17",
  ["I7-9"] = "I7-9",
  ["I9-11"] = "I9-11",
  ["I9-13"] = "I9-13",
  ["I9-15"] = "I9-15",
  ["I9-17"] = "I9-17",
  ["Image Placeholder"] = "Image Placeholder",
  ["Incidental Note with Heading"] = "Incidental Note with Heading",
  ["Incidental Note without Heading"] = "Incidental Note without Heading",
  ["Index 1"] = "I1-3",
  ["Index 2a"] = "I1-5",
  ["Index 2b"] = "I3-5",
  ["Index 3a"] = "I1-7",
  ["Index 3b"] = "I3-7",
  ["Index 3c"] = "I5-7",
  ["Index 4a"] = "I1-9",
  ["Index 4b"] = "I3-9",
  ["Index 4c"] = "I5-9",
  ["Index 4d"] = "I7-9",
  ["Index 5a"] = "I1-11",
  ["Index 5b"] = "I3-11",
  ["Index 5c"] = "I5-11",
  ["Index 5d"] = "I7-11",
  ["Index 5e"] = "I9-11",
  ["Index 6a"] = "I1-13",
  ["Index 6b"] = "I3-13",
  ["Index 6c"] = "I5-13",
  ["Index 6d"] = "I7-13",
  ["Index 6e"] = "I9-13",
  ["Index 6f"] = "I11-13",
  ["Index 7a"] = "I1-15",
  ["Index 7b"] = "I3-15",
  ["Index 7c"] = "I5-15",
  ["Index 7d"] = "I7-15",
  ["Index 7e"] = "I9-15",
  ["Index 7f"] = "I11-15",
  ["Index 7g"] = "I13-15",
  ["Index 8a"] = "I1-17",
  ["Index 8b"] = "I3-17",
  ["Index 8c"] = "I5-17",
  ["Index 8d"] = "I7-17",
  ["Index 8e"] = "I9-17",
  ["Index 8f"] = "I11-17",
  ["Index 8g"] = "I13-17",
  ["Index 8h"] = "I15-17",
  ["L1-11"] = "L1-11",
  ["L1-13"] = "L1-13",
  ["L1-15"] = "L1-15",
  ["L1-17"] = "L1-17",
  ["L1-3"] = "L1-3",
  ["L1-5"] = "L1-5",
  ["L1-7"] = "L1-7",
  ["L1-9"] = "L1-9",
  ["L11-13"] = "L11-13",
  ["L11-15"] = "L11-15",
  ["L11-17"] = "L11-17",
  ["L13-15"] = "L13-15",
  ["L13-17"] = "L13-17",
  ["L15-17"] = "L15-17",
  ["L3-11"] = "L3-11",
  ["L3-13"] = "L3-13",
  ["L3-15"] = "L3-15",
  ["L3-17"] = "L3-17",
  ["L3-5"] = "L3-5",
  ["L3-7"] = "L3-7",
  ["L3-9"] = "L3-9",
  ["L5-11"] = "L5-11",
  ["L5-13"] = "L5-13",
  ["L5-15"] = "L5-15",
  ["L5-17"] = "L5-17",
  ["L5-7"] = "L5-7",
  ["L5-9"] = "L5-9",
  ["L7-11"] = "L7-11",
  ["L7-13"] = "L7-13",
  ["L7-15"] = "L7-15",
  ["L7-17"] = "L7-17",
  ["L7-9"] = "L7-9",
  ["L9-11"] = "L9-11",
  ["L9-13"] = "L9-13",
  ["L9-15"] = "L9-15",
  ["L9-17"] = "L9-17",
  ["Line Break"] = "Line Break",
  ["Line Number"] = "Line Number",
  ["Linear Table"] = "Linear Table",
  ["List 1"] = "L1-3",
  ["List 2a"] = "L1-5",
  ["List 2b"] = "L3-5",
  ["List 3a"] = "L1-7",
  ["List 3b"] = "L3-7",
  ["List 3c"] = "L5-7",
  ["List 4a"] = "L1-9",
  ["List 4b"] = "L3-9",
  ["List 4c"] = "L5-9",
  ["List 4d"] = "L7-9",
  ["List 5a"] = "L1-11",
  ["List 5b"] = "L3-11",
  ["List 5c"] = "L5-11",
  ["List 5d"] = "L7-11",
  ["List 5e"] = "L9-11",
  ["List 6a"] = "L1-13",
  ["List 6b"] = "L3-13",
  ["List 6c"] = "L5-13",
  ["List 6d"] = "L7-13",
  ["List 6e"] = "L9-13",
  ["List 6f"] = "L11-13",
  ["List 7a"] = "L1-15",
  ["List 7b"] = "L3-15",
  ["List 7c"] = "L5-15",
  ["List 7d"] = "L7-15",
  ["List 7e"] = "L9-15",
  ["List 7f"] = "L11-15",
  ["List 7g"] = "L13-15",
  ["List 8a"] = "L1-17",
  ["List 8b"] = "L3-17",
  ["List 8c"] = "L5-17",
  ["List 8d"] = "L7-17",
  ["List 8e"] = "L9-17",
  ["List 8f"] = "L11-17",
  ["List 8g"] = "L13-17",
  ["List 8h"] = "L15-17",
  ["List Item"] = "List Item",
  ["List Tag"] = "List Tag",
  ["Listed Table"] = "Listed Table",
  ["Math"] = "Math",
  ["Matrix"] = "Matrix",
  ["Note Separation Line"] = "Note Separation Line",
  ["Note Separation Line No Blank"] = "Note Separation Line No Blank",
  ["Number Line"] = "Number Line",
  ["P1-11"] = "P1-11",
  ["P1-13"] = "P1-13",
  ["P1-15"] = "P1-15",
  ["P1-17"] = "P1-17",
  ["P1-3"] = "P1-3",
  ["P1-5"] = "P1-5",
  ["P1-7"] = "P1-7",
  ["P1-9"] = "P1-9",
  ["P11-13"] = "P11-13",
  ["P11-15"] = "P11-15",
  ["P11-17"] = "P11-17",
  ["P13-15"] = "P13-15",
  ["P13-17"] = "P13-17",
  ["P15-17"] = "P15-17",
  ["P3-11"] = "P3-11",
  ["P3-13"] = "P3-13",
  ["P3-15"] = "P3-15",
  ["P3-17"] = "P3-17",
  ["P3-5"] = "P3-5",
  ["P3-7"] = "P3-7",
  ["P3-9"] = "P3-9",
  ["P5-11"] = "P5-11",
  ["P5-13"] = "P5-13",
  ["P5-15"] = "P5-15",
  ["P5-17"] = "P5-17",
  ["P5-7"] = "P5-7",
  ["P5-9"] = "P5-9",
  ["P7-11"] = "P7-11",
  ["P7-13"] = "P7-13",
  ["P7-15"] = "P7-15",
  ["P7-17"] = "P7-17",
  ["P7-9"] = "P7-9",
  ["P9-11"] = "P9-11",
  ["P9-13"] = "P9-13",
  ["P9-15"] = "P9-15",
  ["P9-17"] = "P9-17",
  ["Page"] = "Page",
  ["Poetic Stanza"] = "Poetic Stanza",
  ["Poetry 1"] = "P1-3",
  ["Poetry 2a"] = "P1-5",
  ["Poetry 2b"] = "P3-5",
  ["Poetry 3a"] = "P1-7",
  ["Poetry 3b"] = "P3-7",
  ["Poetry 3c"] = "P5-7",
  ["Poetry 4a"] = "P1-9",
  ["Poetry 4b"] = "P3-9",
  ["Poetry 4c"] = "P5-9",
  ["Poetry 4d"] = "P7-9",
  ["Poetry 5a"] = "P1-11",
  ["Poetry 5b"] = "P3-11",
  ["Poetry 5c"] = "P5-11",
  ["Poetry 5d"] = "P7-11",
  ["Poetry 5e"] = "P9-11",
  ["Poetry 6a"] = "P1-13",
  ["Poetry 6b"] = "P3-13",
  ["Poetry 6c"] = "P5-13",
  ["Poetry 6d"] = "P7-13",
  ["Poetry 6e"] = "P9-13",
  ["Poetry 6f"] = "P11-13",
  ["Poetry 7a"] = "P1-15",
  ["Poetry 7b"] = "P3-15",
  ["Poetry 7c"] = "P5-15",
  ["Poetry 7d"] = "P7-15",
  ["Poetry 7e"] = "P9-15",
  ["Poetry 7f"] = "P11-15",
  ["Poetry 7g"] = "P13-15",
  ["Poetry 8a"] = "P1-17",
  ["Poetry 8b"] = "P3-17",
  ["Poetry 8c"] = "P5-17",
  ["Poetry 8d"] = "P7-17",
  ["Poetry 8e"] = "P9-17",
  ["Poetry 8f"] = "P11-17",
  ["Poetry 8g"] = "P13-17",
  ["Poetry 8h"] = "P15-17",
  ["Prose"] = "Prose",
  ["Prose Play"] = "Prose Play",
  ["Prose Play 1-3"] = "Prose Play 1-3",
  ["Prose Play 5-3"] = "Prose Play 5-3",
  ["Sidebar"] = "Sidebar",
  ["Simple Table"] = "Simple Table",
  ["Source Citation"] = "Source Citation",
  ["Span"] = "Span",
  ["Spatial Grid"] = "Spatial Grid",
  ["Spatial Math"] = "Spatial Math",
  ["Spatial Math Line Break"] = "Spatial Math Line Break",
  ["Special Symbol Heading"] = "Special Symbol Heading",
  ["Stage Directions 7-7"] = "Stage Directions 7-7",
  ["Stage Directions 9-7"] = "Stage Directions 9-7",
  ["Stairstep Table"] = "Stairstep Table",
  ["T1-11"] = "T1-11",
  ["T1-13"] = "T1-13",
  ["T1-15"] = "T1-15",
  ["T1-17"] = "T1-17",
  ["T1-3"] = "T1-3",
  ["T1-5"] = "T1-5",
  ["T1-7"] = "T1-7",
  ["T1-9"] = "T1-9",
  ["T11-13"] = "T11-13",
  ["T11-15"] = "T11-15",
  ["T11-17"] = "T11-17",
  ["T13-15"] = "T13-15",
  ["T13-17"] = "T13-17",
  ["T15-17"] = "T15-17",
  ["T3-11"] = "T3-11",
  ["T3-13"] = "T3-13",
  ["T3-15"] = "T3-15",
  ["T3-17"] = "T3-17",
  ["T3-5"] = "T3-5",
  ["T3-7"] = "T3-7",
  ["T3-9"] = "T3-9",
  ["T5-11"] = "T5-11",
  ["T5-13"] = "T5-13",
  ["T5-15"] = "T5-15",
  ["T5-17"] = "T5-17",
  ["T5-7"] = "T5-7",
  ["T5-9"] = "T5-9",
  ["T7-11"] = "T7-11",
  ["T7-13"] = "T7-13",
  ["T7-15"] = "T7-15",
  ["T7-17"] = "T7-17",
  ["T7-9"] = "T7-9",
  ["T9-11"] = "T9-11",
  ["T9-13"] = "T9-13",
  ["T9-15"] = "T9-15",
  ["T9-17"] = "T9-17",
  ["TOC"] = "TOC",
  ["TOC Cell 5 Heading"] = "TOC Cell 5 Heading",
  ["TOC Cell 7 Heading"] = "TOC Cell 7 Heading",
  ["TOC Centered Heading"] = "TOC Centered Heading",
  ["TOC Centered Heading NB"] = "TOC Centered Heading NB",
  ["TOC Page"] = "TOC Page",
  ["TOC Volume Split"] = "TOC Volume Split",
  ["TPage"] = "TPage",
  ["TPage Heading"] = "TPage Heading",
  ["TPageElement"] = "TPageElement",
  ["TPageElement 3-1"] = "TPageElement 3-1",
  ["TRNote"] = "TRNote",
  ["Table"] = "Table",
  ["Table TN Heading"] = "Table TN Heading",
  ["TableCell"] = "TableCell",
  ["TableRow"] = "TableRow",
  ["Template"] = "Template",
  ["TopBox"] = "TopBox",
  ["Transcriber Notes TPage Element"] = "Transcriber Notes TPage Element",
  ["Verse Play 1-5"] = "Verse Play 1-5",
  ["Verse Play 3-5"] = "Verse Play 3-5",
  ["Volume"] = "Volume",
  ["Volume End"] = "Volume End",
  ["Volume TOC"] = "Volume TOC",
  ["defaultBook"] = "defaultBook",
  ["lineBreak"] = "lineBreak",
  ["matrix"] = "matrix",
  ["none"] = "none",
}
-- END GENERATED BANA STYLE MAP


-- Convert an exact BANA paragraph-style name (or configured Word alias)
-- into the UTD style override expected by the BBX importer.
local function applyBanaStyle(s, customStyle)
  local canonical = BANA_STYLE_MAP[customStyle]
  if canonical == nil or canonical == "DEFAULT" or canonical == "none" or canonical == "Span" then
    return nil
  end

  local styleAttribute = 'utd:overrideStyle="' .. escape(canonical, true) .. '"'
  -- Identify the outermost BBX node first. A table/container may contain
  -- default blocks internally; the custom paragraph style belongs on the
  -- container, not on the first cell or nested paragraph.
  local tag = string.match(s, "^%s*<(CONTAINER)")
    or string.match(s, "^%s*<(BLOCK)")
    or string.match(s, "^%s*<(INLINE)")
  if tag == nil then
    return nil
  end

  if tag == "BLOCK" then
    local styled, replacements = string.gsub(
      s,
      '<BLOCK bb:type="DEFAULT">',
      '<BLOCK ' .. styleAttribute .. ' bb:type="STYLE">',
      1
    )
    if replacements > 0 then
      return styled
    end
  end

  -- Preserve the existing BBX node type while attaching the style to the
  -- outermost block, container, or inline node.
  local pattern = "<" .. tag .. "([^>]*)>"
  local styled, replacements = string.gsub(s, pattern, function(attributes)
    if string.find(attributes, "utd:overrideStyle%s*=") then
      return "<" .. tag .. attributes .. ">"
    end
    return "<" .. tag .. " " .. styleAttribute .. attributes .. ">"
  end, 1)
  if replacements > 0 then
    return styled
  end
  return nil
end

local function pageNumberBlock(s, styleName)
  -- Accept one plain paragraph only. Do not strip arbitrary inline markup and
  -- then silently accept its text as a valid page label.
  local pattern = '^%s*<BLOCK bb:type="DEFAULT">(.-)</BLOCK>'
  local value = string.match(s, pattern)
  local remainder = string.gsub(s, pattern, "", 1)
  if value == nil or string.find(remainder, "%S") or string.find(value, "[<>]") then
    error(styleName .. " must contain one plain print-page label")
  end
  value = string.gsub(value, "^%s+", "")
  value = string.gsub(value, "%s+", " ")
  value = string.gsub(value, "%s+$", "")
  if value == "" or string.match(value, "^[A-Za-z0-9%.%-]+") ~= value then
    error(styleName .. " must contain one plain print-page label")
  end
  return '<BLOCK bb:type="PAGE_NUM">' .. value .. '</BLOCK>'
end

function Div(s, attr)
    local customStyle = getCustomStyle(attr)
    -- From docx-page-break.lua; FixPageBreak moves it onto the next block.
    if customStyle == "BB Page Break" then
      return '<bb:pageBreak />'
    end
    -- From docx-empty-paragraph.lua; MarkTableSpacers reads and removes it.
    if customStyle == "BB Empty Paragraph" then
      return '<bb:emptyParagraph />'
    end

    if customStyle == "BB Print Page Number"
      or customStyle == "BB Reference Page Number" then
      return pageNumberBlock(s, customStyle)
    end
    local indent = indentStyle(customStyle)
    if indent ~= nil then
      return (string.gsub(s, '<BLOCK bb:type="DEFAULT">',
        '<BLOCK utd:overrideStyle="' .. indent .. '" bb:type="STYLE">'))
    end
    if isListParagraphStyle(customStyle) or isPlainListStyle(customStyle) then
      local item = listItemText(s)
      if string.len(string.gsub(item, '%s+', '')) == 0 then
        return ''
      end

      -- A UEB capitals or typeform passage carries over consecutive "List
      -- Paragraph" paragraphs (Duxbury carries capitals over them but not
      -- over "List" ones); GenericBlockAction reads utd:passageRun.
      local passageRun = ''
      if isListParagraphStyle(customStyle) then
        passageRun = ' utd:passageRun="true"'
      end
      return '<CONTAINER bb:type="LIST" bb:listType="NORMAL" bb:listLevel="0">'
        .. '<BLOCK bb:type="LIST_ITEM" bb:itemLevel="0"' .. passageRun .. '>' .. item .. '</BLOCK>'
        .. '</CONTAINER>'
    end

    local banaStyled = applyBanaStyle(s, customStyle)
    if banaStyled ~= nil then
      return banaStyled
    end

  return s
end

function startsWith(s,p)
    local itDoes = false
    if nil ~= s and nil ~= p and string.len(s) > 0 then
        local itDoes = string.sub(s,1,string.len(p)) == p
    end
    return itDoes
end

function removeGenericTags(item)
    local t = item 
    if nil == t then t = '' end
    t = string.gsub(t,'<.->','')
    if nil == t then t = '' end
    return t
end

function removeTags(item)
  local lists = {}
  local pContainer = '<%s*CONTAINER%s+.->.+</CONTAINER>'
  local pList      = '<LIST>'
  for x in string.gmatch(item,pContainer) do
       table.insert(lists,x)
  end
  local t = string.gsub(item,pContainer,pList)
  t = string.gsub(t,'<BLOCK.->','')
  t = string.gsub(t,'</BLOCK>','')
  t = string.gsub(t,'<utd.->','')
  for i,j in pairs(lists) do
    local escapedJ = j:gsub('%%', '%%%%')  -- Escape any % characters in j
    t = string.gsub(t, pList, escapedJ, 1)
end
return t
end

-- Double Quoted
function DoubleQuoted(content)
   return Str('"' .. content .. '"')
end

-- Single Quoted
function SingleQuoted(content)
   return Str("'" .. content .. "'")
end

-- The following code will produce runtime warnings when you haven't defined
-- all of the functions you need for the custom writer, so it's useful
-- to include when you're working on a writer.
local meta = {}
meta.__index =
  function(_, key)
    io.stderr:write(string.format("WARNING: Undefined function '%s'\n",key))
    return function() return "" end
  end
setmetatable(_G, meta)
)
  if value == nil or string.find(value, "[<>]") then
    error(styleName .. " must contain one plain print-page label")
  end
  value = string.gsub(value, "^%s+", "")
  value = string.gsub(value, "%s+$", "")
  if value == "" or string.match(value, "^[A-Za-z0-9%.%-]+$") == nil then
    error(styleName .. " must contain one plain print-page label")
  end
  return '<BLOCK bb:type="PAGE_NUM">' .. value .. '</BLOCK>'
end

function Div(s, attr)
    local customStyle = getCustomStyle(attr)
    -- From docx-page-break.lua; FixPageBreak moves it onto the next block.
    if customStyle == "BB Page Break" then
      return '<bb:pageBreak />'
    end
    -- From docx-empty-paragraph.lua; MarkTableSpacers reads and removes it.
    if customStyle == "BB Empty Paragraph" then
      return '<bb:emptyParagraph />'
    end

    if customStyle == "BB Print Page Number"
      or customStyle == "BB Reference Page Number" then
      return pageNumberBlock(s, customStyle)
    end
    local indent = indentStyle(customStyle)
    if indent ~= nil then
      return (string.gsub(s, '<BLOCK bb:type="DEFAULT">',
        '<BLOCK utd:overrideStyle="' .. indent .. '" bb:type="STYLE">'))
    end
    if isListParagraphStyle(customStyle) or isPlainListStyle(customStyle) then
      local item = listItemText(s)
      if string.len(string.gsub(item, '%s+', '')) == 0 then
        return ''
      end

      -- A UEB capitals or typeform passage carries over consecutive "List
      -- Paragraph" paragraphs (Duxbury carries capitals over them but not
      -- over "List" ones); GenericBlockAction reads utd:passageRun.
      local passageRun = ''
      if isListParagraphStyle(customStyle) then
        passageRun = ' utd:passageRun="true"'
      end
      return '<CONTAINER bb:type="LIST" bb:listType="NORMAL" bb:listLevel="0">'
        .. '<BLOCK bb:type="LIST_ITEM" bb:itemLevel="0"' .. passageRun .. '>' .. item .. '</BLOCK>'
        .. '</CONTAINER>'
    end

    local banaStyled = applyBanaStyle(s, customStyle)
    if banaStyled ~= nil then
      return banaStyled
    end

  return s
end

function startsWith(s,p)
    local itDoes = false
    if nil ~= s and nil ~= p and string.len(s) > 0 then
        local itDoes = string.sub(s,1,string.len(p)) == p
    end
    return itDoes
end

function removeGenericTags(item)
    local t = item 
    if nil == t then t = '' end
    t = string.gsub(t,'<.->','')
    if nil == t then t = '' end
    return t
end

function removeTags(item)
  local lists = {}
  local pContainer = '<%s*CONTAINER%s+.->.+</CONTAINER>'
  local pList      = '<LIST>'
  for x in string.gmatch(item,pContainer) do
       table.insert(lists,x)
  end
  local t = string.gsub(item,pContainer,pList)
  t = string.gsub(t,'<BLOCK.->','')
  t = string.gsub(t,'</BLOCK>','')
  t = string.gsub(t,'<utd.->','')
  for i,j in pairs(lists) do
    local escapedJ = j:gsub('%%', '%%%%')  -- Escape any % characters in j
    t = string.gsub(t, pList, escapedJ, 1)
end
return t
end

-- Double Quoted
function DoubleQuoted(content)
   return Str('"' .. content .. '"')
end

-- Single Quoted
function SingleQuoted(content)
   return Str("'" .. content .. "'")
end

-- The following code will produce runtime warnings when you haven't defined
-- all of the functions you need for the custom writer, so it's useful
-- to include when you're working on a writer.
local meta = {}
meta.__index =
  function(_, key)
    io.stderr:write(string.format("WARNING: Undefined function '%s'\n",key))
    return function() return "" end
  end
setmetatable(_G, meta)
