-- Pandoc Lua Filter（DOCX 专用）
-- 1. 将 DocBook 四级警示块映射为带独立 Word custom-style 的区块（说明/注意/警告/危险）
-- 2. 自动为正文章节添加工业手册规范编号（第1章 / 1.1 / 1.1.1），前置页（法律及声明、前言）保持无编号
-- 3. 限制截图最大宽度，避免高清 UI 截图溢出 Word 页边距

local ADMONITIONS = {
  note      = { label = "说明", style = "AdmonitionNote" },
  caution   = { label = "注意", style = "AdmonitionCaution" },
  warning   = { label = "警告", style = "AdmonitionWarning" },
  important = { label = "危险", style = "AdmonitionDanger" },
  tip       = { label = "提示", style = "AdmonitionNote" },
}

local FRONT_MATTER = {
  ["法律及声明"] = true,
  ["前言"] = true,
  ["前言与符号约定"] = true,
  ["符号约定"] = true,
  ["修订历史"] = true,
}

local h1_num, h2_num, h3_num = 0, 0, 0
local in_front_matter = false

function Header(el)
  local text = pandoc.utils.stringify(el.content)

  if el.level == 1 then
    if FRONT_MATTER[text] then
      in_front_matter = true
      return el
    else
      in_front_matter = false
      h1_num = h1_num + 1
      h2_num = 0
      h3_num = 0
      table.insert(el.content, 1, pandoc.Str("第" .. h1_num .. "章 "))
      return el
    end
  end

  if in_front_matter then
    return el
  end

  if el.level == 2 then
    h2_num = h2_num + 1
    h3_num = 0
    table.insert(el.content, 1, pandoc.Str(h1_num .. "." .. h2_num .. " "))
    return el
  elseif el.level == 3 then
    h3_num = h3_num + 1
    table.insert(el.content, 1, pandoc.Str(h1_num .. "." .. h2_num .. "." .. h3_num .. " "))
    return el
  end

  return el
end

function Div(el)
  for cls, cfg in pairs(ADMONITIONS) do
    if el.classes:includes(cls) then
      local blocks = {
        pandoc.Para({ pandoc.Strong({ pandoc.Str("【" .. cfg.label .. "】") }) })
      }
      for _, b in ipairs(el.content) do
        table.insert(blocks, b)
      end
      return pandoc.Div(blocks, pandoc.Attr("", { cls }, { ["custom-style"] = cfg.style }))
    end
  end
  return nil
end

function Image(img)
  local src = img.src or ""
  if src:match("icons/") then
    -- 符号约定表中的警示图标固定为 10mm 宽（与原版手册 9.9mm × 13.1mm 一致）
    img.attributes["width"] = "1.0cm"
    img.attributes["height"] = nil
  elseif not img.attributes["width"] then
    img.attributes["width"] = "14cm"
  end
  return img
end
