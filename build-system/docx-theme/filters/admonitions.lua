-- Pandoc Lua Filter（DOCX 专用）
-- 1. 将 DocBook 四级警示块对齐原版 BOCHU 样式：红色粗体「说明：/注意：/警告：/危险：」与正文同行，外包上下细线无底纹样式
-- 2. 自动为正文章节添加规范编号（第1章 / 1.1 / 1.1.1），前置页（法律及声明、前言）保持无编号
-- 3. 限制符号图标宽度为 1.0cm、普通截图最大宽度为 14cm

local ADMONITIONS = {
  note      = { label = "说明", style = "AdmonitionNote" },
  caution   = { label = "注意", style = "AdmonitionCaution" },
  warning   = { label = "警告", style = "AdmonitionWarning" },
  important = { label = "危险", style = "AdmonitionDanger" },
  tip       = { label = "说明", style = "AdmonitionNote" },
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
      local label_span = pandoc.Span(
        { pandoc.Strong({ pandoc.Str(cfg.label .. "：") }) },
        pandoc.Attr("", { "admonition-label" }, { ["custom-style"] = "AdmonitionLabel" })
      )
      -- 递归将红色标签“说明：/注意：/警告：/危险：”插入到警示块内第一个正文段落的开头（与正文同行）
      local inserted = false
      local function prepend_to_first_para(blocks)
        local out = {}
        for _, b in ipairs(blocks) do
          if not inserted and (b.t == "Para" or b.t == "Plain") then
            local inlines = { label_span }
            for _, inl in ipairs(b.content) do
              table.insert(inlines, inl)
            end
            table.insert(out, pandoc.Para(inlines))
            inserted = true
          elseif not inserted and b.t == "Div" then
            if b.classes:includes("title") then
              -- 跳过 DocBook 自动生成的重复标题 div
            else
              local inner = prepend_to_first_para(b.content)
              for _, ib in ipairs(inner) do
                table.insert(out, ib)
              end
            end
          else
            table.insert(out, b)
          end
        end
        return out
      end

      local blocks = prepend_to_first_para(el.content)
      if not inserted then
        table.insert(blocks, 1, pandoc.Para({ label_span }))
      end
      return pandoc.Div(blocks, pandoc.Attr("", { cls }, { ["custom-style"] = cfg.style }))
    end
  end
  return nil
end

function Image(img)
  local src = img.src or ""
  if src:match("icons/") then
    img.attributes["width"] = "1.0cm"
    img.attributes["height"] = nil
  elseif not img.attributes["width"] then
    img.attributes["width"] = "14cm"
  end
  return img
end
