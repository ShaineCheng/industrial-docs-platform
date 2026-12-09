-- Pandoc Lua Filter：将 DocBook 5 警示块规范化为中文工业手册 Word 样式
-- 映射关系：note -> 说明 | caution -> 注意 | warning -> 警告 | important -> 危险

local LABELS = {
  note      = "【说明】",
  caution   = "【注意】",
  warning   = "【警告】",
  important = "【危险】",
  tip       = "【提示】",
}

function Div(el)
  for cls, label in pairs(LABELS) do
    if el.classes:includes(cls) then
      local header = pandoc.Para({ pandoc.Strong({ pandoc.Str(label) }) })
      local blocks = { header }
      for _, b in ipairs(el.content) do
        table.insert(blocks, b)
      end
      -- 使用 BlockQuote 或 Word 模板中的自定义样式（可在 reference.docx 中美化边框与底纹）
      return pandoc.BlockQuote(blocks)
    end
  end
  return nil
end

-- 限制图片在 Word 页面中的最大宽度，避免高清 UI 截图溢出页边距
function Image(img)
  if not img.attributes["width"] then
    img.attributes["width"] = "15cm"
  end
  return img
end
