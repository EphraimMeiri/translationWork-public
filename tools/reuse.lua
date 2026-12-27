function Span(el)
  el.attributes.dir = nil
  if #el.attributes == 0 and #el.classes == 0 and el.identifier == "" then return el.content end
  return el
end
function Pandoc(doc)
  local title=doc.meta.title
  if title and pandoc.utils.stringify(title) ~= '' then
    doc.blocks:insert(1,pandoc.Header(1,title))
    doc.meta.title=nil  -- otherwise a note on the title is written twice
  end
  return doc
end
