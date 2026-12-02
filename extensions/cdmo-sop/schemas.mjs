const text = {type: 'string'};
const integer = {type: 'integer'};
const choice = (...values) => ({type: 'string', enum: values});
const array = items => ({type: 'array', items});
const oneOf = (...valueSchemas) => ({oneOf: valueSchemas});
const required = value => ({...value, required: true});
const run = {run_id: required(text)};
const target = choice('sop', 'record');

export const schemas = {
  sop_list_assets: {},
  sop_open_session: {
    source_docx: text, extra_pptx: oneOf(text, array(text)), sop_template_docx: text,
    record_template_docx: text, project_code: text, sop_doc_no: text, record_doc_no: text, resume_run_id: text,
  },
  sop_read_source: {
    ...run, file_alias: required(text), mode: required(choice('outline', 'paragraphs', 'table', 'slide', 'search')),
    index_or_range: oneOf(integer, text), offset: integer, limit: integer, keyword: text, keywords: array(text), text_offset: integer,
  },
  sop_get_template_map: {...run, target: choice('sop', 'record', 'all'), offset: integer,
    limit: integer, include_protected: {type: 'boolean'}},
  sop_fill_slot: {
    ...run, target: required(target), slot_id: required(text), action: required(choice('fill', 'missing_manual', 'keep_template')),
    content: oneOf(text, array(array(text))), source_refs: array(text), source_quote: text,
    missing_reason: text, linked_sop_slot_id: text, linked_sop_cell: array(integer),
  },
  sop_finalize_bundle: run,
};

export const descriptions = {
  sop_list_assets: '列出本地候选 Word/PPT 证据和 SOP/R01 模板。页面上传已标明角色时，可直接使用消息中的路径开启编制。',
  sop_open_session: '选择报告和同方法模板开启草稿，初次需提供 source_docx、sop_template_docx、project_code；或者只传 resume_run_id 恢复草稿。',
  sop_read_source: '按目录、段落、表格行或 PPT 页分页定位证据。表格可用 table_refs 中的 source_ref，搜索支持 keywords 和中英同义词。检查 has_images 与 revision_pending。',
  sop_get_template_map: '分页读取主 SOP/R01 槽位、模板结构、保护范围与统计。',
  sop_fill_slot: 'fill 必须有证据，R01 方法值继承主 SOP。missing_manual 将原因和来源写入 Word 批注，正文留空标黄。keep_template 仅用于固定模板项。',
  sop_finalize_bundle: '检查未处理槽位，校验并发布草稿和离线回放。',
};
