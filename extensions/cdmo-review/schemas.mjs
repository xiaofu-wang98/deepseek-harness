// Native dsh parameter specs; business invariants are validated in Python.
const text=(required=false)=>({type:'string',required});
const integer=(required=false)=>({type:'integer',required});
const array=(items,required=false,description)=>({type:'array',items,required,...(description?{description}:{})});
const object=(properties={},required=false,additionalProperties=false)=>({type:'object',properties,required,additionalProperties});
const choice=(values,required=false)=>({type:'string',enum:values,required});
const run={run_id:text(true)};
const sourceCell=object({table_id:text(true),row:integer(true),column:integer(true)});
const lightFinding=object({classification:choice(['confirmed_issue','actionable_confirmation'],true),issue_type:choice(['report_internal','protocol_deviation','reference_report_difference','raw_data_difference']),candidate_id:text(),severity:choice(['major','minor']),
 location:text(),original_text:text(true),data_or_calculation:text(),mismatch:text(true),suggestion:text(true),impact_reason:text()});
const checkpoint=object({project_id:text(true),status:choice(['complete','blocked'],true),findings:array(lightFinding),limitations:array(object({scope:text(true),reason:text(true)}))});

export const schemas={
 list_inputs:{},
 lightweight_open:{report:text(true),protocol:text(),reference_report:text(),raw_data:array(text()),inputs_confirmed:{type:'boolean'}},
 lightweight_read:{...run,global_context:{type:'boolean'},complete_document:{type:'boolean'},project_id:text(),table_id:text(),paragraph_offset:integer(),paragraph_limit:integer(),row_offset:integer(),row_limit:integer(),include_paragraphs:{type:'boolean'},include_relations:{type:'boolean'},raw_source:text(),raw_sheet:text(),raw_terms:array(text()),raw_match_mode:choice(['any','all']),raw_context_rows:integer(),raw_row_start:integer(),raw_limit:integer()},
 lightweight_compute:{...run,operations:array(object({operation:choice(['difference','absolute_difference','relative_change','ratio','rrt','mean','sd_sample','sd_population','rsd_sample','rsd_population','min','max','range'],true),cells:array(sourceCell,true)}),true)},
 lightweight_save:{...run,project_id:text(),status:choice(['complete','blocked']),findings:array(lightFinding),limitations:array(object({scope:text(true),reason:text(true)})),items:array(checkpoint)},
 lightweight_finalize:run
};

function omitOptionalRequired(value){
 if(!value||typeof value!=='object')return;
 if(value.required===false)delete value.required;
 for(const nested of Object.values(value))omitOptionalRequired(nested);
}
omitOptionalRequired(schemas);
