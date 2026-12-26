"""Offline, conservative output projection and validation. Never resolve external URLs."""
import re, math
from copy import deepcopy

def fields(value):
    if isinstance(value,str):return [value] if re.fullmatch(r'[^\s,;]+',value) else []
    if isinstance(value,list):
        names=[]
        for v in value:
            if isinstance(v,dict):v=v.get('name') or v.get('field') or v.get('key')
            if isinstance(v,str) and v:names.append(v)
        return names
    if isinstance(value,dict):return list(value)
    return []

TYPES={'string','number','integer','boolean','object','array','null'}
FIELD_KEYS=('fields','required_fields','result_fields','output_fields')

def _field(desc):
    # A bare description is a field hint; only JSON primitive type names
    # imply a type. An explicit schema, including a boolean one, is retained.
    if isinstance(desc,(dict,bool)):return desc
    if isinstance(desc,str) and desc.lower().strip() in TYPES:return {'type':desc.lower().strip()}
    return {}

def normalize(raw):
    """Keep wrapper restrictions and both required-field and JSON Schema forms."""
    s=deepcopy(raw)
    wrappers=[]
    while isinstance(s,dict):
        match=next((k for k in ('json_schema','schema','result.json','result_schema') if isinstance(s.get(k),(list,dict))),None)
        if not match:break
        inner=s.pop(match)
        wrappers.append(s)
        s=inner
    if isinstance(s,list):s={'fields':s}
    if not isinstance(s,dict):
        if s is None:return {}
        return {'type':'object','required':fields(s),'x-review':['check textual or boolean contract']}
    conflicts=[]
    base_keys={'properties','required','type','additionalProperties','oneOf','anyOf','allOf','not','$ref','const','enum','minProperties','maxProperties'}
    if not set(s).intersection(base_keys.union(FIELD_KEYS)):
        inferred={k:v for k,v in s.items() if k not in ('description','example','examples','format','$schema','title')}
        if inferred:s={'fields':inferred}
    hints=[]
    for layer in [s]+list(reversed(wrappers)):
        for key in FIELD_KEYS:
            if key in layer:hints.append(layer.pop(key))
        if layer is s:continue
        for key,v in layer.items():
            if key in ('name','description','title','strict','version','file','path','filename','format','example','examples'):continue
            if key=='required':
                s[key]=list(dict.fromkeys(fields(s.get(key))+fields(v)))
            elif key=='properties' and isinstance(v,dict):
                props=s.setdefault(key,{})
                for field,desc in v.items():
                    if props.setdefault(field,desc)!=desc:conflicts.append('wrapper property '+field)
            elif key in base_keys or key.startswith('$') or key=='definitions':
                if s.setdefault(key,v)!=v:conflicts.append('wrapper constraint '+key)
            elif key in ('if','then','else','dependentRequired','patternProperties','unevaluatedProperties'):
                conflicts.append('wrapper constraint '+key)
    required=fields(s.get('required'))
    props=s.get('properties',{})
    if not isinstance(props,dict):
        conflicts.append('malformed properties')
        props={}
    if 'required' in s and not isinstance(s['required'],list):
        conflicts.append('malformed required')
    for spec in hints:
        names=fields(spec)
        if spec and not names:conflicts.append('unreadable field list')
        if isinstance(spec,list) and len(spec)!=len(names):conflicts.append('unreadable field entry')
        for n,key in enumerate(names):
            desc=spec.get(key) if isinstance(spec,dict) else (spec[n] if isinstance(spec,list) else None)
            if not isinstance(desc,dict) or desc.get('required') is not False:required.append(key)
            if isinstance(desc,dict):
                if isinstance(spec,list):desc={k:v for k,v in desc.items() if k not in ('name','field','key')}
                if type(desc.get('required')) is bool:desc.pop('required')
            rule=_field(desc if not isinstance(spec,list) or isinstance(desc,dict) else None)
            if key not in props:props[key]=rule
            elif rule and rule!=props[key]:
                if isinstance(rule,dict) and isinstance(props[key],dict):
                    for k,v in rule.items():
                        if props[key].setdefault(k,v)!=v:conflicts.append('field '+key)
                else:conflicts.append('field '+key)
    if props or 'properties' in s:s['properties']=props
    if required or 'required' in s:s['required']=list(dict.fromkeys(required))
    if conflicts:s['x-review']=conflicts
    return s

def contract_keys(c):
    s=normalize(c)
    return list(dict.fromkeys(list(s.get('properties',{}))+fields(s.get('required'))))

def project(value,s):
    """Only remove additional fields when the contract explicitly forbids them."""
    if not isinstance(s,dict):return value
    if isinstance(value,dict):
        props=s.get('properties',{})
        return {k:project(v,props.get(k,{})) for k,v in value.items() if k in props or s.get('additionalProperties') is not False}
    if isinstance(value,list):return [project(x,s.get('items')) for x in value]
    return value

def enum_status(s,state,custom=None):
    allowed=(s.get('properties',{}).get('status') or {})
    if not isinstance(allowed,dict):return state
    options=allowed.get('enum',[])
    if not options:return state
    mapping={'ok':['ok','success','completed','complete','passed','done','成功','完成'],
             'partial':['partial','incomplete','needs_review','partial_success','warning','部分完成','待复核'],
             'failed':['failed','failure','error','失败']}
    choices=mapping[state]
    if custom and custom.get(state) in options:
        label=custom[state]
        if not any(str(label).casefold() in vals for key,vals in mapping.items() if key!=state):return label
    for group in ([choices,mapping['failed']] if state=='partial' else [choices]):
        for v in options:
            if str(v).casefold() in group:return v
    return state

def _key(value):
    """JSON treats 1 and 1.0 as equal, and distinguishes both from true."""
    if isinstance(value,dict):return ('object',tuple((k,_key(v)) for k,v in sorted(value.items())))
    if isinstance(value,list):return ('array',tuple(map(_key,value)))
    return ('boolean' if type(value)==bool else 'value',value)

def validate_type(value,schema,loc,problems,root=None,depth=0):
    """Validate a portable subset. Unsupported constraints fail closed for manual review."""
    def flag(msg):problems.append(loc+': '+msg)
    if schema is False:flag('disallowed value');return
    if schema is True:return
    if not isinstance(schema,dict) or depth>64:flag('invalid or recursive schema');return
    if root is None:root=schema
    def check(v,s,name,sink=problems):validate_type(v,s,name,sink,root,depth+1)
    known={'$schema','$id','$defs','definitions','$ref','$comment','description','title','examples','example','default','type','enum','const','properties','additionalProperties','required','items','minItems','maxItems','uniqueItems','minProperties','maxProperties','minLength','maxLength','minimum','maximum','exclusiveMinimum','exclusiveMaximum','pattern','allOf','anyOf','oneOf','not','readOnly','writeOnly'}
    unsupported=set(schema)-known
    if unsupported:flag('review unsupported constraints '+', '.join(sorted(unsupported))+(' '+str(schema['x-review']) if 'x-review' in schema else ''))
    if '$ref' in schema:
        ref=schema['$ref']
        if not isinstance(ref,str) or not ref.startswith('#/'):flag('unsupported reference');return
        refschema=root
        try:
            for part in ref[2:].split('/'):refschema=refschema[part.replace('~1','/').replace('~0','~')]
        except (KeyError,TypeError):flag('unresolved reference');return
        check(value,refschema,loc)
    for key in ('allOf','anyOf','oneOf','not'):
        if key not in schema:continue
        options=[schema[key]] if key=='not' else schema[key]
        matches=0
        for branch in options:
            errs=[]
            check(value,branch,loc,errs)
            if not errs:matches+=1
            for err in errs:
                if key=='allOf' or any(x in err for x in ('unsupported','unresolved reference','recursive schema')):problems.append(err)
        if not {'allOf':matches==len(options),'anyOf':matches>0,'oneOf':matches==1,'not':matches==0}[key]:flag(key+' mismatch')
    kind=schema.get('type')
    types={'string':type(value)==str,'number':type(value) in (float,int),'integer':type(value)==int or type(value)==float and value.is_integer(),'boolean':type(value)==bool,'null':value is None,'array':isinstance(value,list),'object':isinstance(value,dict)}
    if kind is not None and not any(types.get(v,False) for v in (kind if isinstance(kind,list) else [kind])):
        flag('expected '+str(kind));return
    equal=lambda v:_key(value)==_key(v)
    if 'enum' in schema and not any(equal(v) for v in schema['enum']):flag('not in enum')
    if 'const' in schema and not equal(schema['const']):flag('wrong constant')
    if type(value) in (float,int):
        if not math.isfinite(value):flag('non-finite number')
        for k,pred in [('minimum',lambda x:value<x),('maximum',lambda x:value>x),('exclusiveMinimum',lambda x:value<=x),('exclusiveMaximum',lambda x:value>=x)]:
            if k in schema and pred(schema[k]):flag(k+' not met')
    if isinstance(value,(str,list,dict)):
        which='Length' if isinstance(value,str) else 'Items' if isinstance(value,list) else 'Properties'
        if len(value)<schema.get('min'+which,0) or len(value)>schema.get('max'+which,math.inf):flag('invalid '+which)
    if isinstance(value,str) and schema.get('pattern') and not re.search(schema['pattern'],value):flag('pattern mismatch')
    if isinstance(value,dict):
        for k in schema.get('required',[]):
            if k not in value:problems.append(f'{loc}.{k}: omitted')
            elif value[k] is None and k not in schema.get('properties',{}):problems.append(f'{loc}.{k}: unresolved field')
        props=schema.get('properties',{})
        for k,v in value.items():
            child=props.get(k,schema.get('additionalProperties',True))
            check(v,child,loc+'.'+k)
    if isinstance(value,list):
        if schema.get('uniqueItems') and len({_key(v) for v in value})<len(value):flag('non-unique items')
        if 'items' in schema:
            for i,v in enumerate(value):check(v,schema['items'],f'{loc}[{i}]')
