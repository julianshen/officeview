import { XMLParser, XMLValidator } from 'fast-xml-parser'
export interface Node { name:string; attrs:Record<string,string>; children:Node[]; text?:string }
export interface PolicyDiagnostic {code:'hidden-stripped'|'hidden-unrecognised'|'macros-stripped';part:string;element:string;attr?:string;value?:string}
/** `changed`: the parts an edit effectively changed (B3). Only these are serialized; every other
 * part ships its original bytes. `projectPackage` always supplies it; it is optional only so a
 * hand-built Context (a projector unit test) need not. Edit Nodes only through the helpers below. */
export interface Context {parts:Map<string,Node>;diagnostics:PolicyDiagnostic[];handled:WeakSet<Node>;dropPart(path:string):void;changed?:Set<string>}
export const local=(name:string)=>name.slice(name.lastIndexOf(':')+1)
export function all(root:Node,name:string):Node[]{const result:Node[]=[];const visit=(n:Node)=>{if(local(n.name)===name)result.push(n);n.children.forEach(visit)};visit(root);return result}
export function attr(n:Node,name:string):string|undefined{for(const k in n.attrs)if(local(k)===name)return n.attrs[k];return undefined}
const mark=(ctx:Context,part:string)=>{ctx.changed?.add(part)}
/** Marks `part` only when the value differs (or the key was absent). */
export function setAttr(ctx:Context,part:string,n:Node,key:string,value:string):void{
 if(Object.prototype.hasOwnProperty.call(n.attrs,key)&&n.attrs[key]===value)return
 n.attrs[key]=value;mark(ctx,part)
}
/** Marks `part` only when the key was present. */
export function removeAttr(ctx:Context,part:string,n:Node,key:string):void{
 if(!Object.prototype.hasOwnProperty.call(n.attrs,key))return
 delete n.attrs[key];mark(ctx,part)
}
/** Marks `part` only when the list changes: by length, or by identity at any index. */
export function setChildren(ctx:Context,part:string,n:Node,children:Node[]):void{
 const old=n.children;n.children=children
 if(old.length!==children.length){mark(ctx,part);return}
 for(let i=0;i<old.length;i++)if(old[i]!==children[i]){mark(ctx,part);return}
}
/** `keep` runs exactly once per child, in order (callers carry state and recurse in it). */
export function filterChildren(ctx:Context,part:string,n:Node,keep:(child:Node)=>boolean):void{setChildren(ctx,part,n,n.children.filter(keep))}
/** Removes `target` wherever it occurs under `root` (not `root` itself), walking the whole tree;
 * marks `part` only if some node actually lost a child. */
export function removeDeep(ctx:Context,part:string,root:Node,target:Node):void{
 const visit=(n:Node)=>{if(n.children.includes(target))filterChildren(ctx,part,n,c=>c!==target);for(const c of n.children)visit(c)}
 visit(root)
}
/** Marks `part` only when the text differs; `undefined` removes it. */
export function setText(ctx:Context,part:string,n:Node,text:string|undefined):void{
 const differs=n.text!==text
 if(text===undefined)delete n.text;else n.text=text
 if(differs)mark(ctx,part)
}
const parser=new XMLParser({preserveOrder:true,ignoreAttributes:false,attributeNamePrefix:'',parseTagValue:false,parseAttributeValue:false,trimValues:false,processEntities:true,htmlEntities:false,cdataPropName:'#cdata',commentPropName:'#comment'})
// parseXml's (src/core/xml.ts) parser options; used only to word a refusal as parseXml did.
const messageParser=new XMLParser({ignoreAttributes:false,attributeNamePrefix:'',attributesGroupName:'@attrs',parseAttributeValue:false,parseTagValue:false,trimValues:false,processEntities:true,htmlEntities:{} as unknown as boolean})
// The XML 1.0 Char production. Numeric references to anything else are refused before parsing.
const isXmlChar=(cp:number)=>cp===0x9||cp===0xA||cp===0xD||(cp>=0x20&&cp<=0xD7FF)||(cp>=0xE000&&cp<=0xFFFD)||(cp>=0x10000&&cp<=0x10FFFF)
function checkNumericReferences(xml:string):void{
 // The library validator accepts `&#x0;` and `&#xD800;`, so this class keeps its own scan
 // (the same scan, and message, as the client's parseXml). Comment, CDATA and PI text is skipped.
 const sanitized=xml.replace(/<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<\?[\s\S]*?\?>/g,'')
 const regex=/&#(?:([0-9]+)|[xX]([0-9a-fA-F]+));/g
 let match:RegExpExecArray|null
 while((match=regex.exec(sanitized))!==null){
  const cp=match[1]!==undefined?parseInt(match[1],10):parseInt(match[2],16)
  if(Number.isNaN(cp)||!isXmlChar(cp))throw new Error(`Invalid XML numeric character reference: ${match[0]} (U+${cp.toString(16).toUpperCase()})`)
 }
}
export function readTree(xml:string):Node{
 // One parse per part. The checks below are the ones the client's parseXml ran before its own
 // (second) parse, in the same order and with the same messages; that parse's own throws are a
 // subset of the ordered parse's below (same tokenizer, and the names that differ by option are
 // refused by the validator). policy-tree-rejection.test.ts pins every class.
 if(/<!DOCTYPE|<!ENTITY/i.test(xml))throw new Error('unsupported-format: XML declarations')
 const checked=xml.charCodeAt(0)===0xfeff?xml.slice(1):xml
 checkNumericReferences(checked)
 const check=XMLValidator.validate(checked)
 if(check!==true)throw new Error(`XML validation failed: ${JSON.stringify(check)}`)
 const convert=(items:any[]):Node[]=>{
  const out:Node[]=[]
  for(const item of items)for(const name in item){
   if(name===':@')continue
   const value=item[name]
   if(name==='#text')out.push({name,attrs:{},children:[],text:String(value)})
   else if(name==='#cdata'||name==='#comment'){let text='';for(const v of value as any[])text+=v['#text']??'';out.push({name,attrs:{},children:[],text})}
   else out.push({name,attrs:{...(item[':@']??{})},children:Array.isArray(value)?convert(value):[]})
  }
  return out
 }
 let items:any[]
 try{items=parser.parse(xml)}catch(error){
  // parseXml's own parse used to run first (BOM-stripped text, its options), so its error won
  // when both failed. On this path only, re-run it so the refusal keeps that message (a BOM
  // shifts the positions by one); if it parses, this parse's error stands.
  messageParser.parse(checked)
  throw error
 }
 const root={name:'#document',attrs:{},children:convert(items)}
 let elements=0
 for(const n of root.children)if(!n.name.startsWith('#')&&!n.name.startsWith('?'))elements++
 if(elements!==1)throw new Error('unsupported-format: XML root')
 return root
}
const escape=(s:string)=>s.replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/\r/g,'&#13;')
export function writeTree(n:Node):string{
 if(n.name==='#document')return n.children.map(writeTree).join('')
 if(n.name==='#text')return escape(n.text??'')
 if(n.name==='#cdata')return '<![CDATA['+(n.text??'').replace(/]]>/g,']]]]><![CDATA[>')+']]>'
 if(n.name==='#comment')return '<!--'+(n.text??'')+'-->'
 const attrs=Object.entries(n.attrs).map(([k,v])=>` ${k}="${escape(String(v)).replace(/\n/g,'&#10;').replace(/\t/g,'&#9;')}"`).join('')
 if(n.name.startsWith('?'))return `<${n.name}${attrs}?>`
 return n.children.length?`<${n.name}${attrs}>${n.children.map(writeTree).join('')}</${n.name}>`:`<${n.name}${attrs}/>`
}
