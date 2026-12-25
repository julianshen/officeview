/// <reference path="../../src/types/pako-zlib.d.ts" />
import JSZip from 'jszip'
import {crc32,inflateRawSync} from 'node:zlib'
import {posix} from 'node:path'
import {OfficePackage} from '../../src/core/zip'
import {xmlNodeFromOrdered,xmlTrackingHints,type XmlNode,type XmlTrackingHints} from '../../src/core/xml'
import {all,attr,filterChildren,readTree,removeDeep,writeTree,type Context,type Node,type PolicyDiagnostic} from './policy/tree'
import {projectDocx} from './policy/docx'
import {projectPptx} from './policy/pptx'
import {projectXlsx,purgeUnusedSharedStrings} from './policy/xlsx'
import {scanVisibility} from './policy/visibility-scan'
export type {PolicyDiagnostic} from './policy/tree'
export type Format='docx'|'xlsx'|'pptx'
export class PolicyError extends Error {readonly code='unsupported-format';constructor(cause?:unknown){super(`unsupported-format${cause instanceof Error?`: ${cause.message}`:''}`)}}

/** The main part's content type, by format: the document, its template (for PowerPoint also its show) and the
 * macro-enabled variant of each. A macro-enabled upload is admitted; its macros never run, and `visible-only`
 * strips them (see `dropMacros`). */
const OOXML='application/vnd.openxmlformats-officedocument.'
const MAIN_TYPES:Record<Format,ReadonlySet<string>>={
 docx:new Set([`${OOXML}wordprocessingml.document.main+xml`,`${OOXML}wordprocessingml.template.main+xml`,'application/vnd.ms-word.document.macroEnabled.main+xml','application/vnd.ms-word.template.macroEnabledTemplate.main+xml']),
 xlsx:new Set([`${OOXML}spreadsheetml.sheet.main+xml`,`${OOXML}spreadsheetml.template.main+xml`,'application/vnd.ms-excel.sheet.macroEnabled.main+xml','application/vnd.ms-excel.template.macroEnabled.main+xml']),
 pptx:new Set([`${OOXML}presentationml.presentation.main+xml`,`${OOXML}presentationml.template.main+xml`,`${OOXML}presentationml.slideshow.main+xml`,'application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml','application/vnd.ms-powerpoint.template.macroEnabled.main+xml','application/vnd.ms-powerpoint.slideshow.macroEnabled.main+xml']),
}

/** Macro parts never travel under `visible-only`: the VBA project, its signature and Word's VBA data, found by their
 * relationship type from any part and by their conventional names. (Excel 4.0 macro sheets leave with their workbook
 * entry in `projectXlsx`.) Each dropped part is a `macros-stripped` diagnostic. */
const MACRO_REL=/\/(?:vbaProject|vbaProjectSignature\w*|wordVbaData)$/
const MACRO_PATH=/(?:^|\/)(?:vbaProject(?:Signature\w*)?\.bin|vbaData\.xml)$/i
function dropMacros(ctx:Context,paths:Iterable<string>):void{
 const found=new Set<string>()
 for(const path of paths)if(MACRO_PATH.test(path))found.add(path)
 for(const [path,tree]of ctx.parts){
  if(!path.endsWith('.rels'))continue
  const base=path==='_rels/.rels'?'':posix.dirname(path).replace(/(?:^|\/)\_rels$/,'')
  for(const n of all(tree,'Relationship')){
   if(attr(n,'TargetMode')==='External'||!MACRO_REL.test(attr(n,'Type')??''))continue
   const target=attr(n,'Target')??''
   found.add(target.startsWith('/')?target.slice(1):posix.normalize(posix.join(base,target)))
  }
 }
 for(const path of found){ctx.dropPart(path);ctx.diagnostics.push({code:'macros-stripped',part:path,element:'vbaProject'})}
}

/** Synchronous, bounded inspection of the original ZIP directory. Admission
 * reads only content types; projection subsequently validates all XML parts. */
export function admit(bytes:Uint8Array):{ok:true;format:Format}|{ok:false;code:'unsupported-format'}{
 try{
  const view=new DataView(bytes.buffer,bytes.byteOffset,bytes.byteLength),u16=(p:number)=>view.getUint16(p,true),u32=(p:number)=>view.getUint32(p,true)
  let end=-1;for(let i=bytes.length-22;i>=Math.max(0,bytes.length-65557);i--)if(u32(i)===0x06054b50&&i+22+u16(i+20)===bytes.length){end=i;break}
  if(end<0||u16(end+4)!==0||u16(end+6)!==0||u16(end+8)!==u16(end+10))throw Error('zip')
  const count=u16(end+10),size=u32(end+12);let at=u32(end+16);const limit=at+size
  if(count===65535||limit>end)throw Error('zip64/directory')
  const entries=new Map<string,{offset:number;size:number;method:number;flags:number}>(),decoder=new TextDecoder('utf-8',{fatal:true})
  for(let i=0;i<count;i++){
   if(at+46>limit||u32(at)!==0x02014b50)throw Error('directory')
   const len=u16(at+28),extra=u16(at+30),comment=u16(at+32),next=at+46+len+extra+comment
   if(next>limit)throw Error('directory bounds')
   const name=decoder.decode(bytes.subarray(at+46,at+46+len))
   if(entries.has(name)||name.includes('\\')||name.startsWith('/')||name.split('/').includes('..'))throw Error('ambiguous path')
   entries.set(name,{offset:u32(at+42),size:u32(at+20),method:u16(at+10),flags:u16(at+8)});at=next
  }
  if(at!==limit||entries.has('mimetype'))throw Error('not OOXML')
  const entry=entries.get('[Content_Types].xml');if(!entry||entry.flags&1)throw Error('no content types')
  const p=entry.offset;if(u32(p)!==0x04034b50)throw Error('local header')
  const start=p+30+u16(p+26)+u16(p+28);if(start+entry.size>limit)throw Error('part bounds')
  const compressed=bytes.subarray(start,start+entry.size),cap=1024*1024
  const data=entry.method===8?inflateRawSync(compressed,{maxOutputLength:cap}):entry.method===0&&compressed.length<=cap?compressed:undefined
  if(!data)throw Error('compression')
  const ct=readTree(decoder.decode(data)),formats:Array<[Format,string]>=[['docx','word/document.xml'],['xlsx','xl/workbook.xml'],['pptx','ppt/presentation.xml']]
  const matches=formats.filter(([format,path])=>entries.has(path)&&all(ct,'Override').some(n=>attr(n,'PartName')===`/${path}`&&MAIN_TYPES[format].has(attr(n,'ContentType')??'')))
  if(matches.length!==1)throw Error('main part');return{ok:true,format:matches[0][0]}
 }catch{return{ok:false,code:'unsupported-format'}}
}

const STORE='\x00\x00',DEFLATE='\x08\x00'
/** JSZip 3.10's loaded-entry record (`CompressedObject`): the declared sizes and CRC are the upload's, untrusted. */
type CompressedEntry={compressedSize:number;uncompressedSize:number;crc32:number;compression:{magic:string};compressedContent:Uint8Array}

/**
 * The entry's original compressed stream, only when it provably holds exactly `bytes` (the bytes the strip read and
 * inspected): its method is STORE or DEFLATE, its declared size and CRC-32 are those of `bytes`, and its stored data is
 * `bytes` or a complete raw DEFLATE stream that zlib inflates, consuming every byte, to `bytes`. A reader therefore
 * gets the inspected bytes from it, and a CRC-checking reader verifies them. Otherwise undefined: the part is
 * compressed afresh. Reads JSZip 3.10 internals: if they change, the shape check sends every part down that path, and
 * the caller refuses a stream JSZip did not keep as one.
 */
function originalStream(pkg:OfficePackage,path:string,bytes:Uint8Array):CompressedEntry|undefined{
 const data=(pkg.entry(path) as unknown as {_data?:Partial<CompressedEntry>}|null)?._data
 if(!data||bytes.byteLength===0)return
 const {compressedSize,uncompressedSize,crc32:declared,compression,compressedContent:content}=data
 if(!(content instanceof Uint8Array)||compressedSize!==content.byteLength||uncompressedSize!==bytes.byteLength)return
 if(typeof declared!=='number'||declared>>>0!==crc32(bytes))return
 if(compression?.magic===STORE)return Buffer.from(content.buffer,content.byteOffset,content.byteLength).equals(bytes)?data as CompressedEntry:undefined
 if(compression?.magic!==DEFLATE)return
 let inflated:{buffer:Buffer;engine:{bytesWritten:number}}
 try{inflated=inflateRawSync(content,{info:true,maxOutputLength:bytes.byteLength+1}) as unknown as typeof inflated}catch{return}
 return inflated.engine.bytesWritten===content.byteLength&&inflated.buffer.equals(bytes)?data as CompressedEntry:undefined
}

/** Projection options. `seedXml` (off by default): under `visible-only`, hand the projected package `parseXml`-equal
 * trees for the xlsx worksheets and shared strings the strip passed through byte-identical, so the first `xml()` of
 * each reads no text (Part D, D2). Only a caller whose next step is the one parse that should consume them opts in. */
export interface ProjectOptions {seedXml?:boolean}
export async function projectPackage(pkg:OfficePackage,format:Format,contentPolicy:'visible-only'|'full',o:ProjectOptions={}):Promise<{pkg:OfficePackage;contentPolicyId:string;diagnostics:PolicyDiagnostic[]}>{
 return project(pkg,format,contentPolicy,undefined,o.seedXml===true)
}

type ProjectionHooks={onTrees(parts:ReadonlyMap<string,Node>,changed:ReadonlySet<string>):void;onZip?(archive:Uint8Array,recompressed:readonly string[]):void}
/** TEST-ONLY seam (no production caller): `projectPackage` under `visible-only`, with `onTrees` called
 * once at the end, before serialization, with every surviving XML tree and the set of parts an edit
 * marked (it may include parts dropped later). The B3 differential test compares each tree's
 * serialization with its read-time one to prove no part changed unmarked. `onZip`, when given, receives the generated archive
 * and the parts compressed afresh (every other part kept its original compressed stream, B6). */
export function projectPackageForTests(pkg:OfficePackage,format:Format,hooks:ProjectionHooks,o:ProjectOptions={}){
 return project(pkg,format,'visible-only',hooks,o.seedXml===true)
}

/** The xlsx parts `parseXlsx` reads through `xml()` and the projection may hand over already parsed (D2). */
const SEEDABLE=/^(?:xl\/worksheets\/[^/]+\.xml|xl\/sharedStrings\.xml)$/
/** `parseXml`'s tree for a part the strip passed through byte-identical, or undefined: the converter declined or threw,
 * and the package parses the bytes as before. Seeding is an optimisation, so it never turns into a refusal. */
function converted(tree:Node,hints:XmlTrackingHints):XmlNode|undefined{try{return xmlNodeFromOrdered(tree,hints)}catch{return undefined}}

async function project(pkg:OfficePackage,format:Format,contentPolicy:'visible-only'|'full',hooks:ProjectionHooks|undefined,seed:boolean):Promise<{pkg:OfficePackage;contentPolicyId:string;diagnostics:PolicyDiagnostic[]}>{
 if(contentPolicy==='full')return{pkg,contentPolicyId:'full@1',diagnostics:[]}
 if(contentPolicy!=='visible-only'||!['docx','xlsx','pptx'].includes(format))throw new PolicyError()
 try{
  const parts=new Map<string,Node>(),read=new Map<string,Node>(),original=new Map<string,Uint8Array>(),removed=new Set<string>(),changed=new Set<string>(),diagnostics:PolicyDiagnostic[]=[]
  // Only the hints are kept from a seedable part's text (D3). A part starting with a BOM is left out: the strip decodes
  // past one BOM and validates past a second, while parseXml strips one from the package's text.
  const hints=new Map<string,XmlTrackingHints>(),passed:string[]=[]
  let remaining=96*1024*1024
  for(const path of pkg.paths()){
   const bytes=await pkg.bytes(path,remaining);if(!bytes)throw Error('missing part');remaining-=bytes.byteLength;original.set(path,bytes)
   if(/\.(?:xml|rels)$/i.test(path)){
    const text=new TextDecoder('utf-8',{fatal:true}).decode(bytes),tree=readTree(text);parts.set(path,tree);read.set(path,tree)
    if(seed&&format==='xlsx'&&SEEDABLE.test(path)&&!(bytes[0]===0xef&&bytes[1]===0xbb&&bytes[2]===0xbf))hints.set(path,xmlTrackingHints(text))
   }
  }
  const ctx:Context={parts,diagnostics,handled:new WeakSet(),changed,dropPart(path){removed.add(path);parts.delete(path);const rel=posix.join(posix.dirname(path),'_rels',posix.basename(path)+'.rels');removed.add(rel);parts.delete(rel)}}
  // customXml/ holds data-store items (e.g. SharePoint schema metadata with
  // `ma:hidden`); no painter reads them, so they never travel (§6.4).
  for(const path of [...original.keys()])if(/^customXml\//i.test(path))ctx.dropPart(path)
  dropMacros(ctx,original.keys())
  if(format==='docx')projectDocx(ctx);else if(format==='xlsx')projectXlsx(ctx);else projectPptx(ctx)
  // Delete relationships/content-types to removed parts, not merely their bytes.
  for(const [path,tree]of parts){
   if(path.endsWith('.rels')){
    const base=path==='_rels/.rels'?'':posix.dirname(path).replace(/(?:^|\/)\_rels$/,'')
    for(const n of all(tree,'Relationship')){if(attr(n,'TargetMode')==='External')continue;const target=attr(n,'Target')??'',resolved=target.startsWith('/')?target.slice(1):posix.normalize(posix.join(base,target))
     if(removed.has(resolved))removeDeep(ctx,path,tree,n)
    }
   }
   if(path==='[Content_Types].xml')tree.children.forEach(root=>filterChildren(ctx,path,root,n=>!removed.has((attr(n,'PartName')??'').replace(/^\//,''))))
  }
  scanVisibility(ctx)
  if(format==='xlsx')purgeUnusedSharedStrings(ctx)
  // Fail closed: a mark on a part that is neither kept nor dropped names no part (a mistyped path).
  for(const path of changed)if(!parts.has(path)&&!removed.has(path))throw Error(`edit marked an unknown part ${path}`)
  hooks?.onTrees(parts,changed)
  const zip=new JSZip(),recompressed:string[]=[]
  for(const [path,bytes]of original){if(removed.has(path))continue;const tree=parts.get(path)
   if(tree===undefined&&read.has(path))throw Error(`part ${path} left the projection without dropPart`)
   // Only an effectively edited part is serialized, once; untouched XML ships its original bytes
   // (declarations and comments included). A tree replaced wholesale counts as edited.
   if(tree!==undefined&&(changed.has(path)||tree!==read.get(path))){zip.file(path,writeTree(tree));recompressed.push(path);continue}
   // From here the part ships the bytes read above, so its unchanged tree describes them.
   if(tree!==undefined&&hints.has(path))passed.push(path)
   // An untouched part keeps its original compressed stream when that stream provably holds the bytes read above.
   const stream=originalStream(pkg,path,bytes)
   if(!stream){zip.file(path,bytes);recompressed.push(path);continue}
   // JSZip's typings omit the loaded-entry record its fileAdd accepts (lib/object.js).
   ;(zip as unknown as {file(path:string,data:CompressedEntry,o:JSZip.JSZipFileOptions):JSZip}).file(path,stream,{binary:true,compression:stream.compression.magic===STORE?'STORE':'DEFLATE'})
   // JSZip keeps a CompressedObject as is; anything else would be taken as content, so fail closed.
   if((zip.file(path) as unknown as {_data?:unknown}|null)?._data!==stream)throw Error(`part ${path} lost its compressed stream`)
  }
  const archive=await zip.generateAsync({type:'uint8array',compression:'DEFLATE'})
  hooks?.onZip?.(archive,recompressed)
  const out=await OfficePackage.load(archive)
  for(const path of passed){const node=converted(parts.get(path)!,hints.get(path)!);if(node)out.seedXml(path,node)}
  return{pkg:out,contentPolicyId:'visible-only@1',diagnostics}
 }catch(error){if(error instanceof PolicyError)throw error;throw new PolicyError(error)}
}
