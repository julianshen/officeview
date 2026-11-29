import {attr,filterChildren,local,type Context,type Node} from './tree'
const drawable=new Set(['r','wsp','wgp','sp','pic','grpSp','graphicFrame','cxnSp','drawing','c','row','oneCellAnchor','twoCellAnchor','absoluteAnchor'])
const hideKeys=new Set(['hidden','vanish','specVanish','webHidden']),showKeys=new Set(['show','visible']),stateKeys=new Set(['visibility','state'])
const offValues=new Set(['0','false','off']),onValues=new Set(['1','true','on','show','visible']),visibleStates=new Set(['visible','show'])
const flagElements=new Set(['vanish','specVanish','webHidden'])
const own=Object.prototype.hasOwnProperty
function unsafe(key:string,value:string):boolean{
 if(hideKeys.has(key))return !offValues.has(value.trim().toLowerCase())
 if(showKeys.has(key))return !onValues.has(value.trim().toLowerCase())
 if(stateKeys.has(key))return !visibleStates.has(value.trim().toLowerCase())
 return false
}
/** Unknown flags never survive by merely deleting the flag: remove the owning
 * drawable, or refuse the part if a safe drawable boundary cannot be found.
 * One walk per part over a shared ancestor stack; a node's flags are collected
 * (attributes in order, then its own element flag) before any is acted on. */
export function scanVisibility(ctx:Context):void{
 for(const [part,root]of ctx.parts){const removals=new Set<Node>(),path:Node[]=[]
  const visit=(n:Node)=>{
   path.push(n)
   if(!ctx.handled.has(n)){
    let flags:Array<[string,string]>|undefined
    for(const k in n.attrs){
     if(!own.call(n.attrs,k)||k==='xmlns'||k.startsWith('xmlns:'))continue
     const v=n.attrs[k];if(unsafe(local(k),v))(flags??=[]).push([k,v])
    }
    const name=local(n.name)
    if(flagElements.has(name)){const v=attr(n,'val')??'1';if(unsafe(name,v))(flags??=[]).push([n.name,v])}
    if(flags){
     let target:Node|undefined
     for(let i=path.length-1;i>=0;i--)if(drawable.has(local(path[i].name))){target=path[i];break}
     if(!target){const [key,value]=flags[0];throw new Error(`unsupported-format: unowned visibility flag ${n.name} ${key}=${value} in ${part}`)}
     for(const [key,value]of flags){removals.add(target);ctx.diagnostics.push({code:'hidden-unrecognised',part,element:n.name,attr:key,value})}
    }
   }
   for(const child of n.children)visit(child)
   path.pop()
  };visit(root)
  const prune=(n:Node)=>{filterChildren(ctx,part,n,c=>!removals.has(c));n.children.forEach(prune)};if(removals.size)prune(root)
 }
}
