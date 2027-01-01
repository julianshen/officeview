// Prints what macOS decodes for every byte sequence of one of its legacy text
// encodings, as UTF-16 units in hex joined by "+", empty where it refuses.
// Run on a Mac; nothing is written and no application is opened:
//   osascript -l JavaScript scripts/mac-codepage-table.jxa.js 2 0 0       single bytes, line "S:"
//   osascript -l JavaScript scripts/mac-codepage-table.jxa.js 2 129 255   lead bytes 81-FF, trail bytes 30-FF
// The first argument is a CFStringEncoding; 2 is kCFStringEncodingMacChineseTrad.
ObjC.import('Foundation');
function b64(a){var c='ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/',o='';for(var i=0;i<a.length;i+=3){var x=a[i],y=a[i+1],z=a[i+2];o+=c[x>>2]+c[((x&3)<<4)|((y||0)>>4)]+(y===undefined?'=':c[((y&15)<<2)|((z||0)>>6)])+(z===undefined?'=':c[z&63]);}return o}
function dec(bytes,enc){var d=$.NSData.alloc.initWithBase64EncodedStringOptions(b64(bytes),0);var s=$.NSString.alloc.initWithDataEncoding(d,enc);if(s.isNil())return '';var j=ObjC.unwrap(s);var r=[];for(var i=0;i<j.length;i++)r.push(j.charCodeAt(i).toString(16));return r.join('+')}
function run(argv){var enc=$.CFStringConvertEncodingToNSStringEncoding(parseInt(argv[0]));var lo=parseInt(argv[1]),hi=parseInt(argv[2]);var out=[];
if(lo===0){var r=[];for(var b=0;b<256;b++)r.push(dec([b],enc));out.push('S:'+r.join(','));}
else for(var l=lo;l<=hi;l++){var r=[];for(var t=0x30;t<=0xff;t++)r.push(dec([l,t],enc));out.push(l.toString(16)+':'+r.join(','));}
return out.join('\n')}
