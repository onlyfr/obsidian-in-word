import {expect,it,vi} from 'vitest';
import {downloadCommunityPlugin,fetchCommunityCatalog,parseCommunityCatalog,releaseManifest,searchCommunityPlugins} from '../src/plugins/community';

const item={id:'example',name:'Example',author:'Maker',description:'Math editor tools',repo:'maker/example'};
const release={tag_name:'1.2.3',draft:false,prerelease:false,assets:[{id:1,name:'manifest.json',size:100},{id:2,name:'main.js',size:100}]};
const json=(value:unknown)=>new Response(JSON.stringify(value));
it('searches official catalog text with all terms and permits existing legacy IDs/repos',()=>{
 const items=parseCommunityCatalog([item,{...item,id:'legacy.id',repo:'maker/-legacy'}]);
 expect(searchCommunityPlugins(items,'MAKER math')).toHaveLength(2);expect(searchCommunityPlugins(items,'not-there')).toEqual([]);
 expect(()=>parseCommunityCatalog([item,{...item}])).toThrow();
 for(const repo of ['maker/../target','https://evil.test/a','maker/..','maker/repo?x'])expect(()=>parseCommunityCatalog([{...item,repo}])).toThrow();
});
async function fixture(id='example',offline=false) {
 const files=[JSON.stringify({id,name:'Example',version:'1.2.3'}),'globalThis.unexpectedExecution=true;'];
 const assets=await Promise.all(release.assets.map(async(asset,i)=>{
   const bytes=new TextEncoder().encode(files[i]);
   const hash=new Uint8Array(await crypto.subtle.digest('SHA-256',bytes));
   const digest='sha256:'+Array.from(hash,b=>b.toString(16).padStart(2,'0')).join('');
   return {...asset,size:bytes.length,digest};
 }));
 return vi.fn(async(url:RequestInfo|URL)=>{
   if(String(url).endsWith('/latest'))return json({...release,assets});
   const index=assets.findIndex(asset=>String(url).endsWith('/'+asset.name));
   if(index===1 && offline)throw new Error('offline');
   return new Response(files[index]);
 });
}
it('verifies each selected asset and leaves the downloaded code disabled',async()=>{
 const fetcher=await fixture();
 const result=await downloadCommunityPlugin(item,fetcher);
 expect(fetcher.mock.calls[0][0]).toBe('https://api.github.com/repos/maker/example/releases/latest');
 expect(fetcher).toHaveBeenCalledTimes(3);
 expect(result.enabled).toBe(false);
 expect(result.mainJs).toContain('unexpectedExecution');
 expect((globalThis as any).unexpectedExecution).toBeUndefined();
});
it('rejects wrong identity before downloading code, absent assets, oversized assets and prereleases',async()=>{
 const fetcher=await fixture('another');
 await expect(downloadCommunityPlugin(item,fetcher)).rejects.toThrow('manifest');
 expect(fetcher).toHaveBeenCalledTimes(2);
 for(const metadata of [{...release,prerelease:true},{...release,assets:[]},{...release,assets:[{id:1,name:'manifest.json',size:1000000}]}])
   await expect(downloadCommunityPlugin(item,async()=>json(metadata))).rejects.toThrow();
 expect(()=>releaseManifest({id:'example',name:'Example',version:'bad'},'example')).toThrow();
});
it('does not install a partially downloaded bundle or an unverified relay file',async()=>{
 await expect(downloadCommunityPlugin(item,await fixture('example',true))).rejects.toThrow('offline');
 await expect(downloadCommunityPlugin(item,async()=>json(release))).rejects.toThrow('검증값');
});
it('reports API limits and enforces streamed catalog size even without Content-Length',async()=>{
 await expect(fetchCommunityCatalog(async()=>new Response('',{status:403}))).rejects.toThrow('한도');
 const stream=new ReadableStream({start(controller){controller.enqueue(new Uint8Array(8*1024*1024+1));controller.close();}});
 await expect(fetchCommunityCatalog(async()=>new Response(stream))).rejects.toThrow('크기');
});
it('rejects same-size altered bytes from the web relay before reading plugin code',async()=>{
 const original=new TextEncoder().encode(JSON.stringify({id:item.id,name:item.name,version:'1.2.3'}));
 const hash=new Uint8Array(await crypto.subtle.digest('SHA-256',original));
 const digest='sha256:'+Array.from(hash,b=>b.toString(16).padStart(2,'0')).join('');
 const altered=original.slice();altered[0]^=1;
 const fetcher=vi.fn(async(url:RequestInfo|URL)=>String(url).endsWith('/latest')
   ?json({...release,assets:[{...release.assets[0],size:original.length,digest},release.assets[1]]})
   :new Response(altered));
 await expect(downloadCommunityPlugin(item,fetcher)).rejects.toThrow('검증값');
 expect(fetcher).toHaveBeenCalledTimes(2);
 expect(fetcher.mock.calls[1][0]).toBe('https://gh-proxy.com/https://github.com/maker/example/releases/download/1.2.3/manifest.json');
});
import {newerVersion} from "../src/plugins/community";
it("offers only newer stable versions",()=>{
 expect(newerVersion("1.10.0","1.9.9")).toBe(true);
 for(const version of ["1.9.9","1.9.8","2.0.0-beta","unknown"]) expect(newerVersion(version,"1.9.9")).toBe(false);
});
