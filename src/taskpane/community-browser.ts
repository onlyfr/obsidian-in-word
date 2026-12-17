import {inspectRelease,newerVersion,downloadCommunityPlugin,fetchCommunityCatalog,searchCommunityPlugins,type CommunityPlugin,type CommunityAssetReader} from '../plugins/community';
import {connectWindowsHost} from '../plugins/community-connection';
import type {StoredPlugin} from '../plugins/storage';

const PAGE_SIZE=20;
const node=<K extends keyof HTMLElementTagNameMap>(tag:K,text='')=>{
  const element=document.createElement(tag);element.textContent=text;return element;
};

export function initCommunityBrowser(options:{
  installed:()=>StoredPlugin[];
  install:(plugin:StoredPlugin)=>Promise<boolean>;
  runOperation:(action:()=>Promise<void>)=>Promise<void>;
}){
  const get=<T extends HTMLElement>(id:string)=>document.getElementById(id) as T;
  const load=get<HTMLButtonElement>('community-load'),search=get<HTMLInputElement>('community-search');
  const status=get('community-status'),results=get('community-results'),pages=get('community-pages');
  const previous=get<HTMLButtonElement>('community-prev'),next=get<HTMLButtonElement>('community-next');
  const native=!!document.querySelector('meta[name="oiw-windows-host"][content="1"]');
  const reconnect=get<HTMLButtonElement>('community-reconnect');
  let readAsset:CommunityAssetReader|undefined;
  let catalog:CommunityPlugin[]=[],hasCatalog=false,fetching=false,busy=false,page=0;
  let lastCatalog:CommunityPlugin[]|undefined;
  let lastQuery="";
  let filtered:CommunityPlugin[]=[];
  const check=get<HTMLButtonElement>("check-updates");
  const updates=get("plugin-updates");
  if (check) check.onclick=()=>options.runOperation(async()=>{
    const en=document.documentElement.lang==="en";
    updates.replaceChildren();
    status.textContent=en?"Checking releases…":"릴리스 확인 중…";
    const official=new Map((await fetchCommunityCatalog()).map(item=>[item.id,item]));
    for (const plugin of options.installed()) {
      const item=official.get(plugin.manifest.id);
      const row=node("details"),title=node("summary",plugin.manifest.name);
      row.append(title);
      updates.append(row);
      if (!item || (plugin.source && plugin.source.repo!==item.repo)) {
        title.textContent+=en?" · Check source":" · 출처 확인 필요";
        continue;
      }
      try {
        const {manifest,notes,tag}=await inspectRelease(item,fetch,readAsset);
        const old=plugin.manifest.version ?? "?";
        title.textContent+=" · "+old+" → "+manifest.version;
        row.append(node("p",notes));
        if (!manifest.version || !newerVersion(manifest.version,old)) continue;
        row.open=true;
        const install=node("button",en?"Update":"업데이트");
        install.onclick=()=>options.runOperation(async()=>{
          if (!options.installed().includes(plugin)) throw new Error("설치 목록이 변경되었습니다. 다시 확인하세요.");
          const bundle=await downloadCommunityPlugin(item,fetch,readAsset);
          if (bundle.manifest.version!==manifest.version || bundle.source?.tag!==tag) throw new Error("릴리스가 변경되었습니다. 다시 확인하세요.");
          if (await options.install(bundle)) {
            row.remove();
            status.textContent=en?"Updated. Enable the plugin below.":"업데이트 완료. 설치 목록에서 켜세요.";
          }
        });
        row.append(install);
      } catch { title.textContent+=en?" · Check failed":" · 확인 실패"; }
    }
    status.textContent=en?"Release check complete.":"업데이트 확인 완료";
  });
  const render=()=>{
    if (check) check.disabled=busy || fetching;
    load.disabled=fetching || busy;load.textContent=hasCatalog?'목록 새로고침':'공식 목록 불러오기';
    reconnect.disabled=busy;
    search.disabled=!hasCatalog;
    if (catalog!==lastCatalog || search.value!==lastQuery) {
      lastCatalog=catalog;
      lastQuery=search.value;
      filtered=lastQuery.trim() ? searchCommunityPlugins(catalog,lastQuery) : catalog;
    }
    const totalPages=Math.max(1,Math.ceil(filtered.length/PAGE_SIZE));page=Math.min(page,totalPages-1);
    results.replaceChildren();
    if(hasCatalog){
      if(!filtered.length)results.append(node('p','검색 결과가 없습니다.'));
      const installedById=new Map(options.installed().map(plugin=>[plugin.manifest.id,plugin]));
      for(const item of filtered.slice(page*PAGE_SIZE,(page+1)*PAGE_SIZE)){
        const row=node('article');row.className='community-result';row.dataset.communityId=item.id;
        const title=node('strong',item.name),author=node('span',` · ${item.author}`);
        const description=node('p',item.description);description.className='option-help';
        const link=node('a',item.repo);link.href=`https://github.com/${item.repo}`;link.target='_blank';link.rel='noopener noreferrer';
        const installed=installedById.get(item.id);
        const button=node('button',installed?'최신 릴리스로 다시 다운로드':'다운로드');button.type='button';button.disabled=busy;
        button.onclick=()=>options.runOperation(async()=>{
          status.textContent=`${item.name} 정식 릴리스를 내려받는 중…`;
          try{
            const bundle=await downloadCommunityPlugin(item,fetch,readAsset);
            const installed=await options.install(bundle);
            status.textContent=installed?`${item.name} 다운로드 완료. 설치 목록에서 ‘켜기’로 적용하세요.`:'교체를 취소했습니다. 기존 설치를 유지합니다.';
          }catch(error){status.textContent=`${item.name} 다운로드 실패: ${(error as Error).message}`;}
        });
        row.append(title,author,description,link);
        if(installed)row.append(node('p',`설치됨: ${installed.manifest.version??'버전 미상'}`));
        row.append(button);results.append(row);
      }
      get('community-page').textContent=`${filtered.length}개 · ${page+1} / ${totalPages}`;
    }
    pages.hidden=!hasCatalog || !filtered.length;
    previous.disabled=page===0;next.disabled=page>=totalPages-1;
  };
  load.onclick=async()=>{
    if(fetching || busy)return;
    fetching=true;status.textContent='공식 Obsidian 플러그인 목록을 불러오는 중…';render();
    try{catalog=await fetchCommunityCatalog();hasCatalog=true;page=0;status.textContent=`공식 목록 ${catalog.length}개. 이름·설명·제작자로 검색하세요.`;}
    catch(error){status.textContent=`목록을 불러오지 못했습니다: ${(error as Error).message} 목록 버튼으로 다시 시도할 수 있습니다.`;}
    finally{fetching=false;render();}
  };
  search.oninput=()=>{page=0;render();};
  previous.onclick=()=>{page=Math.max(0,page-1);render();};next.onclick=()=>{page++;render();};
  render();
  if(native){
    reconnect.hidden=false;
    const connectApp=()=>options.runOperation(async()=>{
      readAsset=undefined;
      try{
        readAsset=(await connectWindowsHost())??undefined;
        status.textContent='Windows 앱에서 다운로드를 제공합니다. 공식 목록을 불러와 검색하세요.';
      }catch(error){status.textContent=`Windows 앱 연결 실패: ${(error as Error).message} 작업창 다운로드를 사용할 수 있습니다.`;}
    });
    reconnect.onclick=connectApp;
    void connectApp();
  } else {
    status.textContent='공식 목록을 불러와 다운로드할 플러그인을 선택하세요.';
  }
  return {refresh:render,setBusy(value:boolean){busy=value;render();}};
}
