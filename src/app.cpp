
// ===========================================================================
//  DAILY CASH ENTRY - universal Win32 C++ application (x86, Windows 7 -> 11)
//  Pure Win32 + GDI. No external dependencies. Reads/writes real .xlsx.
// ===========================================================================
#define WIN32_LEAN_AND_MEAN
#define NOMINMAX
#include <winsock2.h>
#include <ws2tcpip.h>
#include <windows.h>
#include <winhttp.h>
#include <commctrl.h>
#include <commdlg.h>
#include <shlobj.h>
#include <shellapi.h>
#include <ole2.h>
#include <oleidl.h>
#include <ocidl.h>
#include <exdisp.h>
#include <exdispid.h>
#include <mshtml.h>
#include <urlmon.h>
#include <WebView2.h>
#include <wrl.h>
#include <winspool.h>
#include <string>
#include <vector>
#include <map>
#include <memory>
#include <algorithm>
#include <cstdio>
#include <cstdlib>
#include <cstring>
#include <cwchar>
#include <cctype>
#include <cwctype>
#include <cmath>
#include <stdexcept>
#pragma comment(lib,"user32.lib")
#pragma comment(lib,"gdi32.lib")
#pragma comment(lib,"comctl32.lib")
#pragma comment(lib,"comdlg32.lib")
#pragma comment(lib,"shell32.lib")
#pragma comment(lib,"msimg32.lib")
#pragma comment(lib,"winspool.lib")
#pragma comment(lib,"ole32.lib")
#pragma comment(lib,"oleaut32.lib")
#pragma comment(lib,"uuid.lib")
#pragma comment(lib,"advapi32.lib")
#pragma comment(lib,"urlmon.lib")
#pragma comment(lib,"ws2_32.lib")
#pragma comment(lib,"winhttp.lib")

typedef unsigned char u8; typedef unsigned short u16; typedef unsigned int u32;

// --------------------------- basic helpers --------------------------------
static std::wstring A2W(const std::string& s){
  if(s.empty()) return L"";
  int n=MultiByteToWideChar(CP_UTF8,0,s.data(),(int)s.size(),nullptr,0);
  std::wstring w(n,0); MultiByteToWideChar(CP_UTF8,0,s.data(),(int)s.size(),&w[0],n); return w;
}
static std::string W2A(const std::wstring& w){
  if(w.empty()) return "";
  int n=WideCharToMultiByte(CP_UTF8,0,w.data(),(int)w.size(),nullptr,0,nullptr,nullptr);
  std::string s(n,0); WideCharToMultiByte(CP_UTF8,0,w.data(),(int)w.size(),&s[0],n,nullptr,nullptr); return s;
}
static std::wstring Trim(std::wstring s){
  size_t a=s.find_first_not_of(L" \t\r\n"); if(a==std::wstring::npos) return L"";
  size_t b=s.find_last_not_of(L" \t\r\n"); return s.substr(a,b-a+1);
}
static std::wstring FmtMoney(double v){
  bool neg=v<-0.004; long long cents=(long long)llround(fabs(v)*100.0);
  wchar_t buf[64];
  if(cents%100) swprintf(buf,64,L"%.2f",(double)(cents/100.0));
  else swprintf(buf,64,L"%lld",cents/100);
  std::wstring s=buf; size_t dot=s.find(L'.'); size_t ei=(dot==std::wstring::npos)?s.size():dot;
  size_t i=ei; while(i>3){ i-=3; s.insert(i,1,L','); }
  return neg? L"-"+s : s;
}
static std::wstring PlainNum(double v){
  wchar_t buf[64]; swprintf(buf,64,L"%.2f",v); std::wstring s=buf;
  while(!s.empty()&&s.back()==L'0') s.pop_back();
  if(!s.empty()&&s.back()==L'.') s.pop_back();
  if(s.empty()||s==L"-") s=L"0"; return s;
}
static bool ParseMoney(const std::wstring& in,double& out){
  // Ignores words/symbols and extracts the amount: "refund 200" -> 200,
  // "rs. 1,500.50" -> 1500.50, "200/-" -> 200, "refund -200" -> -200.
  // If several numbers appear, the largest magnitude is used.
  auto dig=[](wchar_t c){ return c>=L'0'&&c<=L'9'; };
  bool found=false; double best=0;
  size_t i=0,n=in.size();
  while(i<n){
    size_t j=i; bool neg=false;
    if(in[j]==L'-'||in[j]==L'+'){
      size_t k=j+1;
      if(k<n&&(dig(in[k])||(in[k]==L'.'&&k+1<n&&dig(in[k+1])&&!iswalpha(in[k-1])))){
        neg=(in[j]==L'-'); j=k;
      } else { i++; continue; }
    }
    bool dotStart=(in[j]==L'.'&&j+1<n&&dig(in[j+1])&&(j==0||!iswalpha(in[j-1])));
    if(j>=n||(!dig(in[j])&&!dotStart)){ i++; continue; }
    double ip=0; bool any=false;
    while(j<n&&dig(in[j])){ ip=ip*10+(in[j]-L'0'); any=true; j++; }
    while(j+1<n&&in[j]==L','&&dig(in[j+1])){
      j++;
      while(j<n&&dig(in[j])){ ip=ip*10+(in[j]-L'0'); any=true; j++; }
    }
    double v=ip;
    if(j+1<n&&in[j]==L'.'&&dig(in[j+1])){
      j++; double sc=0.1;
      while(j<n&&dig(in[j])){ v+=(in[j]-L'0')*sc; sc*=0.1; any=true; j++; }
    } else if(j<n&&in[j]==L'.'&&any){ j++; }
    if(!any){ i++; continue; }
    if(neg) v=-v;
    if(std::isfinite(v)&&(!found||fabs(v)>fabs(best))){ best=v; found=true; }
    i=(j>i)?j:i+1;
  }
  if(found){ out=best; return true; }
  return false;
}

static std::wstring TodayStr(){
  SYSTEMTIME st; GetLocalTime(&st); wchar_t b[16];
  swprintf(b,16,L"%02d/%02d/%04d",st.wDay,st.wMonth,st.wYear); return b;
}
static std::wstring NowTime(){
  SYSTEMTIME st; GetLocalTime(&st); wchar_t b[16];
  swprintf(b,16,L"%02d:%02d",st.wHour,st.wMinute); return b;
}
static int DateKey(const std::wstring& s){
  int d=0,m=0,y=0; if(swscanf(s.c_str(),L"%d/%d/%d",&d,&m,&y)==3) return y*10000+m*100+d; return 0;
}
static bool NormDate(const std::wstring& in,std::wstring& out){
  int d=0,m=0,y=0; if(swscanf(in.c_str(),L"%d/%d/%d",&d,&m,&y)!=3) return false;
  if(d<1||d>31||m<1||m>12||y<1900||y>2200) return false;
  wchar_t b[16]; swprintf(b,16,L"%02d/%02d/%04d",d,m,y); out=b; return true;
}
static std::wstring SerialToDate(double ser){
  if(ser<2||ser>2958465) return L"";
  SYSTEMTIME base{}; base.wYear=1899; base.wMonth=12; base.wDay=30;
  FILETIME ft; if(!SystemTimeToFileTime(&base,&ft)) return L"";
  ULARGE_INTEGER u; u.LowPart=ft.dwLowDateTime; u.HighPart=ft.dwHighDateTime;
  long long days=(long long)llround(ser); if(days<61) days+=1;
  u.QuadPart+=(ULONGLONG)days*864000000000ULL;
  ft.dwLowDateTime=u.LowPart; ft.dwHighDateTime=u.HighPart;
  SYSTEMTIME st; if(!FileTimeToSystemTime(&ft,&st)) return L"";
  wchar_t b[16]; swprintf(b,16,L"%02d/%02d/%04d",st.wDay,st.wMonth,st.wYear); return b;
}
static bool IsNumStr(const std::string& s){
  if(s.empty()) return false; char* e=nullptr; strtod(s.c_str(),&e);
  return e!=s.c_str()&&*e==0;
}
static std::string XmlEsc(const std::string& in){
  std::string o; o.reserve(in.size());
  for(unsigned char c:in){
    if(c<0x20&&c!='\t'&&c!='\n'&&c!='\r') continue;
    switch(c){ case '&':o+="&amp;";break; case '<':o+="&lt;";break; case '>':o+="&gt;";break;
      case '"':o+="&quot;";break; case '\'':o+="&apos;";break; default:o+=(char)c; }
  } return o;
}

// ------------------------------ CRC32 -------------------------------------
static u32 crc32(const u8* d,size_t n){
  static u32 tab[256]; static bool init=false;
  if(!init){ for(u32 i=0;i<256;i++){ u32 c=i; for(int k=0;k<8;k++) c=(c&1)?0xEDB88320u^(c>>1):(c>>1); tab[i]=c; } init=true; }
  u32 c=0xFFFFFFFFu; for(size_t i=0;i<n;i++) c=tab[(c^d[i])&0xFF]^(c>>8);
  return c^0xFFFFFFFFu;
}

// --------------------------- INFLATE (RFC1951) -----------------------------
struct BR{
  const u8* p; size_t n,pos; u32 bb; int bc;
  BR(const u8* p_,size_t n_):p(p_),n(n_),pos(0),bb(0),bc(0){}
  int bits(int need){
    while(bc<need){ if(pos>=n) throw std::runtime_error("zip eof"); bb|=(u32)p[pos++]<<bc; bc+=8; }
    int v=bb&((1u<<need)-1); bb>>=need; bc-=need; return v;
  }
  void align(){ bb=0; bc=0; }
};
struct Huff{ short cnt[16]; short sym[288]; };
static void BuildHuff(Huff& h,const short* len,int n){
  memset(&h,0,sizeof h);
  for(int i=0;i<n;i++) h.cnt[len[i]]++;
  h.cnt[0]=0; int left=1;
  for(int i=1;i<16;i++){ left<<=1; left-=h.cnt[i]; if(left<0) throw std::runtime_error("bad huff"); }
  short offs[16]={0};
  for(int i=1;i<16;i++) offs[i]=(short)(offs[i-1]+h.cnt[i-1]);
  for(int i=0;i<n;i++) if(len[i]) h.sym[offs[len[i]]++]=(short)i;
}
static int DecHuff(BR& br,const Huff& h){
  int code=0,first=0,index=0;
  for(int len=1;len<=15;len++){
    code|=br.bits(1); int c=h.cnt[len];
    if(code-first<c) return h.sym[index+code-first];
    index+=c; first=(first+c)<<1; code<<=1;
  }
  throw std::runtime_error("bad code");
}
static std::vector<u8> Inflate(const u8* src,size_t sn,size_t expected){
  static const short lb[29]={3,4,5,6,7,8,9,10,11,13,15,17,19,23,27,31,35,43,51,59,67,83,99,115,131,163,195,227,258};
  static const short le[29]={0,0,0,0,0,0,0,0,1,1,1,1,2,2,2,2,3,3,3,3,4,4,4,4,5,5,5,5,0};
  static const short db[30]={1,2,3,4,5,7,9,13,17,25,33,49,65,97,129,193,257,385,513,769,1025,1537,2049,3073,4097,6145,8193,12289,16385,24577};
  static const short de[30]={0,0,0,0,1,1,2,2,3,3,4,4,5,5,6,6,7,7,8,8,9,9,10,10,11,11,12,12,13,13};
  std::vector<u8> out; out.reserve(expected);
  BR br(src,sn);
  for(;;){
    int last=br.bits(1), type=br.bits(2);
    if(type==0){
      br.align(); if(br.pos+4>sn) throw std::runtime_error("stored");
      int len=src[br.pos]|(src[br.pos+1]<<8); br.pos+=4;
      if(br.pos+(size_t)len>sn) throw std::runtime_error("stored len");
      out.insert(out.end(),src+br.pos,src+br.pos+len); br.pos+=len;
    } else if(type==1||type==2){
      Huff lit,dist;
      if(type==1){
        short ll[288],dl[30];
        for(int i=0;i<288;i++) ll[i]=(short)(i<144?8:i<256?9:i<280?7:8);
        for(int i=0;i<30;i++) dl[i]=5;
        BuildHuff(lit,ll,288); BuildHuff(dist,dl,30);
      } else {
        int nlen=br.bits(5)+257, ndist=br.bits(5)+1, ncode=br.bits(4)+4;
        static const short ord[19]={16,17,18,0,8,7,9,6,10,5,11,4,12,3,13,2,14,1,15};
        short cl[19]={0};
        for(int i=0;i<ncode;i++) cl[ord[i]]=(short)br.bits(3);
        Huff ch; BuildHuff(ch,cl,19);
        short lens[318]={0}; int i=0,total=nlen+ndist;
        while(i<total){
          int s=DecHuff(br,ch);
          if(s<16) lens[i++]=(short)s;
          else if(s==16){ if(i==0) throw std::runtime_error("rep"); int prev=lens[i-1]; int rep=3+br.bits(2); while(rep--&&i<total) lens[i++]=(short)prev; }
          else if(s==17){ int rep=3+br.bits(3); while(rep--&&i<total) lens[i++]=0; }
          else { int rep=11+br.bits(7); while(rep--&&i<total) lens[i++]=0; }
        }
        BuildHuff(lit,lens,nlen); BuildHuff(dist,lens+nlen,ndist);
      }
      for(;;){
        int s=DecHuff(br,lit);
        if(s<256){ out.push_back((u8)s); }
        else if(s==256) break;
        else{
          s-=257; if(s>=29) throw std::runtime_error("len sym");
          int len=lb[s]+br.bits(le[s]);
          int ds=DecHuff(br,dist); if(ds>=30) throw std::runtime_error("dist sym");
          size_t d=(size_t)db[ds]+br.bits(de[ds]);
          if(d>out.size()) throw std::runtime_error("dist");
          size_t start=out.size()-d;
          for(int k=0;k<len;k++){ u8 v=out[start+k]; out.push_back(v); }
        }
        if(out.size()>expected+1024) throw std::runtime_error("overflow");
      }
    } else throw std::runtime_error("block type");
    if(last) break;
  }
  return out;
}

// ------------------------------ ZIP read ----------------------------------
static u16 rd16(const u8* p){ return (u16)(p[0]|(p[1]<<8)); }
static u32 rd32(const u8* p){ return (u32)p[0]|((u32)p[1]<<8)|((u32)p[2]<<16)|((u32)p[3]<<24); }
static std::map<std::string,std::vector<u8>> ReadZip(const std::vector<u8>& f){
  std::map<std::string,std::vector<u8>> out;
  size_t n=f.size(); if(n<22) throw std::runtime_error("not zip");
  size_t e=(size_t)-1;
  size_t lo=(n>22+65536)?n-22-65536:0;
  for(size_t i=n-22;;i--){ if(rd32(f.data()+i)==0x06054b50){ e=i; break; } if(i==lo) break; }
  if(e==(size_t)-1) throw std::runtime_error("no eocd");
  u16 cnt=rd16(f.data()+e+10); u32 cd=rd32(f.data()+e+16);
  size_t p=cd;
  for(int i=0;i<cnt;i++){
    if(p+46>n||rd32(f.data()+p)!=0x02014b50) throw std::runtime_error("bad cd");
    u16 method=rd16(f.data()+p+10);
    u32 csz=rd32(f.data()+p+20), usz=rd32(f.data()+p+24);
    u16 nl=rd16(f.data()+p+28), el=rd16(f.data()+p+30), cl=rd16(f.data()+p+32);
    u32 lho=rd32(f.data()+p+42);
    std::string name((const char*)f.data()+p+46,nl);
    p+=46+nl+el+cl;
    if((size_t)lho+30>n||rd32(f.data()+lho)!=0x04034b50) throw std::runtime_error("bad lh");
    u16 ln=rd16(f.data()+lho+26), le2=rd16(f.data()+lho+28);
    size_t ds=(size_t)lho+30+ln+le2;
    if(ds+csz>n) throw std::runtime_error("bad data");
    const u8* d=f.data()+ds;
    if(method==0) out[name].assign(d,d+csz);
    else if(method==8) out[name]=Inflate(d,csz,usz);
    else throw std::runtime_error("method");
  }
  return out;
}

// ------------------------------ ZIP write ---------------------------------
static void put16(std::vector<u8>& b,u16 v){ b.push_back(v&255); b.push_back((u8)(v>>8)); }
static void put32(std::vector<u8>& b,u32 v){ for(int i=0;i<4;i++) b.push_back((u8)(v>>(8*i))); }
static void putS(std::vector<u8>& b,const std::string& s){ b.insert(b.end(),s.begin(),s.end()); }
static std::vector<u8> BuildZip(const std::vector<std::pair<std::string,std::string>>& files){
  SYSTEMTIME st; GetLocalTime(&st);
  u16 dt=(u16)((st.wHour<<11)|(st.wMinute<<5)|(st.wSecond/2));
  u16 dd=(u16)(((st.wYear-1980)<<9)|(st.wMonth<<5)|st.wDay);
  std::vector<u8> b; std::vector<u32> offs; std::vector<u32> crcs;
  for(auto& f:files){
    offs.push_back((u32)b.size());
    u32 crc=crc32((const u8*)f.second.data(),f.second.size()); crcs.push_back(crc);
    u32 sz=(u32)f.second.size();
    put32(b,0x04034b50); put16(b,20); put16(b,0); put16(b,0); put16(b,dt); put16(b,dd);
    put32(b,crc); put32(b,sz); put32(b,sz); put16(b,(u16)f.first.size()); put16(b,0);
    putS(b,f.first); putS(b,f.second);
  }
  u32 cdoff=(u32)b.size();
  for(size_t i=0;i<files.size();i++){
    u32 sz=(u32)files[i].second.size();
    put32(b,0x02014b50); put16(b,20); put16(b,20); put16(b,0); put16(b,0); put16(b,dt); put16(b,dd);
    put32(b,crcs[i]); put32(b,sz); put32(b,sz); put16(b,(u16)files[i].first.size());
    put16(b,0); put16(b,0); put16(b,0); put16(b,0); put32(b,0); put32(b,offs[i]);
    putS(b,files[i].first);
  }
  u32 cdsz=(u32)b.size()-cdoff;
  put32(b,0x06054b50); put16(b,0); put16(b,0); put16(b,(u16)files.size()); put16(b,(u16)files.size());
  put32(b,cdsz); put32(b,cdoff); put16(b,0);
  return b;
}
static bool WriteBuf(const std::wstring& path,const std::vector<u8>& b){
  HANDLE h=CreateFileW(path.c_str(),GENERIC_WRITE,0,nullptr,CREATE_ALWAYS,FILE_ATTRIBUTE_NORMAL,nullptr);
  if(h==INVALID_HANDLE_VALUE) return false;
  size_t off=0; bool ok=true;
  while(off<b.size()){
    DWORD w=0; DWORD chunk=(DWORD)std::min<size_t>(b.size()-off,1<<20);
    if(!WriteFile(h,b.data()+off,chunk,&w,nullptr)||w==0){ ok=false; break; }
    off+=w;
  }
  CloseHandle(h); return ok;
}
static bool ReadFileBytes(const std::wstring& path,std::vector<u8>& out){
  HANDLE h=CreateFileW(path.c_str(),GENERIC_READ,FILE_SHARE_READ|FILE_SHARE_WRITE,nullptr,OPEN_EXISTING,0,nullptr);
  if(h==INVALID_HANDLE_VALUE) return false;
  LARGE_INTEGER sz; sz.QuadPart=0; GetFileSizeEx(h,&sz);
  out.resize((size_t)sz.QuadPart);
  size_t off=0; bool ok=true;
  while(off<out.size()){
    DWORD r=0; DWORD chunk=(DWORD)std::min<size_t>(out.size()-off,1<<20);
    if(!ReadFile(h,out.data()+off,chunk,&r,nullptr)){ ok=false; break; }
    if(r==0) break; off+=r;
  }
  CloseHandle(h); return ok;
}

// ------------------------------ mini XML ----------------------------------
struct XNode{
  std::string name;
  std::vector<std::pair<std::string,std::string>> attrs;
  std::vector<std::unique_ptr<XNode>> kids;
  std::string text;
};
static std::string Local(const std::string& n){ size_t p=n.find(':'); return p==std::string::npos?n:n.substr(p+1); }
static std::string Attr(const XNode& n,const char* k){
  for(auto& a:n.attrs) if(Local(a.first)==k) return a.second; return "";
}
static const XNode* FindChild(const XNode& n,const char* k){
  for(auto& c:n.kids) if(Local(c->name)==k) return c.get(); return nullptr;
}
static std::string GatherText(const XNode& n){
  if(Local(n.name)=="rPh") return "";
  std::string r=n.text;
  for(auto& k:n.kids) r+=GatherText(*k);
  return r;
}
static void Utf8Append(std::string& o,unsigned int cp){
  if(cp<0x80) o+=(char)cp;
  else if(cp<0x800){ o+=(char)(0xC0|(cp>>6)); o+=(char)(0x80|(cp&63)); }
  else if(cp<0x10000){ o+=(char)(0xE0|(cp>>12)); o+=(char)(0x80|((cp>>6)&63)); o+=(char)(0x80|(cp&63)); }
  else { o+=(char)(0xF0|(cp>>18)); o+=(char)(0x80|((cp>>12)&63)); o+=(char)(0x80|((cp>>6)&63)); o+=(char)(0x80|(cp&63)); }
}
static std::string XmlDecode(const std::string& s){
  std::string o; o.reserve(s.size());
  for(size_t i=0;i<s.size();i++){
    if(s[i]!='&'){ o+=s[i]; continue; }
    size_t sc=s.find(';',i);
    if(sc==std::string::npos||sc-i>12){ o+='&'; continue; }
    std::string ent=s.substr(i+1,sc-i-1);
    if(ent=="amp") o+='&'; else if(ent=="lt") o+='<'; else if(ent=="gt") o+='>';
    else if(ent=="quot") o+='"'; else if(ent=="apos") o+='\'';
    else if(!ent.empty()&&ent[0]=='#'){
      unsigned int cp=0;
      if(ent.size()>1&&(ent[1]=='x'||ent[1]=='X')) cp=(unsigned int)strtoul(ent.c_str()+2,nullptr,16);
      else cp=(unsigned int)strtoul(ent.c_str()+1,nullptr,10);
      if(cp) Utf8Append(o,cp);
    } else { o+='&'; o+=ent; o+=';'; }
    i=sc;
  }
  return o;
}
static XNode ParseXml(const std::string& s){
  XNode root; root.name="#root";
  std::vector<XNode*> stack; stack.push_back(&root);
  size_t i=0,n=s.size();
  if(n>=3&&(u8)s[0]==0xEF&&(u8)s[1]==0xBB&&(u8)s[2]==0xBF) i=3;
  while(i<n){
    if(s[i]!='<'){
      size_t j=s.find('<',i); if(j==std::string::npos) j=n;
      stack.back()->text+=XmlDecode(s.substr(i,j-i)); i=j; continue;
    }
    if(s.compare(i,4,"<!--")==0){ size_t j=s.find("-->",i); if(j==std::string::npos) break; i=j+3; continue; }
    if(s.compare(i,2,"<?")==0){ size_t j=s.find("?>",i); if(j==std::string::npos) break; i=j+2; continue; }
    if(s.compare(i,9,"<![CDATA[")==0){ size_t j=s.find("]]>",i); if(j==std::string::npos) break; stack.back()->text+=s.substr(i+9,j-i-9); i=j+3; continue; }
    if(s.compare(i,2,"</")==0){ size_t j=s.find('>',i); if(j==std::string::npos) break; if(stack.size()>1) stack.pop_back(); i=j+1; continue; }
    if(s.compare(i,2,"<!")==0){ size_t j=s.find('>',i); if(j==std::string::npos) break; i=j+1; continue; }
    size_t j=i+1;
    while(j<n&&!isspace((unsigned char)s[j])&&s[j]!='>'&&s[j]!='/') j++;
    auto nn=std::make_unique<XNode>(); nn->name=s.substr(i+1,j-i-1);
    i=j; bool self=false;
    for(;;){
      while(i<n&&isspace((unsigned char)s[i])) i++;
      if(i>=n) break;
      if(s[i]=='/'){ self=true; i+=2; break; }
      if(s[i]=='>'){ i++; break; }
      size_t a=i;
      while(i<n&&s[i]!='='&&!isspace((unsigned char)s[i])&&s[i]!='>'&&s[i]!='/') i++;
      std::string an=s.substr(a,i-a),av;
      while(i<n&&isspace((unsigned char)s[i])) i++;
      if(i<n&&s[i]=='='){
        i++; while(i<n&&isspace((unsigned char)s[i])) i++;
        if(i<n&&(s[i]=='"'||s[i]=='\'')){
          char q=s[i++]; size_t v=i; while(i<n&&s[i]!=q) i++;
          av=XmlDecode(s.substr(v,i-v)); if(i<n) i++;
        } else { size_t v=i; while(i<n&&!isspace((unsigned char)s[i])&&s[i]!='>') i++; av=XmlDecode(s.substr(v,i-v)); }
      }
      if(!an.empty()) nn->attrs.emplace_back(an,av);
    }
    XNode* raw=nn.get();
    stack.back()->kids.push_back(std::move(nn));
    if(!self) stack.push_back(raw);
  }
  return root;
}

// ------------------------------ data model --------------------------------
struct Entry{ std::wstring session,date,name; double amount,exp,swipe,cash; };
struct Totals{ double a=0,e=0,s=0,c=0; };
static std::vector<Entry> g_entries;
static std::wstring g_filePath,g_view,g_today,g_lastSave=L"";
static bool g_viewAll=false,g_dirty=false,g_saveFailed=false,g_moreVisible=false,g_printing=false;

static std::vector<std::wstring> GroupSessions(){
  std::vector<std::wstring> order;
  for(auto& e:g_entries)
    if(std::find(order.begin(),order.end(),e.session)==order.end()) order.push_back(e.session);
  return order;
}
static int InsertEntry(const Entry& e){
  for(size_t i=g_entries.size();i>0;i--)
    if(g_entries[i-1].session==e.session){ g_entries.insert(g_entries.begin()+i,e); return (int)i; }
  g_entries.push_back(e); return (int)g_entries.size()-1;
}
static std::vector<int> CurrentRows(){
  std::vector<int> r;
  for(size_t i=0;i<g_entries.size();i++)
    if(g_viewAll||g_entries[i].session==g_view) r.push_back((int)i);
  return r;
}
static Totals CalcTotals(const std::vector<int>& rows){
  Totals t; for(int i:rows){ auto& e=g_entries[i]; t.a+=e.amount; t.e+=e.exp; t.s+=e.swipe; t.c+=e.cash; } return t;
}
static std::wstring ViewLabel(){ return g_viewAll? L"All Dates" : g_view; }

// ------------------------------ XLSX load ---------------------------------
static void LoadXlsx(){
  g_entries.clear();
  std::vector<u8> bytes;
  if(!ReadFileBytes(g_filePath,bytes)) return;
  if(bytes.empty()) return;
  auto zip=ReadZip(bytes);
  std::string sheetPath="xl/worksheets/sheet1.xml";
  if(zip.count("xl/workbook.xml")&&zip.count("xl/_rels/workbook.xml.rels")){
    XNode wb=ParseXml(std::string((char*)zip["xl/workbook.xml"].data(),zip["xl/workbook.xml"].size()));
    XNode rels=ParseXml(std::string((char*)zip["xl/_rels/workbook.xml.rels"].data(),zip["xl/_rels/workbook.xml.rels"].size()));
    const XNode* wbe=FindChild(wb,"workbook");
    const XNode* sheets=wbe?FindChild(*wbe,"sheets"):nullptr;
    const XNode* relRoot=FindChild(rels,"Relationships");
    if(sheets&&relRoot&&!sheets->kids.empty()){
      const XNode* pick=sheets->kids[0].get();
      for(auto& sh:sheets->kids) if(Attr(*sh,"name")=="Daily Cash Entry"){ pick=sh.get(); break; }
      std::string rid=Attr(*pick,"id");
      for(auto& rel:relRoot->kids){
        if(Attr(*rel,"Id")==rid){
          std::string t=Attr(*rel,"Target");
          if(!t.empty()){
            if(t[0]=='/') t=t.substr(1);
            else if(t.compare(0,3,"xl/")!=0) t="xl/"+t;
            if(zip.count(t)) sheetPath=t;
          }
          break;
        }
      }
    }
  }
  if(!zip.count(sheetPath)) throw std::runtime_error("sheet missing");
  std::vector<std::string> ss;
  if(zip.count("xl/sharedStrings.xml")){
    XNode sst=ParseXml(std::string((char*)zip["xl/sharedStrings.xml"].data(),zip["xl/sharedStrings.xml"].size()));
    const XNode* s=FindChild(sst,"sst");
    if(s) for(auto& si:s->kids) ss.push_back(GatherText(*si));
  }
  XNode doc=ParseXml(std::string((char*)zip[sheetPath].data(),zip[sheetPath].size()));
  const XNode* ws=FindChild(doc,"worksheet");
  const XNode* sd=ws?FindChild(*ws,"sheetData"):nullptr;
  if(!sd) return;
  for(auto& row:sd->kids){
    if(Local(row->name)!="row") continue;
    std::map<int,std::string> cells; int next=0;
    for(auto& c:row->kids){
      if(Local(c->name)!="c") continue;
      std::string ref=Attr(*c,"r"); int col=next;
      if(!ref.empty()){
        int cc=0; for(char ch:ref){ if(ch>='A'&&ch<='Z') cc=cc*26+(ch-'A'+1); else break; }
        if(cc>0) col=cc-1;
      }
      next=col+1;
      std::string t=Attr(*c,"t"),val;
      if(t=="inlineStr"){ const XNode* is=FindChild(*c,"is"); if(is) val=GatherText(*is); }
      else{
        const XNode* v=FindChild(*c,"v"); if(v) val=v->text;
        if(t=="s"){ int idx=atoi(val.c_str()); val=(idx>=0&&idx<(int)ss.size())?ss[idx]:""; }
      }
      cells[col]=val;
    }
    std::string A=cells[0],B=cells[1],G=cells[6];
    if(_stricmp(A.c_str(),"DATE")==0) continue;
    if(_stricmp(B.c_str(),"TOTAL")==0) continue;
    if(Trim(A2W(B)).empty()) continue;
    Entry e{};
    e.name=Trim(A2W(B)); if(!e.name.empty()) CharUpperW(&e.name[0]);
    e.date=IsNumStr(A)?SerialToDate(atof(A.c_str())):A2W(A);
    e.session=IsNumStr(G)?SerialToDate(atof(G.c_str())):A2W(G);
    if(e.date.empty()) e.date=e.session;
    if(e.session.empty()) e.session=e.date;
    if(e.date.empty()){ e.date=TodayStr(); e.session=e.date; }
    e.amount=atof(cells[2].c_str()); e.exp=atof(cells[3].c_str());
    e.swipe=atof(cells[4].c_str()); e.cash=atof(cells[5].c_str());
    g_entries.push_back(e);
  }
}

// ------------------------------ XLSX save ---------------------------------
static void ColName(int col,char* out){ out[0]=(char)('A'+col); out[1]=0; }
static std::string CellStr(int col,int row,int style,const std::string& txt){
  char cn[4]; ColName(col,cn); char b[512];
  snprintf(b,512,"<c r=\"%s%d\" s=\"%d\" t=\"inlineStr\"><is><t xml:space=\"preserve\">%s</t></is></c>",cn,row,style,XmlEsc(txt).c_str());
  return b;
}
static std::string CellNum(int col,int row,int styleBase,double v){
  char cn[4]; ColName(col,cn); char nb[64],b[160];
  snprintf(nb,64,"%.2f",v);
  bool isInt=(llround(v*100.0)%100==0);
  snprintf(b,160,"<c r=\"%s%d\" s=\"%d\"><v>%s</v></c>",cn,row,styleBase+(isInt?0:1),nb);
  return b;
}
static bool SaveXlsx(){
  std::string sheet;
  sheet.reserve(65536);
  sheet="<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
    "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
    "<cols><col min=\"1\" max=\"1\" width=\"14\" customWidth=\"1\"/>"
    "<col min=\"2\" max=\"2\" width=\"26\" customWidth=\"1\"/>"
    "<col min=\"3\" max=\"3\" width=\"14\" customWidth=\"1\"/>"
    "<col min=\"4\" max=\"4\" width=\"12\" customWidth=\"1\"/>"
    "<col min=\"5\" max=\"5\" width=\"14\" customWidth=\"1\"/>"
    "<col min=\"6\" max=\"6\" width=\"14\" customWidth=\"1\"/>"
    "<col min=\"7\" max=\"7\" width=\"14\" hidden=\"1\"/></cols><sheetData>";
  int r=1; char rb[64];
  auto sessions=GroupSessions();
  if(sessions.empty()){
    snprintf(rb,64,"<row r=\"%d\">",r++); sheet+=rb;
    const char* hdr[6]={"DATE","NAME","AMOUNT","EXP","SWIPE","CASH PAID"};
    for(int c=0;c<6;c++) sheet+=CellStr(c,r-1,1,hdr[c]);
    sheet+=CellStr(6,r-1,1,"SESSION")+"</row>";
  }
  for(auto& ses:sessions){
    snprintf(rb,64,"<row r=\"%d\">",r++); sheet+=rb;
    const char* hdr[6]={"DATE","NAME","AMOUNT","EXP","SWIPE","CASH PAID"};
    for(int c=0;c<6;c++) sheet+=CellStr(c,r-1,1,hdr[c]);
    sheet+=CellStr(6,r-1,1,"SESSION")+"</row>";
    Totals t;
    for(auto& e:g_entries){
      if(e.session!=ses) continue;
      t.a+=e.amount; t.e+=e.exp; t.s+=e.swipe; t.c+=e.cash;
      snprintf(rb,64,"<row r=\"%d\">",r++); sheet+=rb;
      sheet+=CellStr(0,r-1,3,W2A(e.date));
      sheet+=CellStr(1,r-1,2,W2A(e.name));
      sheet+=CellNum(2,r-1,4,e.amount);
      sheet+=CellNum(3,r-1,4,e.exp);
      sheet+=CellNum(4,r-1,4,e.swipe);
      sheet+=CellNum(5,r-1,4,e.cash);
      sheet+=CellStr(6,r-1,2,W2A(e.session))+"</row>";
    }
    snprintf(rb,64,"<row r=\"%d\">",r++); sheet+=rb;
    sheet+=CellStr(0,r-1,6,"")+CellStr(1,r-1,6,"TOTAL");
    sheet+=CellNum(2,r-1,7,t.a)+CellNum(3,r-1,7,t.e)+CellNum(4,r-1,7,t.s)+CellNum(5,r-1,7,t.c);
    sheet+=CellStr(6,r-1,6,"")+"</row>";
    snprintf(rb,64,"<row r=\"%d\"/>",r++); sheet+=rb;
  }
  sheet+="</sheetData></worksheet>";
  std::vector<std::pair<std::string,std::string>> parts;
  parts.push_back({"[Content_Types].xml",
    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
    "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
    "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
    "<Default Extension=\"xml\" ContentType=\"application/xml\"/>"
    "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>"
    "<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>"
    "<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>"
    "</Types>"});
  parts.push_back({"_rels/.rels",
    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>"
    "</Relationships>"});
  parts.push_back({"xl/workbook.xml",
    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
    "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
    "<sheets><sheet name=\"Daily Cash Entry\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>"});
  parts.push_back({"xl/_rels/workbook.xml.rels",
    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>"
    "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>"
    "</Relationships>"});
  parts.push_back({"xl/styles.xml",
    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
    "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
    "<numFmts count=\"2\"><numFmt numFmtId=\"164\" formatCode=\"#,##0\"/><numFmt numFmtId=\"165\" formatCode=\"#,##0.00\"/></numFmts>"
    "<fonts count=\"3\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font>"
    "<font><b/><sz val=\"11\"/><color rgb=\"FFFFFFFF\"/><name val=\"Calibri\"/></font>"
    "<font><b/><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts>"
    "<fills count=\"4\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill>"
    "<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FF312E81\"/><bgColor indexed=\"64\"/></patternFill></fill>"
    "<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FFFEF3C7\"/><bgColor indexed=\"64\"/></patternFill></fill></fills>"
    "<borders count=\"2\"><border><left/><right/><top/><bottom/><diagonal/></border>"
    "<border><left style=\"thin\"><color rgb=\"FF94A3B8\"/></left><right style=\"thin\"><color rgb=\"FF94A3B8\"/></right>"
    "<top style=\"thin\"><color rgb=\"FF94A3B8\"/></top><bottom style=\"thin\"><color rgb=\"FF94A3B8\"/></bottom><diagonal/></border></borders>"
    "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>"
    "<cellXfs count=\"9\">"
    "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>"
    "<xf numFmtId=\"0\" fontId=\"1\" fillId=\"2\" borderId=\"1\" xfId=\"0\" applyFont=\"1\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"center\" vertical=\"center\"/></xf>"
    "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"1\" xfId=\"0\" applyBorder=\"1\" applyAlignment=\"1\"><alignment wrapText=\"1\" vertical=\"top\"/></xf>"
    "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"1\" xfId=\"0\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"center\"/></xf>"
    "<xf numFmtId=\"164\" fontId=\"0\" fillId=\"0\" borderId=\"1\" xfId=\"0\" applyNumberFormat=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"right\"/></xf>"
    "<xf numFmtId=\"165\" fontId=\"0\" fillId=\"0\" borderId=\"1\" xfId=\"0\" applyNumberFormat=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"right\"/></xf>"
    "<xf numFmtId=\"0\" fontId=\"2\" fillId=\"3\" borderId=\"1\" xfId=\"0\" applyFont=\"1\" applyFill=\"1\" applyBorder=\"1\"/>"
    "<xf numFmtId=\"164\" fontId=\"2\" fillId=\"3\" borderId=\"1\" xfId=\"0\" applyNumberFormat=\"1\" applyFont=\"1\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"right\"/></xf>"
    "<xf numFmtId=\"165\" fontId=\"2\" fillId=\"3\" borderId=\"1\" xfId=\"0\" applyNumberFormat=\"1\" applyFont=\"1\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"right\"/></xf>"
    "</cellXfs><cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles></styleSheet>"});
  parts.push_back({"xl/worksheets/sheet1.xml",sheet});
  auto buf=BuildZip(parts);
  std::wstring tmp=g_filePath+L".tmp";
  bool ok=WriteBuf(tmp,buf)&&MoveFileExW(tmp.c_str(),g_filePath.c_str(),MOVEFILE_REPLACE_EXISTING|MOVEFILE_WRITE_THROUGH);
  if(ok){ g_dirty=false; g_saveFailed=false; g_lastSave=NowTime(); }
  else{
    g_dirty=true; g_saveFailed=true;
    std::wstring rec=g_filePath+L";recovery.xlsx";
    rec=g_filePath.substr(0,g_filePath.size()-5)+L"_recovery.xlsx";
    WriteBuf(rec,buf);
  }
  return ok;
}

// ------------------------------ UI globals --------------------------------
static HINSTANCE g_hInst; static HWND g_hMain=nullptr,g_hList=nullptr;
static HWND g_btn[6]={nullptr,nullptr,nullptr,nullptr,nullptr,nullptr};
static const int BTN_ADD=0,BTN_MORE=1,BTN_VIEW=2,BTN_PRINT=3,BTN_DEL=4,BTN_XLS=5;
static HFONT g_font=nullptr,g_fontB=nullptr,g_fontBig=nullptr,g_fontTitle=nullptr,g_fontSmall=nullptr;
static HBRUSH g_brWhite,g_brCash,g_brDlg;
static HICON g_hIcon=nullptr; static HACCEL g_hAccel=nullptr;
static int g_dpi=96,g_listTop=0;
static RECT g_cardRects[4];
static std::vector<int> g_rowMap;
static const COLORREF C_BG1=RGB(15,23,42),C_BG2=RGB(30,41,59),C_INDIGO=RGB(29,78,216),
  C_PINK=RGB(6,182,212),C_GREEN=RGB(22,163,74),C_BLUE=RGB(37,99,235),
  C_PURPLE=RGB(15,118,110),C_AMBER=RGB(234,88,12),C_RED=RGB(220,38,38),C_TEAL=RGB(13,148,136);
static int S(int x){ return MulDiv(x,g_dpi,96); }
static HFONT MakeFont(int pt,bool bold){
  return CreateFontW(-MulDiv(pt,g_dpi,72),0,0,0,bold?FW_BOLD:FW_NORMAL,0,0,0,
    DEFAULT_CHARSET,OUT_DEFAULT_PRECIS,CLIP_DEFAULT_PRECIS,CLEARTYPE_QUALITY,DEFAULT_PITCH,L"Segoe UI");
}
static COLORREF Mix(COLORREF a,COLORREF b,double t){
  return RGB((int)(GetRValue(a)*(1-t)+GetRValue(b)*t),(int)(GetGValue(a)*(1-t)+GetGValue(b)*t),(int)(GetBValue(a)*(1-t)+GetBValue(b)*t));
}
static COLORREF BgAt(int y,int H){
  double t=H>0?std::min(1.0,std::max(0.0,(double)y/H)):0; return Mix(C_BG1,C_BG2,t);
}

// GDI gradient helper (horizontal/vertical). Matches BgAt() interpolation
// so owner-drawn button corners blend seamlessly into the window gradient.
static void GradientRect(HDC dc,int l,int t,int r,int b,COLORREF c1,COLORREF c2,ULONG mode){
  if(r<=l||b<=t) return;
  if(mode==GRADIENT_FILL_RECT_H){
    int w=r-l;
    for(int x=l;x<r;x++){
      HBRUSH br=CreateSolidBrush(Mix(c1,c2,(double)(x-l)/w));
      RECT rc={x,t,x+1,b}; FillRect(dc,&rc,br); DeleteObject(br);
    }
  } else {
    int h=b-t;
    for(int y=t;y<b;y++){
      HBRUSH br=CreateSolidBrush(Mix(c1,c2,(double)(y-t)/h));
      RECT rc={l,y,r,y+1}; FillRect(dc,&rc,br); DeleteObject(br);
    }
  }
}

static std::wstring GetText(HWND h){ wchar_t b[512]; GetWindowTextW(h,b,512); return b; }

// --------------------------- colorful buttons ------------------------------
struct BtnInfo{ COLORREF base; bool hover; bool tracking; };
static LRESULT CALLBACK BtnProc(HWND h,UINT m,WPARAM w,LPARAM l,UINT_PTR,DWORD_PTR){
  BtnInfo* bi=(BtnInfo*)GetWindowLongPtrW(h,GWLP_USERDATA);
  switch(m){
    case WM_MOUSEMOVE:
      if(bi){
        if(!bi->tracking){ TRACKMOUSEEVENT t{sizeof(t),TME_LEAVE,h,0}; TrackMouseEvent(&t); bi->tracking=true; }
        if(!bi->hover){ bi->hover=true; InvalidateRect(h,nullptr,FALSE); }
      } break;
    case WM_MOUSELEAVE:
      if(bi){ bi->hover=false; bi->tracking=false; InvalidateRect(h,nullptr,FALSE); } break;
    case WM_NCDESTROY:
      if(bi){ delete bi; SetWindowLongPtrW(h,GWLP_USERDATA,0); }
      RemoveWindowSubclass(h,BtnProc,1); break;
  }
  return DefSubclassProc(h,m,w,l);
}
static HWND MakeBtn(HWND parent,const wchar_t* text,int id,COLORREF base){
  HWND h=CreateWindowExW(0,L"BUTTON",text,WS_CHILD|WS_VISIBLE|WS_TABSTOP|BS_OWNERDRAW,
    0,0,10,10,parent,(HMENU)(INT_PTR)id,g_hInst,nullptr);
  BtnInfo* bi=new BtnInfo{base,false,false};
  SetWindowLongPtrW(h,GWLP_USERDATA,(LONG_PTR)bi);
  SetWindowSubclass(h,BtnProc,1,0);
  SendMessageW(h,WM_SETFONT,(WPARAM)g_fontB,TRUE);
  return h;
}
static void PaintBtn(LPDRAWITEMSTRUCT dis,COLORREF bgTop,COLORREF bgBot){
  BtnInfo* bi=(BtnInfo*)GetWindowLongPtrW(dis->hwndItem,GWLP_USERDATA);
  COLORREF base=bi?bi->base:C_BLUE;
  bool disabled=(dis->itemState&ODS_DISABLED)!=0;
  COLORREF c=disabled?RGB(71,85,105):(dis->itemState&ODS_SELECTED)?Mix(base,RGB(0,0,0),0.25):
    (bi&&bi->hover)?Mix(base,RGB(255,255,255),0.18):base;
  HDC dc=dis->hDC; RECT rc=dis->rcItem;
  if(bgTop==bgBot){ HBRUSH b=CreateSolidBrush(bgTop); FillRect(dc,&rc,b); DeleteObject(b); }
  else GradientRect(dc,rc.left,rc.top,rc.right,rc.bottom,bgTop,bgBot,GRADIENT_FILL_RECT_V);
  HBRUSH br=CreateSolidBrush(c); HPEN pen=CreatePen(PS_SOLID,1,c);
  HGDIOBJ ob=SelectObject(dc,br),op=SelectObject(dc,pen);
  RoundRect(dc,rc.left,rc.top,rc.right,rc.bottom,S(12),S(12));
  SelectObject(dc,ob); SelectObject(dc,op); DeleteObject(br); DeleteObject(pen);
  wchar_t txt[128]; GetWindowTextW(dis->hwndItem,txt,128);
  SetBkMode(dc,TRANSPARENT);
  SetTextColor(dc,disabled?RGB(148,163,184):RGB(255,255,255));
  HGDIOBJ of=SelectObject(dc,g_fontB);
  RECT tr=rc; tr.bottom-=S(2);
  DrawTextW(dc,txt,-1,&tr,DT_CENTER|DT_VCENTER|DT_SINGLELINE);
  SelectObject(dc,of);
  if(dis->itemState&ODS_FOCUS){ RECT fr=rc; InflateRect(&fr,-S(4),-S(4)); DrawFocusRect(dc,&fr); }
}


// ------------------------------ banner ad 728x90 ----------------------------
// Hosts the built-in IE/MSHTML WebBrowser control (inbox on Win7->Win11).
static const int AD_W=728, AD_H=90;
static HWND g_hAdHost=nullptr;
static RECT g_adRect={0,0,0,0};
static IOleObject* g_pOle=nullptr;
static IWebBrowser2* g_pBrowser=nullptr;
static IOleInPlaceObject* g_pInPlace=nullptr;
static IConnectionPoint* g_pCP=nullptr;
static DWORD g_adCookie=0;
static int g_adTries=0;
static bool g_adLoaded=false;
static bool g_adInjected=false;

static const wchar_t* AD_REMOTE_URL = L"";
static const wchar_t* AD_HTML =
  L"<!DOCTYPE html>"
  L"<html><head>"
  L"<meta charset=\"utf-8\">"
  L"<meta http-equiv=\"X-UA-Compatible\" content=\"IE=edge\">"
  L"<style>"
  L"html,body{margin:0;padding:0;width:728px;height:90px;overflow:hidden;background:#fff}"
  L"#container-cc6110df70757ec65d1fb19c58dea6f7{width:728px;height:90px;position:relative;overflow:hidden}"
  L"</style>"
  L"</head><body>"
  L"<div id=\"container-cc6110df70757ec65d1fb19c58dea6f7\"></div>"
  L"<script async fetchpriority=\"high\" data-cfasync=\"false\" src=\"https://bauval.org/21/cc6110df70757ec65d1fb19c58dea6f7\"></script>"
  L"</body></html>";

static void SetBrowserFeatures(){
  struct FEAT{ const wchar_t* key; DWORD val; };
  const FEAT feats[]={
    {L"Software\\Microsoft\\Internet Explorer\\Main\\FeatureControl\\FEATURE_BROWSER_EMULATION",11001},
    {L"Software\\Microsoft\\Internet Explorer\\Main\\FeatureControl\\FEATURE_DISABLE_NAVIGATION_SOUNDS",1},
    {L"Software\\Microsoft\\Internet Explorer\\Main\\FeatureControl\\FEATURE_LOCALMACHINE_LOCKDOWN",0},
    {L"Software\\Microsoft\\Internet Explorer\\Main\\FeatureControl\\FEATURE_RESTRICT_ABOUT_PROTOCOL_IE7",0},
  };
  for(auto& f:feats){
    HKEY k;
    if(RegCreateKeyExW(HKEY_CURRENT_USER,f.key,0,nullptr,0,KEY_SET_VALUE,nullptr,&k,nullptr)==ERROR_SUCCESS){
      RegSetValueExW(k,L"DailyCashEntry.exe",0,REG_DWORD,(const BYTE*)&f.val,sizeof f.val);
      RegCloseKey(k);
    }
  }
}

// Minimal in-place activation site (IOleClientSite/InPlaceSite/Frame/Container/IDispatch)
struct AdSite : IOleClientSite, IOleInPlaceSite, IOleInPlaceFrame, IOleContainer, IDispatch {
  LONG refs; HWND host;
  AdSite(HWND h):refs(1),host(h){}
  STDMETHODIMP QueryInterface(REFIID riid,void** pp){
    if(!pp) return E_POINTER;
    if(riid==IID_IUnknown)            *pp=(IOleClientSite*)this;
    else if(riid==IID_IOleClientSite) *pp=(IOleClientSite*)this;
    else if(riid==IID_IOleInPlaceSite)*pp=(IOleInPlaceSite*)this;
    else if(riid==IID_IOleWindow)     *pp=(IOleInPlaceSite*)this;
    else if(riid==IID_IOleInPlaceFrame)   *pp=(IOleInPlaceFrame*)this;
    else if(riid==IID_IOleInPlaceUIWindow)*pp=(IOleInPlaceFrame*)this;
    else if(riid==IID_IOleContainer)  *pp=(IOleContainer*)this;
    else if(riid==IID_IDispatch)      *pp=(IDispatch*)this;
    else { *pp=nullptr; return E_NOINTERFACE; }
    InterlockedIncrement(&refs); return S_OK;
  }
  STDMETHODIMP_(ULONG) AddRef(){ return InterlockedIncrement(&refs); }
  STDMETHODIMP_(ULONG) Release(){ LONG r=InterlockedDecrement(&refs); if(!r) delete this; return r; }
  // IOleClientSite
  STDMETHODIMP SaveObject(){ return E_NOTIMPL; }
  STDMETHODIMP GetMoniker(DWORD,DWORD,IMoniker** ppmk){ if(ppmk)*ppmk=nullptr; return E_NOTIMPL; }
  STDMETHODIMP GetContainer(IOleContainer** pp){ return QueryInterface(IID_IOleContainer,(void**)pp); }
  STDMETHODIMP ShowObject(){ return S_OK; }
  STDMETHODIMP OnShowWindow(BOOL){ return S_OK; }
  STDMETHODIMP RequestNewObjectLayout(){ return E_NOTIMPL; }
  // IOleWindow
  STDMETHODIMP GetWindow(HWND* ph){ if(!ph) return E_POINTER; *ph=host; return S_OK; }
  STDMETHODIMP ContextSensitiveHelp(BOOL){ return E_NOTIMPL; }
  // IOleInPlaceSite
  STDMETHODIMP CanInPlaceActivate(){ return S_OK; }
  STDMETHODIMP OnInPlaceActivate(){ return S_OK; }
  STDMETHODIMP OnUIActivate(){ return S_OK; }
  STDMETHODIMP GetWindowContext(IOleInPlaceFrame** ppF,IOleInPlaceUIWindow** ppD,
      LPRECT prPos,LPRECT prClip,LPOLEINPLACEFRAMEINFO fi){
    if(!ppF||!ppD) return E_POINTER;
    *ppD=nullptr;
    QueryInterface(IID_IOleInPlaceFrame,(void**)ppF);
    RECT rc; GetClientRect(host,&rc);
    if(prPos)*prPos=rc; if(prClip)*prClip=rc;
    if(fi){ fi->fMDIApp=FALSE; fi->hwndFrame=host; fi->haccel=nullptr; fi->cAccelEntries=0; }
    return S_OK;
  }
  STDMETHODIMP Scroll(SIZE){ return E_NOTIMPL; }
  STDMETHODIMP OnUIDeactivate(BOOL){ return S_OK; }
  STDMETHODIMP OnInPlaceDeactivate(){ return S_OK; }
  STDMETHODIMP DiscardUndoState(){ return E_NOTIMPL; }
  STDMETHODIMP DeactivateAndUndo(){ return E_NOTIMPL; }
  STDMETHODIMP OnPosRectChange(LPCRECT){ return S_OK; }
  // IOleInPlaceUIWindow
  STDMETHODIMP GetBorder(LPRECT){ return E_NOTIMPL; }
  STDMETHODIMP RequestBorderSpace(LPCBORDERWIDTHS){ return S_OK; }
  STDMETHODIMP SetBorderSpace(LPCBORDERWIDTHS){ return S_OK; }
  // IOleInPlaceFrame
  STDMETHODIMP SetActiveObject(IOleInPlaceActiveObject*,LPCOLESTR){ return S_OK; }
  STDMETHODIMP InsertMenus(HMENU,LPOLEMENUGROUPWIDTHS){ return E_NOTIMPL; }
  STDMETHODIMP SetMenu(HMENU,HOLEMENU,HWND){ return E_NOTIMPL; }
  STDMETHODIMP RemoveMenus(HMENU){ return E_NOTIMPL; }
  STDMETHODIMP SetStatusText(LPCOLESTR){ return S_OK; }
  STDMETHODIMP EnableModeless(BOOL){ return S_OK; }
  STDMETHODIMP TranslateAccelerator(LPMSG,WORD){ return S_FALSE; }
  // IOleContainer / IParseDisplayName
  STDMETHODIMP ParseDisplayName(IBindCtx*,LPOLESTR,ULONG*,IMoniker**){ return E_NOTIMPL; }
  STDMETHODIMP EnumObjects(DWORD,IEnumUnknown**){ return E_NOTIMPL; }
  STDMETHODIMP LockContainer(BOOL){ return S_OK; }
  // IDispatch (ambient properties: none)
  STDMETHODIMP GetTypeInfoCount(UINT* p){ if(p)*p=0; return S_OK; }
  STDMETHODIMP GetTypeInfo(UINT,LCID,ITypeInfo**){ return E_NOTIMPL; }
  STDMETHODIMP GetIDsOfNames(REFIID,LPOLESTR*,UINT,LCID,DISPID*){ return DISP_E_UNKNOWNNAME; }
  STDMETHODIMP Invoke(DISPID,REFIID,LCID,WORD,DISPPARAMS*,VARIANT*,EXCEPINFO*,UINT*){ return DISP_E_MEMBERNOTFOUND; }
};

// Event sink: cancel popups from the ad, open clicked URLs in default browser.
struct AdEvents : IDispatch {
  LONG refs;
  AdEvents():refs(1){}
  STDMETHODIMP QueryInterface(REFIID riid,void** pp){
    if(!pp) return E_POINTER;
    if(riid==IID_IUnknown||riid==IID_IDispatch){ *pp=(IDispatch*)this; InterlockedIncrement(&refs); return S_OK; }
    *pp=nullptr; return E_NOINTERFACE;
  }
  STDMETHODIMP_(ULONG) AddRef(){ return InterlockedIncrement(&refs); }
  STDMETHODIMP_(ULONG) Release(){ LONG r=InterlockedDecrement(&refs); if(!r) delete this; return r; }
  STDMETHODIMP GetTypeInfoCount(UINT* p){ if(p)*p=0; return S_OK; }
  STDMETHODIMP GetTypeInfo(UINT,LCID,ITypeInfo**){ return E_NOTIMPL; }
  STDMETHODIMP GetIDsOfNames(REFIID,LPOLESTR*,UINT,LCID,DISPID*){ return DISP_E_UNKNOWNNAME; }
  STDMETHODIMP Invoke(DISPID id,REFIID,LCID,WORD,DISPPARAMS* p,VARIANT*,EXCEPINFO*,UINT*){
    if(id==DISPID_NEWWINDOW3&&p&&p->cArgs>=5){
      VARIANT* c=&p->rgvarg[3];
      if(c->vt==(VT_BYREF|VT_BOOL)) *c->pboolVal=VARIANT_TRUE;
      BSTR url=p->rgvarg[0].bstrVal;
      if(url&&*url) ShellExecuteW(nullptr,L"open",url,nullptr,nullptr,SW_SHOWNORMAL);
    } else if(id==DISPID_NEWWINDOW2&&p&&p->cArgs>=2){
      VARIANT* c=&p->rgvarg[0];
      if(c->vt==(VT_BYREF|VT_BOOL)) *c->pboolVal=VARIANT_TRUE;
    }
    return S_OK;
  }
};


static void StartIE(HWND parent);
static HMODULE g_wv2Loader=nullptr;
static ICoreWebView2Controller* g_wv2Controller=nullptr;
static ICoreWebView2* g_wv2=nullptr;
static bool g_wv2Runtime=false;
static bool g_wv2Active=false;
typedef HRESULT (STDAPICALLTYPE *PFN_GetVer)(PCWSTR,PWSTR*);
typedef HRESULT (STDAPICALLTYPE *PFN_CreateEnv)(PCWSTR,PCWSTR,ICoreWebView2EnvironmentOptions*,
  ICoreWebView2CreateCoreWebView2EnvironmentCompletedHandler*);
static PFN_CreateEnv g_pCreateEnv=nullptr;

// -------------------- embedded loopback ad server (in-app) ------------------
static HANDLE g_srvThread=nullptr;
static SOCKET g_srvSock=INVALID_SOCKET;
static volatile LONG g_srvRun=0;
static unsigned short g_srvPort=0;
static std::wstring g_adUrl;

static DWORD WINAPI AdServerThread(LPVOID){
  while(InterlockedCompareExchange(&g_srvRun,1,1)==1){
    SOCKET c=accept(g_srvSock,nullptr,nullptr);
    if(c==INVALID_SOCKET) break;
    DWORD to=3000;
    setsockopt(c,SOL_SOCKET,SO_RCVTIMEO,(const char*)&to,sizeof to);
    setsockopt(c,SOL_SOCKET,SO_SNDTIMEO,(const char*)&to,sizeof to);
    char req[2048]={0}; int total=0;
    while(total<(int)sizeof(req)-1){
      int n=recv(c,req+total,(int)sizeof(req)-1-total,0);
      if(n<=0) break;
      total+=n; req[total]=0;
      if(strstr(req,"\r\n\r\n")) break;
    }
    bool isAd=(strncmp(req,"GET / ",6)==0||strncmp(req,"GET /ad.html",12)==0||
               strncmp(req,"HEAD / ",7)==0||strncmp(req,"HEAD /ad.html",13)==0);
    bool head=(strncmp(req,"HEAD",4)==0);
    std::string body=isAd?W2A(AD_HTML):std::string();
    const char* status=isAd?"200 OK":"404 Not Found";
    const char* ctype=isAd?"text/html; charset=utf-8":"text/plain; charset=utf-8";
    char hdr[512];
    snprintf(hdr,sizeof hdr,
      "HTTP/1.1 %s\r\nContent-Type: %s\r\nContent-Length: %u\r\n"
      "Cache-Control: no-store\r\nConnection: close\r\nX-Content-Type-Options: nosniff\r\n\r\n",
      status,ctype,(unsigned)body.size());
    auto sendAll=[&](const char* p,int n){ int off=0; while(off<n){ int s=send(c,p+off,n-off,0); if(s<=0) break; off+=s; } };
    sendAll(hdr,(int)strlen(hdr));
    if(!head&&!body.empty()) sendAll(body.data(),(int)body.size());
    shutdown(c,SD_BOTH);
    closesocket(c);
  }
  return 0;
}

static bool StartAdServer(){
  if(g_srvThread) return true;
  WSADATA wd;
  if(WSAStartup(MAKEWORD(2,2),&wd)!=0) return false;
  g_srvSock=socket(AF_INET,SOCK_STREAM,IPPROTO_TCP);
  if(g_srvSock==INVALID_SOCKET){ WSACleanup(); return false; }
  sockaddr_in sa{}; sa.sin_family=AF_INET; sa.sin_addr.s_addr=htonl(INADDR_LOOPBACK); sa.sin_port=0;
  if(bind(g_srvSock,(sockaddr*)&sa,sizeof sa)==SOCKET_ERROR){ closesocket(g_srvSock); g_srvSock=INVALID_SOCKET; WSACleanup(); return false; }
  int slen=sizeof sa;
  if(getsockname(g_srvSock,(sockaddr*)&sa,&slen)==SOCKET_ERROR){ closesocket(g_srvSock); g_srvSock=INVALID_SOCKET; WSACleanup(); return false; }
  g_srvPort=ntohs(sa.sin_port);
  if(listen(g_srvSock,8)==SOCKET_ERROR){ closesocket(g_srvSock); g_srvSock=INVALID_SOCKET; WSACleanup(); return false; }
  InterlockedExchange(&g_srvRun,1);
  g_srvThread=CreateThread(nullptr,0,AdServerThread,nullptr,0,nullptr);
  if(!g_srvThread){ InterlockedExchange(&g_srvRun,0); closesocket(g_srvSock); g_srvSock=INVALID_SOCKET; WSACleanup(); return false; }
  wchar_t b[64]; swprintf(b,64,L"http://127.0.0.1:%u/ad.html",g_srvPort);
  g_adUrl=b;
  return true;
}

static void StopAdServer(){
  if(InterlockedExchange(&g_srvRun,0)==1){
    if(g_srvSock!=INVALID_SOCKET){ closesocket(g_srvSock); g_srvSock=INVALID_SOCKET; }
    if(g_srvThread){ WaitForSingleObject(g_srvThread,2000); CloseHandle(g_srvThread); g_srvThread=nullptr; }
    WSACleanup();
  }
}

static LRESULT CALLBACK AdHostProc(HWND h,UINT m,WPARAM w,LPARAM l){
  switch(m){
    case WM_SIZE:
      if(g_pInPlace){ RECT rc; GetClientRect(h,&rc); g_pInPlace->SetObjectRects(&rc,&rc); }
      if(g_wv2Controller){ RECT rc; GetClientRect(h,&rc); g_wv2Controller->put_Bounds(rc); }
      return 0;
    case WM_ERASEBKGND:{
      HDC dc=(HDC)w; RECT rc; GetClientRect(h,&rc);
      HBRUSH b=CreateSolidBrush(RGB(255,255,255)); FillRect(dc,&rc,b); DeleteObject(b);
      if(!g_adLoaded){
        SetBkMode(dc,TRANSPARENT); SetTextColor(dc,RGB(148,163,184));
        HGDIOBJ of=SelectObject(dc,g_fontSmall);
        wchar_t am[160];
        if(!g_srvRun) swprintf(am,160,L"Advertisement server unavailable");
        else if(g_wv2Active) swprintf(am,160,L"WebView2  port %u  (F9 = diagnose)",(unsigned)g_srvPort);
        else if(g_wv2Runtime) swprintf(am,160,L"WebView2 starting  port %u  (F9 = diagnose)",(unsigned)g_srvPort);
        else if(g_pBrowser) swprintf(am,160,L"Internet Explorer  port %u  (F9 = diagnose)",(unsigned)g_srvPort);
        else swprintf(am,160,L"Starting ad server  port %u  (F9 = diagnose)",(unsigned)g_srvPort);
        DrawTextW(dc,am,-1,&rc,DT_CENTER|DT_VCENTER|DT_SINGLELINE);
        SelectObject(dc,of);
      }
      return 1;
    }
  }
  return DefWindowProcW(h,m,w,l);
}

static bool LoadAdHtml(){
  if(!g_pOle) return false;
  IPersistStreamInit* psi=nullptr;
  if(FAILED(g_pOle->QueryInterface(IID_IPersistStreamInit,(void**)&psi))||!psi) return false;
  psi->InitNew();
  std::string html=W2A(AD_HTML);
  bool ok=false;
  HGLOBAL mem=GlobalAlloc(GMEM_MOVEABLE,html.size()+1);
  if(mem){
    void* p=GlobalLock(mem);
    if(p){ memcpy(p,html.data(),html.size()); ((char*)p)[html.size()]=0; GlobalUnlock(mem);
      IStream* stm=nullptr;
      if(SUCCEEDED(CreateStreamOnHGlobal(mem,TRUE,&stm))&&stm){
        ok=SUCCEEDED(psi->Load(stm));
        stm->Release();
      } else GlobalFree(mem);
    } else GlobalFree(mem);
  }
  psi->Release();
  if(ok) g_adInjected=true;
  return ok;
}



static bool TryInitWebView2(HWND host){
  wchar_t exe[MAX_PATH]; GetModuleFileNameW(nullptr,exe,MAX_PATH);
  std::wstring dir=exe; dir.resize(dir.find_last_of(L'\\'));
  g_wv2Loader=LoadLibraryW((dir+L"\\WebView2Loader.dll").c_str());
  if(!g_wv2Loader) return false;
  auto getVer=(PFN_GetVer)GetProcAddress(g_wv2Loader,"GetAvailableCoreWebView2BrowserVersionString");
  g_pCreateEnv=(PFN_CreateEnv)GetProcAddress(g_wv2Loader,"CreateCoreWebView2EnvironmentWithOptions");
  if(!getVer||!g_pCreateEnv){ FreeLibrary(g_wv2Loader); g_wv2Loader=nullptr; return false; }
  PWSTR ver=nullptr;
  if(FAILED(getVer(nullptr,&ver))||!ver){ FreeLibrary(g_wv2Loader); g_wv2Loader=nullptr; return false; }
  CoTaskMemFree(ver);
  g_wv2Runtime=true;
  wchar_t lad[MAX_PATH]; std::wstring ud;
  if(SUCCEEDED(SHGetFolderPathW(nullptr,CSIDL_LOCAL_APPDATA,nullptr,0,lad))){
    std::wstring base=std::wstring(lad)+L"\\DailyCashEntry";
    CreateDirectoryW(base.c_str(),nullptr);
    ud=base+L"\\WebView2";
    CreateDirectoryW(ud.c_str(),nullptr);
  }
  using Microsoft::WRL::Callback;
  using Microsoft::WRL::ComPtr;
  ComPtr<ICoreWebView2CreateCoreWebView2EnvironmentCompletedHandler> envHandler=
    Callback<ICoreWebView2CreateCoreWebView2EnvironmentCompletedHandler>(
      [host](HRESULT result,ICoreWebView2Environment* env)->HRESULT{
        if(FAILED(result)||!env){ StartIE(GetParent(host)); return S_OK; }
        ComPtr<ICoreWebView2CreateCoreWebView2ControllerCompletedHandler> ctrlCb=
          Callback<ICoreWebView2CreateCoreWebView2ControllerCompletedHandler>(
            [host](HRESULT r2,ICoreWebView2Controller* ctrl)->HRESULT{
              if(FAILED(r2)||!ctrl){ StartIE(GetParent(host)); return S_OK; }
              g_wv2Controller=ctrl; ctrl->AddRef();
              ctrl->get_CoreWebView2(&g_wv2);
              if(!g_wv2){ StartIE(GetParent(host)); return S_OK; }
              g_wv2Active=true;
              RECT rc; GetClientRect(host,&rc); ctrl->put_Bounds(rc);
              ICoreWebView2Settings* st=nullptr;
              if(SUCCEEDED(g_wv2->get_Settings(&st))&&st){
                st->put_IsScriptEnabled(TRUE);
                st->put_AreDefaultScriptDialogsEnabled(FALSE);
                st->put_IsStatusBarEnabled(FALSE);
                st->put_AreDevToolsEnabled(FALSE);
                st->put_AreDefaultContextMenusEnabled(FALSE);
                st->put_IsZoomControlEnabled(FALSE);
                st->put_AreHostObjectsAllowed(FALSE);
                st->put_IsWebMessageEnabled(FALSE);
                st->put_UserAgent(L"Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36 Edg/126.0.0.0");
                st->Release();
              }
              EventRegistrationToken tok;
              g_wv2->add_NewWindowRequested(
                Callback<ICoreWebView2NewWindowRequestedEventHandler>(
                  [](ICoreWebView2*,ICoreWebView2NewWindowRequestedEventArgs* args)->HRESULT{
                    args->put_Handled(TRUE);
                    PWSTR uri=nullptr; args->get_Uri(&uri);
                    if(uri){ ShellExecuteW(nullptr,L"open",uri,nullptr,nullptr,SW_SHOWNORMAL); CoTaskMemFree(uri); }
                    return S_OK;
                  }).Get(),&tok);
              g_wv2->Navigate(g_adUrl.c_str());
              g_adLoaded=true;
              InvalidateRect(host,nullptr,TRUE);
              return S_OK;
            });
        if(!ctrlCb){ StartIE(GetParent(host)); return S_OK; }
        if(FAILED(env->CreateCoreWebView2Controller(host,ctrlCb.Get()))) StartIE(GetParent(host));
        return S_OK;
      });
  if(!envHandler){ FreeLibrary(g_wv2Loader); g_wv2Loader=nullptr; return false; }
  HRESULT hr=g_pCreateEnv(nullptr,ud.empty()?nullptr:ud.c_str(),nullptr,envHandler.Get());
  if(FAILED(hr)){ FreeLibrary(g_wv2Loader); g_wv2Loader=nullptr; return false; }
  return true;
}

static void StartIE(HWND parent){
  if(FAILED(CoCreateInstance(CLSID_WebBrowser,nullptr,CLSCTX_INPROC_SERVER,
      IID_IOleObject,(void**)&g_pOle))||!g_pOle) return;
  AdSite* site=new AdSite(g_hAdHost);
  g_pOle->SetClientSite(site);
  OleSetContainedObject(g_pOle,TRUE);
  RECT rc; GetClientRect(g_hAdHost,&rc);
  g_pOle->DoVerb(OLEIVERB_INPLACEACTIVATE,nullptr,site,0,g_hAdHost,&rc);
  g_pOle->DoVerb(OLEIVERB_SHOW,nullptr,site,0,g_hAdHost,&rc);
  site->Release();
  g_pOle->QueryInterface(IID_IOleInPlaceObject,(void**)&g_pInPlace);
  if(g_pInPlace) g_pInPlace->SetObjectRects(&rc,&rc);
  if(SUCCEEDED(g_pOle->QueryInterface(IID_IWebBrowser2,(void**)&g_pBrowser))&&g_pBrowser){
    g_pBrowser->put_Silent(VARIANT_TRUE);
    IConnectionPointContainer* cpc=nullptr;
    if(SUCCEEDED(g_pBrowser->QueryInterface(IID_IConnectionPointContainer,(void**)&cpc))&&cpc){
      if(SUCCEEDED(cpc->FindConnectionPoint(DIID_DWebBrowserEvents2,&g_pCP))&&g_pCP){
        AdEvents* ev=new AdEvents();
        g_pCP->Advise(ev,&g_adCookie);
        ev->Release();
      }
      cpc->Release();
    }
    VARIANT u,f,t,tn,pn; VariantInit(&u); VariantInit(&f); VariantInit(&t); VariantInit(&tn); VariantInit(&pn);
    u.vt=VT_BSTR; u.bstrVal=SysAllocString(g_adUrl.c_str());
    g_pBrowser->Navigate2(&u,&f,&t,&tn,&pn);
    SysFreeString(u.bstrVal);
    SetTimer(parent,2,600,nullptr);
  }
}

static void InitAd(HWND parent){
  WNDCLASSW wc{}; wc.lpfnWndProc=AdHostProc; wc.hInstance=g_hInst;
  wc.hCursor=LoadCursorW(nullptr,IDC_ARROW); wc.lpszClassName=L"DCEAdHost";
  RegisterClassW(&wc);
  g_hAdHost=CreateWindowExW(0,L"DCEAdHost",L"",WS_CHILD|WS_VISIBLE|WS_CLIPCHILDREN,
    0,0,AD_W,AD_H,parent,(HMENU)(INT_PTR)300,g_hInst,nullptr);
  if(!g_hAdHost) return;
  if(!StartAdServer()){ InvalidateRect(g_hAdHost,nullptr,TRUE); return; }
  if(!TryInitWebView2(g_hAdHost)) StartIE(parent);
}

static void AdTick(HWND parent){
  if(!g_pBrowser){ KillTimer(parent,2); return; }
  if(++g_adTries>50){ KillTimer(parent,2); return; }
  READYSTATE rs=READYSTATE_UNINITIALIZED;
  g_pBrowser->get_ReadyState(&rs);
  if(rs!=READYSTATE_COMPLETE) return;
  // Ad page is served by the embedded loopback server.
  IDispatch* disp=nullptr;
  if(FAILED(g_pBrowser->get_Document(&disp))||!disp) return;
  IHTMLDocument2* doc=nullptr;
  HRESULT hr=disp->QueryInterface(IID_IHTMLDocument2,(void**)&doc);
  disp->Release();
  if(FAILED(hr)||!doc) return;
  IHTMLElement* body=nullptr;
  doc->get_body(&body);
  bool hasContent=false;
  if(body){
    BSTR inner=nullptr;
    if(SUCCEEDED(body->get_innerHTML(&inner))&&inner){
      if(SysStringLen(inner)>40) hasContent=true;
      SysFreeString(inner);
    }
    body->Release();
  }
  doc->Release();
  if(hasContent){
    g_adLoaded=true;
    KillTimer(parent,2);
    InvalidateRect(g_hAdHost,nullptr,TRUE);
  }
}

static void ShutdownAd(){
  if(g_wv2){ g_wv2->Release(); g_wv2=nullptr; }
  if(g_wv2Controller){ g_wv2Controller->Close(); g_wv2Controller->Release(); g_wv2Controller=nullptr; }
  if(g_wv2Loader){ FreeLibrary(g_wv2Loader); g_wv2Loader=nullptr; }
  if(g_pCP&&g_adCookie){ g_pCP->Unadvise(g_adCookie); g_adCookie=0; }
  if(g_pCP){ g_pCP->Release(); g_pCP=nullptr; }
  if(g_pBrowser){ g_pBrowser->Release(); g_pBrowser=nullptr; }
  if(g_pInPlace){ g_pInPlace->InPlaceDeactivate(); g_pInPlace->Release(); g_pInPlace=nullptr; }
  if(g_pOle){ g_pOle->SetClientSite(nullptr); g_pOle->Close(OLECLOSE_NOSAVE); g_pOle->Release(); g_pOle=nullptr; }
  StopAdServer();
  if(g_hAdHost){ DestroyWindow(g_hAdHost); g_hAdHost=nullptr; }
}


// --------------------- auto-wrapping multi-line list -----------------------
struct DispRow{ std::wstring c[6]; bool total; };
static std::vector<DispRow> g_disp;
static std::vector<int> g_rowH;
static int g_colW[6]={0,0,0,0,0,0};
static int g_selRow=-1, g_scrollY=0;

static void ListUpdateScroll(HWND h){
  RECT cr; GetClientRect(h,&cr);
  int page=cr.bottom-S(28); if(page<0) page=0;
  int total=0; for(int hh:g_rowH) total+=hh;
  int maxY=std::max(0,total-page);
  if(g_scrollY>maxY) g_scrollY=maxY;
  if(g_scrollY<0) g_scrollY=0;
  SCROLLINFO si{sizeof(si),SIF_RANGE|SIF_PAGE|SIF_POS,0,total>0?total-1:0,(UINT)page,g_scrollY,0};
  SetScrollInfo(h,SB_VERT,&si,TRUE);
}
static void ListScrollTo(HWND h,int y){
  RECT cr; GetClientRect(h,&cr);
  int page=cr.bottom-S(28); if(page<0) page=0;
  int total=0; for(int hh:g_rowH) total+=hh;
  int maxY=std::max(0,total-page);
  g_scrollY=std::min(std::max(0,y),maxY);
  ListUpdateScroll(h);
  InvalidateRect(h,nullptr,FALSE);
}
static void ListRebuild(){
  if(!g_hList) return;
  g_rowH.assign(g_disp.size(),S(26));
  HDC dc=GetDC(g_hList);
  HGDIOBJ of=SelectObject(dc,g_font);
  int pad=S(6), vp=S(4);
  int nw=g_colW[1]-2*pad; if(nw<S(40)) nw=S(40);
  for(size_t i=0;i<g_disp.size();i++){
    RECT mr{0,0,nw,0};
    DrawTextW(dc,g_disp[i].c[1].c_str(),-1,&mr,DT_CALCRECT|DT_WORDBREAK|DT_EDITCONTROL|DT_NOPREFIX);
    int h=mr.bottom+2*vp;
    if(h<S(26)) h=S(26);
    g_rowH[i]=h;
  }
  SelectObject(dc,of); ReleaseDC(g_hList,dc);
  ListUpdateScroll(g_hList);
  InvalidateRect(g_hList,nullptr,FALSE);
}
static void ListEnsure(HWND h,int row){
  if(row<0||row>=(int)g_rowH.size()) return;
  int top=0; for(int i=0;i<row;i++) top+=g_rowH[i];
  int bot=top+g_rowH[row];
  RECT cr; GetClientRect(h,&cr);
  int view=cr.bottom-S(28);
  if(top<g_scrollY) g_scrollY=top;
  else if(bot>g_scrollY+view) g_scrollY=bot-view;
  ListUpdateScroll(h);
  InvalidateRect(h,nullptr,FALSE);
}
static void ListSelect(int row){
  if(row<0||row>=(int)g_disp.size()) return;
  g_selRow=row;
  if(g_hList) ListEnsure(g_hList,row);
}
static LRESULT CALLBACK ListProc(HWND h,UINT m,WPARAM w,LPARAM l){
  const int hdrH=S(28);
  switch(m){
    case WM_SIZE: ListRebuild(); return 0;
    case WM_ERASEBKGND: return 1;
    case WM_SETFOCUS: case WM_KILLFOCUS: InvalidateRect(h,nullptr,FALSE); return 0;
    case WM_VSCROLL:{
      RECT cr; GetClientRect(h,&cr);
      int page=cr.bottom-hdrH, y=g_scrollY;
      switch(LOWORD(w)){
        case SB_LINEUP: y-=S(28); break;
        case SB_LINEDOWN: y+=S(28); break;
        case SB_PAGEUP: y-=page; break;
        case SB_PAGEDOWN: y+=page; break;
        case SB_TOP: y=0; break;
        case SB_BOTTOM: y=1<<30; break;
        case SB_THUMBTRACK: case SB_THUMBPOSITION:{
          SCROLLINFO si{sizeof(si),SIF_TRACKPOS};
          GetScrollInfo(h,SB_VERT,&si); y=si.nTrackPos; break;
        }
      }
      ListScrollTo(h,y); return 0;
    }
    case WM_MOUSEWHEEL:{
      int d=GET_WHEEL_DELTA_WPARAM(w);
      ListScrollTo(h,g_scrollY-MulDiv(d,S(28)*3,120)); return 0;
    }
    case WM_LBUTTONDOWN:{
      SetFocus(h);
      int py=(int)(short)HIWORD(l);
      if(py<hdrH) return 0;
      int y=hdrH-g_scrollY;
      for(size_t i=0;i<g_disp.size();i++){
        if(py>=y&&py<y+g_rowH[i]){ g_selRow=(int)i; InvalidateRect(h,nullptr,FALSE); break; }
        y+=g_rowH[i];
      }
      return 0;
    }
    case WM_KEYDOWN:{
      int n=(int)g_disp.size(); if(!n) return 0;
      int sel=g_selRow<0?0:g_selRow;
      switch(w){
        case VK_DOWN: sel=std::min(n-1,sel+1); break;
        case VK_UP: sel=std::max(0,sel-1); break;
        case VK_HOME: sel=0; break;
        case VK_END: sel=n-1; break;
        case VK_NEXT:{ RECT cr;GetClientRect(h,&cr); ListScrollTo(h,g_scrollY+cr.bottom-hdrH); return 0; }
        case VK_PRIOR:{ RECT cr;GetClientRect(h,&cr); ListScrollTo(h,g_scrollY-(cr.bottom-hdrH)); return 0; }
        default: return 0;
      }
      g_selRow=sel; ListEnsure(h,sel); return 0;
    }
    case WM_PAINT:{
      PAINTSTRUCT ps; HDC dc=BeginPaint(h,&ps);
      RECT cr; GetClientRect(h,&cr);
      HDC mem=CreateCompatibleDC(dc);
      HBITMAP bmp=CreateCompatibleBitmap(dc,cr.right,cr.bottom);
      HGDIOBJ obm=SelectObject(mem,bmp);
      HBRUSH bw=CreateSolidBrush(RGB(255,255,255)); FillRect(mem,&cr,bw); DeleteObject(bw);
      HPEN pen=CreatePen(PS_SOLID,1,RGB(226,232,240));
      HGDIOBJ open_=SelectObject(mem,pen);
      HBRUSH brSel=CreateSolidBrush(C_INDIGO), brAlt=CreateSolidBrush(RGB(248,250,252)),
             brW=CreateSolidBrush(RGB(255,255,255)), brTot=CreateSolidBrush(RGB(254,243,199)),
             brHdr=CreateSolidBrush(RGB(29,78,216));
      SetBkMode(mem,TRANSPARENT);
      const wchar_t* hdr[6]={L"DATE",L"NAME",L"AMOUNT",L"EXP",L"SWIPE / QR",L"CASH PAID"};
      int pad=S(6), vp=S(4);
      HRGN clip=CreateRectRgn(0,hdrH,cr.right,cr.bottom);
      SelectClipRgn(mem,clip);
      int y=hdrH-g_scrollY;
      for(size_t i=0;i<g_disp.size();i++){
        int rh=g_rowH[i];
        if(y+rh>hdrH&&y<cr.bottom){
          bool total=g_disp[i].total, sel=((int)i==g_selRow);
          HBRUSH fill=total?brTot:sel?brSel:((i%2)?brAlt:brW);
          SelectObject(mem,fill);
          SelectObject(mem,total?g_fontB:g_font);
          int x=0;
          for(int c=0;c<6;c++){
            RECT rc{x,y,x+g_colW[c],y+rh};
            Rectangle(mem,rc.left,rc.top,rc.right+1,rc.bottom+1);
            COLORREF tc=total?RGB(146,64,14):sel?RGB(255,255,255):(c==0?RGB(71,85,105):RGB(15,23,42));
            SetTextColor(mem,tc);
            RECT tr=rc;
            if(c==1){
              tr.left+=pad; tr.right-=pad; tr.top+=vp; tr.bottom-=vp;
              DrawTextW(mem,g_disp[i].c[1].c_str(),-1,&tr,DT_LEFT|DT_TOP|DT_WORDBREAK|DT_EDITCONTROL|DT_NOPREFIX);
            } else {
              UINT fmt=DT_VCENTER|DT_SINGLELINE|DT_NOPREFIX;
              if(c==0) fmt|=DT_CENTER;
              else{ fmt|=DT_RIGHT; tr.right-=pad; }
              DrawTextW(mem,g_disp[i].c[c].c_str(),-1,&tr,fmt);
            }
            x+=g_colW[c];
          }
        }
        y+=rh; if(y>=cr.bottom) break;
      }
      SelectClipRgn(mem,nullptr); DeleteObject(clip);
      if(g_disp.empty()){
        SelectObject(mem,g_font); SetTextColor(mem,RGB(148,163,184));
        RECT er{0,hdrH,cr.right,cr.bottom};
        DrawTextW(mem,L"No entries yet - click + ADD OPERATOR",-1,&er,DT_CENTER|DT_VCENTER|DT_SINGLELINE);
      }
      SelectObject(mem,brHdr); SelectObject(mem,g_fontB);
      SetTextColor(mem,RGB(255,255,255));
      int x=0;
      for(int c=0;c<6;c++){
        RECT rc{x,0,x+g_colW[c],hdrH};
        Rectangle(mem,rc.left,rc.top,rc.right+1,rc.bottom+1);
        DrawTextW(mem,hdr[c],-1,&rc,DT_CENTER|DT_VCENTER|DT_SINGLELINE|DT_NOPREFIX);
        x+=g_colW[c];
      }
      BitBlt(dc,0,0,cr.right,cr.bottom,mem,0,0,SRCCOPY);
      SelectObject(mem,open_);
      SelectObject(mem,GetStockObject(NULL_BRUSH));
      DeleteObject(pen); DeleteObject(brSel); DeleteObject(brAlt); DeleteObject(brW);
      DeleteObject(brTot); DeleteObject(brHdr);
      SelectObject(mem,obm); DeleteObject(bmp); DeleteDC(mem);
      EndPaint(h,&ps); return 0;
    }
  }
  return DefWindowProcW(h,m,w,l);
}

static void SafeInitAd(HWND h){ __try{ InitAd(h); } __except(EXCEPTION_EXECUTE_HANDLER){} }
static void SafeShutdownAd(){ __try{ ShutdownAd(); } __except(EXCEPTION_EXECUTE_HANDLER){} }


// ------------------------------ ad diagnostics ------------------------------
static std::wstring ProbeAdNetwork(){
  wchar_t b[256];
  HINTERNET ses=WinHttpOpen(L"DCE/1.0",WINHTTP_ACCESS_TYPE_DEFAULT_PROXY,
    WINHTTP_NO_PROXY_NAME,WINHTTP_NO_PROXY_BYPASS,0);
  if(!ses) return L"network probe: WinHttpOpen failed\n";
  WinHttpSetTimeouts(ses,5000,5000,5000,8000);
  HINTERNET con=WinHttpConnect(ses,L"bauval.org",443,0);
  if(!con){ WinHttpCloseHandle(ses); return L"network probe: connect failed\n"; }
  HINTERNET req=WinHttpOpenRequest(con,L"GET",L"/21/cc6110df70757ec65d1fb19c58dea6f7",
    nullptr,WINHTTP_NO_REFERER,nullptr,WINHTTP_FLAG_SECURE);
  if(!req){ WinHttpCloseHandle(con); WinHttpCloseHandle(ses); return L"network probe: request create failed\n"; }
  if(!WinHttpSendRequest(req,WINHTTP_NO_ADDITIONAL_HEADERS,0,WINHTTP_NO_REQUEST_DATA,0,0,0)){
    swprintf(b,256,L"network probe: send failed err=%lu\n",GetLastError());
    WinHttpCloseHandle(req); WinHttpCloseHandle(con); WinHttpCloseHandle(ses); return b;
  }
  if(!WinHttpReceiveResponse(req,nullptr)){
    swprintf(b,256,L"network probe: receive failed err=%lu (12175 = TLS/cert problem)\n",GetLastError());
    WinHttpCloseHandle(req); WinHttpCloseHandle(con); WinHttpCloseHandle(ses); return b;
  }
  DWORD status=0, sz=sizeof status;
  WinHttpQueryHeaders(req,WINHTTP_QUERY_STATUS_CODE|WINHTTP_QUERY_FLAG_NUMBER,
    WINHTTP_HEADER_NAME_BY_INDEX,&status,&sz,WINHTTP_NO_HEADER_INDEX);
  DWORD total=0, avail=0; char buf[4096];
  while(WinHttpQueryDataAvailable(req,&avail)&&avail>0){
    DWORD chunk=(avail>sizeof(buf))?sizeof(buf):avail, rd=0;
    if(!WinHttpReadData(req,buf,chunk,&rd)||rd==0) break;
    total+=rd; if(total>200000) break;
  }
  swprintf(b,256,L"network probe: HTTPS status=%lu, ad-script bytes=%lu\n",status,total);
  WinHttpCloseHandle(req); WinHttpCloseHandle(con); WinHttpCloseHandle(ses);
  return b;
}

static std::wstring DiagnoseAds(){
  std::wstring r=L"=== DAILY CASH ENTRY - AD DIAGNOSTICS ===\n\n";
  wchar_t b[512];
  if(g_srvThread&&g_srvRun){
    swprintf(b,512,L"[OK] Embedded ad server running\n     Port : %u\n     URL  : %s\n",
      (unsigned)g_srvPort,g_adUrl.c_str());
  } else {
    swprintf(b,512,L"[!!] Embedded ad server NOT running - ads disabled by design\n");
  }
  r+=b; r+=L"\n";
  if(g_wv2Active)      r+=L"[OK] Engine: WebView2 (Chromium/Edge) - ACTIVE\n";
  else if(g_wv2Runtime)r+=L"[..] Engine: WebView2 runtime found, controller not ready\n";
  else if(g_pBrowser)  r+=L"[..] Engine: Internet Explorer (legacy fallback) - ACTIVE\n";
  else                 r+=L"[--] Engine: none initialized\n";
  r+=L"\n";
  r+=ProbeAdNetwork();
  r+=L"\n--- How to read this ---\n";
  r+=L"status=200 + bytes>0, but slot blank  ->  the network returned NO AD (no-fill).\n";
  r+=L"                                          That is a publisher/domain/account setting,\n";
  r+=L"                                          not an app bug. Whitelist your domain in Adsterra.\n";
  r+=L"send/receive failed or status=0       ->  no internet / firewall / TLS issue on this PC.\n";
  return r;
}

// ------------------------------ main layout --------------------------------
static void Layout(HWND hwnd){
  if(!g_hList) return;
  RECT cr; GetClientRect(hwnd,&cr);
  int W=cr.right,H=cr.bottom;
  if(W<=0||H<=0) return;
  int M=S(16);

  HWND tb[6]; int n=0;
  for(int i=0;i<6;i++) if(g_btn[i]&&IsWindowVisible(g_btn[i])) tb[n++]=g_btn[i];
  int gap=S(10), btnH=S(40), btnY=S(98);
  if(n>0){
    int totalGap=(n-1)*gap;
    int bw=(W-2*M-totalGap)/n;
    int minW=S(104), maxW=S(240);
    if(bw<minW) bw=minW;
    if(bw>maxW) bw=maxW;
    int rowW=n*bw+totalGap;
    int x=(rowW<W)?((W-rowW)/2):M;
    for(int i=0;i<n;i++){ MoveWindow(tb[i],x,btnY,bw,btnH,TRUE); x+=bw+gap; }
  }

  int cardY=btnY+btnH+S(14);
  int cardH=S(78);
  int cgap=S(12);
  int cardspace=W-2*M-3*cgap;
  if(cardspace<S(320)) cardspace=S(320);
  int cw=cardspace/4;
  int rem=cardspace%4;
  int cx=M;
  for(int i=0;i<4;i++){
    int width=cw+(i<rem?1:0);
    g_cardRects[i]={cx,cardY,cx+width,cardY+cardH};
    cx+=width+cgap;
  }

  g_listTop=cardY+cardH+S(34);
  int statusH=S(28);
  int adW=S(AD_W), adH=S(AD_H);
  int adY=H-statusH-S(10)-adH;
  if(adY<0) adY=0;
  int adX=(W-adW)/2; if(adX<M) adX=M;
  g_adRect={adX,adY,adX+adW,adY+adH};
  if(g_hAdHost) MoveWindow(g_hAdHost,adX,adY,adW,adH,TRUE);
  if(g_wv2Controller){ RECT rc; GetClientRect(g_hAdHost,&rc); g_wv2Controller->put_Bounds(rc); }

  int lw=W-2*M;
  if(lw<S(320)) lw=S(320);
  int lh=adY-S(24)-g_listTop;
  if(lh<S(60)) lh=S(60);
  MoveWindow(g_hList,M,g_listTop,lw,lh,TRUE);

  const int pct[6]={13,27,15,12,15,18};
  int usedX=0;
  for(int i=0;i<6;i++){
    if(i==5) g_colW[i]=lw-usedX;
    else{ g_colW[i]=MulDiv(lw,pct[i],100); usedX+=g_colW[i]; }
  }

  ListRebuild();
  InvalidateRect(hwnd,nullptr,FALSE);
}

static void RefreshList(HWND hwnd){
  auto rows=CurrentRows(); Totals t=CalcTotals(rows);
  g_disp.clear(); g_rowMap.clear();
  for(int idx:rows){
    auto& e=g_entries[idx]; DispRow r{};
    r.c[0]=e.date; r.c[1]=e.name;
    r.c[2]=FmtMoney(e.amount); r.c[3]=FmtMoney(e.exp);
    r.c[4]=FmtMoney(e.swipe); r.c[5]=FmtMoney(e.cash);
    r.total=false; g_disp.push_back(r); g_rowMap.push_back(idx);
  }
  if(!rows.empty()){
    DispRow r{}; r.c[1]=L"TOTAL";
    r.c[2]=FmtMoney(t.a); r.c[3]=FmtMoney(t.e); r.c[4]=FmtMoney(t.s); r.c[5]=FmtMoney(t.c);
    r.total=true; g_disp.push_back(r); g_rowMap.push_back(-1);
  }
  if(g_selRow>=(int)g_disp.size()) g_selRow=(int)g_disp.size()-1;
  bool has=false;
  if(!g_viewAll) for(auto& e:g_entries) if(e.session==g_view){ has=true; break; }
  g_moreVisible=has;
  ShowWindow(g_btn[BTN_MORE],has?SW_SHOW:SW_HIDE);
  Layout(hwnd);
  ListRebuild();
}
static void SelectEntryRow(int entryIdx){
  for(size_t i=0;i<g_rowMap.size();i++)
    if(g_rowMap[i]==entryIdx){ ListSelect((int)i); break; }
}

// ------------------------------ entry dialog -------------------------------
struct EntryDlg{
  HWND hDate,hName,hAmount,hExp,hSwipe,hCash,hHint;
  Entry* out; std::wstring title,defDate;
  bool ok,done,updating;
};
static void RecalcCash(EntryDlg* d){
  if(d->updating) return;
  double a=0,e=0,s=0;
  ParseMoney(GetText(d->hAmount),a); ParseMoney(GetText(d->hExp),e); ParseMoney(GetText(d->hSwipe),s);
  d->updating=true;
  SetWindowTextW(d->hCash,PlainNum(a-e-s).c_str());
  d->updating=false;
}
static void EntrySave(EntryDlg* d,HWND hwnd){
  std::wstring name=Trim(GetText(d->hName));
  if(name.empty()){ MessageBoxW(hwnd,L"Please enter the operator name.",L"Daily Cash Entry",MB_ICONWARNING); SetFocus(d->hName); return; }
  std::wstring date;
  if(!NormDate(Trim(GetText(d->hDate)),date)){ MessageBoxW(hwnd,L"Date must be dd/mm/yyyy (example: 04/12/2026).",L"Daily Cash Entry",MB_ICONWARNING); SetFocus(d->hDate); return; }
  double a=0,e=0,s=0,c=0;
  if(!ParseMoney(Trim(GetText(d->hAmount)),a)){ MessageBoxW(hwnd,L"Please enter a valid Amount (words are OK, e.g. 'cash 500').",L"Daily Cash Entry",MB_ICONWARNING); SetFocus(d->hAmount); return; }
  std::wstring se=Trim(GetText(d->hExp)),sw=Trim(GetText(d->hSwipe)),sc=Trim(GetText(d->hCash));
  if(!se.empty()&&!ParseMoney(se,e)){ MessageBoxW(hwnd,L"Expense needs a number. Words are ignored, e.g. 'refund 200'.",L"Daily Cash Entry",MB_ICONWARNING); SetFocus(d->hExp); return; }
  if(!sw.empty()&&!ParseMoney(sw,s)){ MessageBoxW(hwnd,L"Swipe / QR needs a number. Words are ignored, e.g. 'qr 1500'.",L"Daily Cash Entry",MB_ICONWARNING); SetFocus(d->hSwipe); return; }
  if(sc.empty()) c=a-e-s;
  else if(!ParseMoney(sc,c)){ MessageBoxW(hwnd,L"Cash Paid needs a number. Words are ignored, e.g. 'cash 1670'.",L"Daily Cash Entry",MB_ICONWARNING); SetFocus(d->hCash); return; }
  if(!name.empty()) CharUpperW(&name[0]);
  d->out->date=date; d->out->name=name; d->out->amount=a; d->out->exp=e; d->out->swipe=s; d->out->cash=c;
  d->ok=true; d->done=true;
}
static LRESULT CALLBACK EntryProc(HWND h,UINT m,WPARAM w,LPARAM l){
  EntryDlg* d=(EntryDlg*)GetWindowLongPtrW(h,GWLP_USERDATA);
  switch(m){
    case WM_CREATE:{
      CREATESTRUCTW* cs=(CREATESTRUCTW*)l;
      d=(EntryDlg*)cs->lpCreateParams;
      SetWindowLongPtrW(h,GWLP_USERDATA,(LONG_PTR)d);
      RECT cr; GetClientRect(h,&cr); int W=cr.right;
      d->updating=true;
      const wchar_t* labels[6]={L"DATE (DD/MM/YYYY)",L"OPERATOR NAME",L"AMOUNT",L"EXPENSE",L"SWIPE / QR",L"CASH PAID (AUTO - EDITABLE)"};
      HWND edits[6]={nullptr,nullptr,nullptr,nullptr,nullptr,nullptr};
      for(int i=0;i<6;i++){
        int y=S(68)+i*S(62);
        HWND st=CreateWindowExW(0,L"STATIC",labels[i],WS_CHILD|WS_VISIBLE|SS_LEFT,
          S(20),y,W-S(40),S(16),h,(HMENU)(INT_PTR)(30+i),g_hInst,nullptr);
        SendMessageW(st,WM_SETFONT,(WPARAM)g_fontB,TRUE);
        edits[i]=CreateWindowExW(0,L"EDIT",L"",WS_CHILD|WS_VISIBLE|WS_BORDER|WS_TABSTOP|ES_AUTOHSCROLL,
          S(20),y+S(20),W-S(40),S(28),h,(HMENU)(INT_PTR)(10+i),g_hInst,nullptr);
        SendMessageW(edits[i],WM_SETFONT,(WPARAM)g_font,TRUE);
        SendMessageW(edits[i],EM_SETLIMITTEXT,i==1?64:(i==0?10:16),0);
      }
      d->hDate=edits[0]; d->hName=edits[1]; d->hAmount=edits[2];
      d->hExp=edits[3]; d->hSwipe=edits[4]; d->hCash=edits[5];
      SetWindowTextW(d->hDate,d->defDate.c_str());
      SetWindowTextW(d->hExp,L"0"); SetWindowTextW(d->hSwipe,L"0"); SetWindowTextW(d->hCash,L"0");
      d->hHint=CreateWindowExW(0,L"STATIC",L"Auto: Amount - Expense - Swipe. Words OK (refund 200).",
        WS_CHILD|WS_VISIBLE|SS_LEFT,S(20),S(434),W-S(40),S(16),h,(HMENU)40,g_hInst,nullptr);
      SendMessageW(d->hHint,WM_SETFONT,(WPARAM)g_fontSmall,TRUE);
      MakeBtn(h,L"SAVE ENTRY",1,C_GREEN);
      MakeBtn(h,L"CANCEL",2,RGB(100,116,139));
      MoveWindow(GetDlgItem(h,1),W-S(20)-S(110)-S(10)-S(140),S(462),S(140),S(36),TRUE);
      MoveWindow(GetDlgItem(h,2),W-S(20)-S(110),S(462),S(110),S(36),TRUE);
      d->updating=false;
      return 0;
    }
    case WM_PAINT:{
      PAINTSTRUCT ps; HDC dc=BeginPaint(h,&ps);
      RECT cr; GetClientRect(h,&cr);
      GradientRect(dc,0,0,cr.right,S(56),C_INDIGO,C_PINK,GRADIENT_FILL_RECT_H);
      SetBkMode(dc,TRANSPARENT); SetTextColor(dc,RGB(255,255,255));
      HGDIOBJ of=SelectObject(dc,g_fontBig);
      RECT tr{S(16),S(12),cr.right-S(16),S(48)};
      DrawTextW(dc,d?d->title.c_str():L"ADD OPERATOR",-1,&tr,DT_LEFT|DT_SINGLELINE|DT_VCENTER);
      SelectObject(dc,of); EndPaint(h,&ps); return 0;
    }
    case WM_CTLCOLORSTATIC:{
      HDC dc=(HDC)w; SetBkMode(dc,TRANSPARENT);
      SetTextColor(dc,(HWND)l==(d?d->hHint:nullptr)?RGB(148,163,184):RGB(235,235,235));
      return (LRESULT)GetStockObject(NULL_BRUSH);
    }
    case WM_CTLCOLOREDIT:{
      HDC dc=(HDC)w; SetTextColor(dc,RGB(15,23,42));
      if(d&&(HWND)l==d->hCash){ SetBkColor(dc,RGB(236,253,245)); return (LRESULT)g_brCash; }
      SetBkColor(dc,RGB(255,255,255)); return (LRESULT)g_brWhite;
    }
    case WM_DRAWITEM:{
      PaintBtn((LPDRAWITEMSTRUCT)l,C_BG1,C_BG1); return TRUE;
    }
    case WM_COMMAND:{
      if(!d) break;
      int id=LOWORD(w),code=HIWORD(w);
      if(code==EN_CHANGE&&((HWND)l==d->hAmount||(HWND)l==d->hExp||(HWND)l==d->hSwipe)) RecalcCash(d);
      if(id==1) EntrySave(d,h);
      if(id==2) d->done=true;
      return 0;
    }
    case WM_CLOSE: if(d) d->done=true; return 0;
  }
  return DefWindowProcW(h,m,w,l);
}
static bool ShowEntry(HWND parent,const std::wstring& title,const std::wstring& defDate,Entry& out){
  EntryDlg* d=new EntryDlg{};
  d->out=&out; d->title=title; d->defDate=defDate;
  DWORD style=WS_POPUP|WS_CAPTION|WS_SYSMENU;
  RECT rc{0,0,S(400),S(514)};
  AdjustWindowRect(&rc,style,FALSE);
  int w=rc.right-rc.left,h=rc.bottom-rc.top;
  RECT pr; GetWindowRect(parent,&pr);
  int x=pr.left+((pr.right-pr.left)-w)/2,y=pr.top+((pr.bottom-pr.top)-h)/2;
  EnableWindow(parent,FALSE);
  HWND dlg=CreateWindowExW(WS_EX_DLGMODALFRAME,L"DCEEntryDlg",title.c_str(),style,
    x,y,w,h,parent,nullptr,g_hInst,d);
  ShowWindow(dlg,SW_SHOW); UpdateWindow(dlg); SetFocus(d->hName);
  MSG msg;
  while(!d->done){
    INT_PTR r=GetMessageW(&msg,nullptr,0,0);
    if(r<=0){ if(r==0) PostQuitMessage((int)msg.wParam); break; }
    if(!IsDialogMessageW(dlg,&msg)){ TranslateMessage(&msg); DispatchMessageW(&msg); }
  }
  DestroyWindow(dlg);
  EnableWindow(parent,TRUE); SetForegroundWindow(parent);
  bool ok=d->ok; delete d; return ok;
}

// ------------------------------ view dialog --------------------------------
struct ViewDlg{
  HWND hList; std::vector<std::wstring> vals,disp;
  int sel,initSel; bool ok,done;
};
static LRESULT CALLBACK ViewProc(HWND h,UINT m,WPARAM w,LPARAM l){
  ViewDlg* d=(ViewDlg*)GetWindowLongPtrW(h,GWLP_USERDATA);
  switch(m){
    case WM_CREATE:{
      CREATESTRUCTW* cs=(CREATESTRUCTW*)l;
      d=(ViewDlg*)cs->lpCreateParams;
      SetWindowLongPtrW(h,GWLP_USERDATA,(LONG_PTR)d);
      RECT cr; GetClientRect(h,&cr); int W=cr.right,H=cr.bottom;
      HWND st=CreateWindowExW(0,L"STATIC",L"SELECT A SAVED DATE TO VIEW:",WS_CHILD|WS_VISIBLE|SS_LEFT,
        S(20),S(68),W-S(40),S(16),h,(HMENU)30,g_hInst,nullptr);
      SendMessageW(st,WM_SETFONT,(WPARAM)g_fontB,TRUE);
      d->hList=CreateWindowExW(0,L"LISTBOX",L"",WS_CHILD|WS_VISIBLE|WS_BORDER|WS_TABSTOP|WS_VSCROLL|LBS_NOTIFY|LBS_HASSTRINGS,
        S(20),S(92),W-S(40),H-S(92)-S(70),h,(HMENU)20,g_hInst,nullptr);
      SendMessageW(d->hList,WM_SETFONT,(WPARAM)g_font,TRUE);
      for(auto& s:d->disp) SendMessageW(d->hList,LB_ADDSTRING,0,(LPARAM)s.c_str());
      SendMessageW(d->hList,LB_SETCURSEL,d->initSel,0);
      MakeBtn(h,L"VIEW",1,C_PURPLE);
      MakeBtn(h,L"CANCEL",2,RGB(100,116,139));
      MoveWindow(GetDlgItem(h,1),W-S(20)-S(110)-S(10)-S(110),H-S(56),S(110),S(36),TRUE);
      MoveWindow(GetDlgItem(h,2),W-S(20)-S(110),H-S(56),S(110),S(36),TRUE);
      return 0;
    }
    case WM_PAINT:{
      PAINTSTRUCT ps; HDC dc=BeginPaint(h,&ps);
      RECT cr; GetClientRect(h,&cr);
      GradientRect(dc,0,0,cr.right,S(56),C_PURPLE,C_PINK,GRADIENT_FILL_RECT_H);
      SetBkMode(dc,TRANSPARENT); SetTextColor(dc,RGB(255,255,255));
      HGDIOBJ of=SelectObject(dc,g_fontBig);
      RECT tr{S(16),S(12),cr.right-S(16),S(48)};
      DrawTextW(dc,L"VIEW DATA",-1,&tr,DT_LEFT|DT_SINGLELINE|DT_VCENTER);
      SelectObject(dc,of); EndPaint(h,&ps); return 0;
    }
    case WM_CTLCOLORSTATIC:{
      HDC dc=(HDC)w; SetBkMode(dc,TRANSPARENT); SetTextColor(dc,RGB(235,235,235));
      return (LRESULT)GetStockObject(NULL_BRUSH);
    }
    case WM_CTLCOLORLISTBOX:{
      HDC dc=(HDC)w; SetTextColor(dc,RGB(15,23,42)); SetBkColor(dc,RGB(255,255,255));
      return (LRESULT)g_brWhite;
    }
    case WM_DRAWITEM: PaintBtn((LPDRAWITEMSTRUCT)l,C_BG1,C_BG1); return TRUE;
    case WM_COMMAND:{
      if(!d) break;
      int id=LOWORD(w),code=HIWORD(w);
      if(id==20&&code==LBN_DBLCLK) id=1;
      if(id==1){
        LRESULT s=SendMessageW(d->hList,LB_GETCURSEL,0,0);
        if(s==LB_ERR){ MessageBoxW(h,L"Please select a date.",L"Daily Cash Entry",MB_ICONINFORMATION); return 0; }
        d->sel=(int)s; d->ok=true; d->done=true;
      }
      if(id==2) d->done=true;
      return 0;
    }
    case WM_CLOSE: if(d) d->done=true; return 0;
  }
  return DefWindowProcW(h,m,w,l);
}
static bool ShowView(HWND parent,std::wstring& selOut,bool& allOut){
  auto sessions=GroupSessions();
  std::sort(sessions.begin(),sessions.end(),[](const std::wstring& a,const std::wstring& b){ return DateKey(a)>DateKey(b); });
  ViewDlg* d=new ViewDlg{};
  d->vals.push_back(L"");
  wchar_t b[128];
  swprintf(b,128,L"All Dates  (%d entries)",(int)g_entries.size());
  d->disp.push_back(b);
  d->initSel=0;
  for(auto& s:sessions){
    int cnt=0; for(auto& e:g_entries) if(e.session==s) cnt++;
    d->vals.push_back(s);
    swprintf(b,128,L"%s  (%d entries)",s.c_str(),cnt);
    d->disp.push_back(b);
    if(!g_viewAll&&s==g_view) d->initSel=(int)d->vals.size()-1;
  }
  DWORD style=WS_POPUP|WS_CAPTION|WS_SYSMENU;
  RECT rc{0,0,S(360),S(470)};
  AdjustWindowRect(&rc,style,FALSE);
  int w=rc.right-rc.left,h=rc.bottom-rc.top;
  RECT pr; GetWindowRect(parent,&pr);
  int x=pr.left+((pr.right-pr.left)-w)/2,y=pr.top+((pr.bottom-pr.top)-h)/2;
  EnableWindow(parent,FALSE);
  HWND dlg=CreateWindowExW(WS_EX_DLGMODALFRAME,L"DCEViewDlg",L"View Data",style,x,y,w,h,parent,nullptr,g_hInst,d);
  ShowWindow(dlg,SW_SHOW); UpdateWindow(dlg); SetFocus(d->hList);
  MSG msg;
  while(!d->done){
    INT_PTR r=GetMessageW(&msg,nullptr,0,0);
    if(r<=0){ if(r==0) PostQuitMessage((int)msg.wParam); break; }
    if(!IsDialogMessageW(dlg,&msg)){ TranslateMessage(&msg); DispatchMessageW(&msg); }
  }
  DestroyWindow(dlg);
  EnableWindow(parent,TRUE); SetForegroundWindow(parent);
  bool ok=d->ok;
  if(ok){ if(d->sel==0) allOut=true; else{ allOut=false; selOut=d->vals[d->sel]; } }
  delete d; return ok;
}

// ------------------------------ A4 printing --------------------------------
static BOOL CALLBACK PrintAbort(HDC,int){
  MSG m;
  while(PeekMessageW(&m,nullptr,0,0,PM_REMOVE)){
    if(m.message==WM_QUIT){ PostQuitMessage(0); return FALSE; }
    TranslateMessage(&m); DispatchMessageW(&m);
  }
  return TRUE;
}
static void PrintCurrent(HWND hwnd){
  if(g_printing) return;
  auto rows=CurrentRows();
  if(rows.empty()){ MessageBoxW(hwnd,L"No entries to print for this view.",L"Daily Cash Entry",MB_ICONINFORMATION); return; }
  Totals t=CalcTotals(rows);
  PRINTDLGW pd{}; pd.lStructSize=sizeof(pd); pd.hwndOwner=hwnd;
  pd.Flags=PD_RETURNDC|PD_NOSELECTION|PD_NOPAGENUMS|PD_USEDEVMODECOPIESANDCOLLATE;
  wchar_t dev[256]; DWORD dsz=256;
  HANDLE hPr=nullptr;
  if(GetDefaultPrinterW(dev,&dsz)&&OpenPrinterW(dev,&hPr,nullptr)){
    LONG need=DocumentPropertiesW(hwnd,hPr,dev,nullptr,nullptr,0);
    if(need>0){
      HGLOBAL hDM=GlobalAlloc(GHND,need);
      if(hDM){
        DEVMODEW* dm=(DEVMODEW*)GlobalLock(hDM);
        if(DocumentPropertiesW(hwnd,hPr,dev,dm,dm,DM_OUT_BUFFER)==IDOK){
          dm->dmFields|=DM_PAPERSIZE|DM_ORIENTATION;
          dm->dmPaperSize=DMPAPER_A4; dm->dmOrientation=DMORIENT_PORTRAIT;
          pd.hDevMode=hDM;
        } else { GlobalFree(hDM); }
        GlobalUnlock(hDM);
      }
    }
    ClosePrinter(hPr);
  }
  if(!PrintDlgW(&pd)){
    if(pd.hDevMode) GlobalFree(pd.hDevMode);
    if(pd.hDevNames) GlobalFree(pd.hDevNames);
    return;
  }
  g_printing=true;
  HDC dc=pd.hDC;
  SetAbortProc(dc,PrintAbort);
  DOCINFOW di{}; di.cbSize=sizeof(di); di.lpszDocName=L"Daily Cash Entry";
  if(StartDocW(dc,&di)>0){
    int px=GetDeviceCaps(dc,HORZRES),py=GetDeviceCaps(dc,VERTRES);
    int dpiX=GetDeviceCaps(dc,LOGPIXELSX),dpiY=GetDeviceCaps(dc,LOGPIXELSY);
    const double base[6]={95,175,110,85,110,115};
    double scale=std::min(dpiX/96.0,(double)px/710.0);
    int cw[6],tableW=0;
    for(int i=0;i<6;i++){ cw[i]=(int)(base[i]*scale); tableW+=cw[i]; }
    int x0=(px-tableW)/2;
    int rowH=(int)(26*scale),hdrH=(int)(28*scale),pad=(int)(6*scale);
    HFONT pf=CreateFontW(-MulDiv(10,dpiY,72),0,0,0,FW_NORMAL,0,0,0,DEFAULT_CHARSET,
      OUT_DEFAULT_PRECIS,CLIP_DEFAULT_PRECIS,CLEARTYPE_QUALITY,DEFAULT_PITCH,L"Segoe UI");
    HFONT pfb=CreateFontW(-MulDiv(10,dpiY,72),0,0,0,FW_BOLD,0,0,0,DEFAULT_CHARSET,
      OUT_DEFAULT_PRECIS,CLIP_DEFAULT_PRECIS,CLEARTYPE_QUALITY,DEFAULT_PITCH,L"Segoe UI");
    HFONT pft=CreateFontW(-MulDiv(16,dpiY,72),0,0,0,FW_BOLD,0,0,0,DEFAULT_CHARSET,
      OUT_DEFAULT_PRECIS,CLIP_DEFAULT_PRECIS,CLEARTYPE_QUALITY,DEFAULT_PITCH,L"Segoe UI");
    HPEN pen=CreatePen(PS_SOLID,std::max(1,(int)scale),RGB(148,163,184));
    HBRUSH brHdr=CreateSolidBrush(RGB(29,78,216)),brAlt=CreateSolidBrush(RGB(241,245,249)),
      brW=CreateSolidBrush(RGB(255,255,255)),brTot=CreateSolidBrush(RGB(254,243,199));
    HGDIOBJ open_=SelectObject(dc,pen);
    const wchar_t* hdr[6]={L"DATE",L"NAME",L"AMOUNT",L"EXP",L"SWIPE",L"CASH PAID"};
    int y=0;
    auto drawHeader=[&](){
      int x=x0;
      SelectObject(dc,brHdr); SelectObject(dc,pfb);
      SetBkMode(dc,TRANSPARENT); SetTextColor(dc,RGB(255,255,255));
      for(int i=0;i<6;i++){
        RECT r{x,y,x+cw[i],y+hdrH};
        Rectangle(dc,r.left,r.top,r.right+1,r.bottom+1);
        DrawTextW(dc,hdr[i],-1,&r,DT_CENTER|DT_VCENTER|DT_SINGLELINE);
        x+=cw[i];
      }
      y+=hdrH;
    };
    auto newPage=[&](bool first){
      if(!first) EndPage(dc);
      StartPage(dc);
      y=(int)(36*scale);
      SelectObject(dc,pft); SetBkMode(dc,TRANSPARENT); SetTextColor(dc,RGB(30,27,75));
      RECT tr{0,y,px,y+(int)(30*scale)};
      DrawTextW(dc,L"DAILY CASH ENTRY",-1,&tr,DT_CENTER|DT_SINGLELINE);
      y+=(int)(34*scale);
      SelectObject(dc,pfb); SetTextColor(dc,RGB(71,85,105));
      std::wstring sub=L"Date: "+ViewLabel();
      RECT sr{0,y,px,y+(int)(22*scale)};
      DrawTextW(dc,sub.c_str(),-1,&sr,DT_CENTER|DT_SINGLELINE);
      y+=(int)(28*scale);
      drawHeader();
    };
    auto drawRow=[&](const std::wstring cols[6],bool total,int alt,bool negCash){
      SelectObject(dc,pfb);
      RECT mr{0,0,cw[1]-2*pad,0};
      DrawTextW(dc,cols[1].c_str(),-1,&mr,DT_CALCRECT|DT_WORDBREAK|DT_EDITCONTROL|DT_NOPREFIX);
      int rh=std::max(rowH,(int)mr.bottom+2*(int)(4*scale));
      if(y+rh>py-(int)(30*scale)){ newPage(false); }
      int x=x0;
      SelectObject(dc,total?brTot:(alt?brAlt:brW));
      for(int i=0;i<6;i++){
        RECT r{x,y,x+cw[i],y+rh};
        Rectangle(dc,r.left,r.top,r.right+1,r.bottom+1);
        COLORREF tc=total?RGB(146,64,14):(i==0?RGB(71,85,105):RGB(15,23,42));
        if(i==5&&negCash&&!total) tc=RGB(220,38,38);
        SetTextColor(dc,tc);
        RECT tr=r;
        if(i==1){
          tr.left+=pad; tr.right-=pad; tr.top+=(int)(4*scale); tr.bottom-=(int)(4*scale);
          DrawTextW(dc,cols[i].c_str(),-1,&tr,DT_LEFT|DT_TOP|DT_WORDBREAK|DT_EDITCONTROL|DT_NOPREFIX);
        } else {
          UINT fmt=DT_VCENTER|DT_SINGLELINE;
          if(i==0) fmt|=DT_CENTER;
          else{ fmt|=DT_RIGHT; tr.right-=pad; }
          DrawTextW(dc,cols[i].c_str(),-1,&tr,fmt);
        }
        x+=cw[i];
      }
      y+=rh;
    };
    newPage(true);
    int alt=0;
    for(int idx:rows){
      auto& e=g_entries[idx];
      std::wstring cols[6]={e.date,e.name,FmtMoney(e.amount),FmtMoney(e.exp),FmtMoney(e.swipe),FmtMoney(e.cash)};
      drawRow(cols,false,(alt++%2)==1,e.cash<-0.004);
    }
    std::wstring tot[6]={L"",L"TOTAL",FmtMoney(t.a),FmtMoney(t.e),FmtMoney(t.s),FmtMoney(t.c)};
    drawRow(tot,true,0,false);
    EndPage(dc); EndDoc(dc);
    SelectObject(dc,open_);
    DeleteObject(pf); DeleteObject(pfb); DeleteObject(pft); DeleteObject(pen);
    DeleteObject(brHdr); DeleteObject(brAlt); DeleteObject(brW); DeleteObject(brTot);
  }
  DeleteDC(dc);
  if(pd.hDevMode) GlobalFree(pd.hDevMode);
  if(pd.hDevNames) GlobalFree(pd.hDevNames);
  g_printing=false;
}

// ------------------------------ main actions -------------------------------
static void DoAdd(HWND hwnd){
  g_viewAll=false; g_view=g_today;
  RefreshList(hwnd);
  Entry e{};
  if(ShowEntry(hwnd,L"ADD OPERATOR",g_today,e)){
    e.session=g_today;
    int pos=InsertEntry(e);
    g_dirty=true; SaveXlsx();
    RefreshList(hwnd); SelectEntryRow(pos);
  }
}
static void DoMore(HWND hwnd){
  std::wstring ses=g_viewAll?g_today:g_view;
  Entry e{};
  if(ShowEntry(hwnd,L"ADD MORE",ses,e)){
    e.session=ses;
    int pos=InsertEntry(e);
    g_viewAll=false; g_view=ses;
    g_dirty=true; SaveXlsx();
    RefreshList(hwnd); SelectEntryRow(pos);
  }
}
static void DoView(HWND hwnd){
  std::wstring sel; bool all=false;
  if(ShowView(hwnd,sel,all)){
    g_viewAll=all; if(!all) g_view=sel;
    RefreshList(hwnd);
  }
}
static void DoDelete(HWND hwnd){
  int sel=g_selRow;
  if(sel<0){ MessageBoxW(hwnd,L"Select an entry row to delete.",L"Daily Cash Entry",MB_ICONINFORMATION); return; }
  if(sel>=(int)g_rowMap.size()||g_rowMap[sel]<0){ MessageBoxW(hwnd,L"The TOTAL row cannot be deleted.",L"Daily Cash Entry",MB_ICONINFORMATION); return; }
  int idx=g_rowMap[sel];
  std::wstring q=L"Delete entry \""+g_entries[idx].name+L"\" ("+g_entries[idx].date+L") ?";
  if(MessageBoxW(hwnd,q.c_str(),L"Daily Cash Entry",MB_YESNO|MB_ICONQUESTION)!=IDYES) return;
  g_entries.erase(g_entries.begin()+idx);
  g_dirty=true; SaveXlsx(); RefreshList(hwnd);
}
static void DoExcel(HWND hwnd){
  if(GetFileAttributesW(g_filePath.c_str())==INVALID_FILE_ATTRIBUTES) SaveXlsx();
  HINSTANCE r=ShellExecuteW(hwnd,L"open",g_filePath.c_str(),nullptr,nullptr,SW_SHOWNORMAL);
  if((INT_PTR)r<=32){
    std::wstring m=L"Could not open Excel automatically.\nYour file is saved at:\n"+g_filePath;
    MessageBoxW(hwnd,m.c_str(),L"Daily Cash Entry",MB_ICONINFORMATION);
  }
}

// ------------------------------ main window --------------------------------
static LRESULT CALLBACK MainProc(HWND h,UINT m,WPARAM w,LPARAM l){
  switch(m){
    case WM_CREATE:{
      g_btn[BTN_ADD]=MakeBtn(h,L"+ ADD OPERATOR",101,C_GREEN);
      g_btn[BTN_MORE]=MakeBtn(h,L"+ ADD MORE",102,C_BLUE);
      g_btn[BTN_VIEW]=MakeBtn(h,L"VIEW DATA",103,C_PURPLE);
      g_btn[BTN_PRINT]=MakeBtn(h,L"PRINT A4",104,C_AMBER);
      g_btn[BTN_DEL]=MakeBtn(h,L"DELETE",105,C_RED);
      g_btn[BTN_XLS]=MakeBtn(h,L"OPEN EXCEL",106,C_TEAL);
      ShowWindow(g_btn[BTN_MORE],SW_HIDE);
      g_hList=CreateWindowExW(0,L"DCEList",L"",WS_CHILD|WS_VISIBLE|WS_TABSTOP|WS_VSCROLL,
        0,0,10,10,h,(HMENU)200,g_hInst,nullptr);
      RefreshList(h); Layout(h);
      SetTimer(h,1,15000,nullptr);
      SafeInitAd(h); Layout(h);
      return 0;
    }
    case WM_SIZE: Layout(h); return 0;
    case WM_GETMINMAXINFO:{
      MINMAXINFO* mm=(MINMAXINFO*)l;
      int minH=S(98)+S(40)+S(14)+S(78)+S(34)+S(80)+S(24)+S(AD_H)+S(10)+S(28);
      mm->ptMinTrackSize.x=S(900);
      mm->ptMinTrackSize.y=minH;
      return 0;
    }
    case WM_ERASEBKGND:{
      HDC dc=(HDC)w; RECT cr; GetClientRect(h,&cr);
      GradientRect(dc,0,0,cr.right,cr.bottom,C_BG1,C_BG2,GRADIENT_FILL_RECT_V);
      return 1;
    }
    case WM_PAINT:{
      PAINTSTRUCT ps; HDC dc=BeginPaint(h,&ps);
      RECT cr; GetClientRect(h,&cr); int W=cr.right,H=cr.bottom;
      SetBkMode(dc,TRANSPARENT);
      GradientRect(dc,0,0,W,S(84),C_INDIGO,C_PINK,GRADIENT_FILL_RECT_H);
      if(g_hIcon) DrawIconEx(dc,S(18),S(22),g_hIcon,S(40),S(40),0,nullptr,DI_NORMAL);
      HGDIOBJ of=SelectObject(dc,g_fontTitle);
      SetTextColor(dc,RGB(255,255,255));
      RECT tr{S(70),S(12),W-S(220),S(46)};
      DrawTextW(dc,L"DAILY CASH ENTRY",-1,&tr,DT_LEFT|DT_SINGLELINE|DT_VCENTER);
      SelectObject(dc,g_fontSmall);
      SetTextColor(dc,RGB(226,232,240));
      RECT sr{S(70),S(48),W-S(220),S(70)};
      DrawTextW(dc,L"Operator cash register - auto-saved to Excel",-1,&sr,DT_LEFT|DT_SINGLELINE);
      SelectObject(dc,g_fontB);
      SetTextColor(dc,RGB(255,255,255));
      std::wstring td=L"Today: "+g_today;
      RECT dr{W-S(230),S(28),W-S(20),S(56)};
      DrawTextW(dc,td.c_str(),-1,&dr,DT_RIGHT|DT_SINGLELINE|DT_VCENTER);
      auto rows=CurrentRows(); Totals t=CalcTotals(rows);
      const COLORREF cc[4]={C_BLUE,C_RED,C_PURPLE,C_GREEN};
      const wchar_t* cl[4]={L"TOTAL AMOUNT",L"TOTAL EXPENSE",L"SWIPE / QR",L"CASH PAID"};
      double cv[4]={t.a,t.e,t.s,t.c};
      for(int i=0;i<4;i++){
        RECT r=g_cardRects[i];
        HBRUSH b=CreateSolidBrush(cc[i]); HPEN p=CreatePen(PS_SOLID,1,cc[i]);
        HGDIOBJ ob=SelectObject(dc,b),op=SelectObject(dc,p);
        RoundRect(dc,r.left,r.top,r.right,r.bottom,S(14),S(14));
        SelectObject(dc,ob); SelectObject(dc,op); DeleteObject(b); DeleteObject(p);
        SelectObject(dc,g_fontSmall); SetTextColor(dc,RGB(241,245,249));
        RECT lr{r.left+S(14),r.top+S(10),r.right-S(10),r.top+S(28)};
        DrawTextW(dc,cl[i],-1,&lr,DT_LEFT|DT_SINGLELINE);
        SelectObject(dc,g_fontBig); SetTextColor(dc,RGB(255,255,255));
        std::wstring v=FmtMoney(cv[i]);
        RECT vr{r.left+S(14),r.top+S(30),r.right-S(10),r.bottom-S(8)};
        DrawTextW(dc,v.c_str(),-1,&vr,DT_LEFT|DT_SINGLELINE|DT_END_ELLIPSIS);
      }
      SelectObject(dc,g_fontB); SetTextColor(dc,RGB(226,232,240));
      std::wstring el=L"ENTRIES - "+ViewLabel();
      RECT er{S(16),g_listTop-S(26),W-S(16),g_listTop-S(6)};
      DrawTextW(dc,el.c_str(),-1,&er,DT_LEFT|DT_SINGLELINE);
      SelectObject(dc,g_fontSmall); SetTextColor(dc,RGB(148,163,184));
      RECT ar{0,g_adRect.top-S(16),W,g_adRect.top-S(3)};
      DrawTextW(dc,L"ADVERTISEMENT",-1,&ar,DT_CENTER|DT_SINGLELINE);
      RECT sbar{0,H-S(28),W,H};
      HBRUSH sb=CreateSolidBrush(RGB(15,23,42)); FillRect(dc,&sbar,sb); DeleteObject(sb);
      SelectObject(dc,g_fontSmall); SetTextColor(dc,RGB(148,163,184));
      std::wstring fp=L"File: "+g_filePath;
      RECT fr{S(12),H-S(24),W/2,H-S(6)};
      DrawTextW(dc,fp.c_str(),-1,&fr,DT_LEFT|DT_SINGLELINE|DT_PATH_ELLIPSIS);
      std::wstring state=g_saveFailed?L"NOT SAVED - close the Excel file!":(g_lastSave.empty()?L"Ready":L"Saved "+g_lastSave);
      wchar_t rb[256];
      swprintf(rb,256,L"%d entries | View: %s | %s",(int)g_entries.size(),ViewLabel().c_str(),state.c_str());
      if(g_saveFailed) SetTextColor(dc,RGB(248,113,113));
      RECT rr{W/2,H-S(24),W-S(12),H-S(6)};
      DrawTextW(dc,rb,-1,&rr,DT_RIGHT|DT_SINGLELINE|DT_END_ELLIPSIS);
      SelectObject(dc,of);
      EndPaint(h,&ps); return 0;
    }
    case WM_DRAWITEM:{
      LPDRAWITEMSTRUCT dis=(LPDRAWITEMSTRUCT)l;
      RECT br; GetWindowRect(dis->hwndItem,&br);
      MapWindowPoints(nullptr,h,(POINT*)&br,2);
      RECT cr; GetClientRect(h,&cr);
      PaintBtn(dis,BgAt(br.top,cr.bottom),BgAt(br.bottom,cr.bottom));
      return TRUE;
    }
    case WM_NOTIFY:{
      NMHDR* nh=(NMHDR*)l;
      if(nh->hwndFrom==g_hList&&nh->code==NM_CUSTOMDRAW){
        NMLVCUSTOMDRAW* n=(NMLVCUSTOMDRAW*)l; LRESULT ret=CDRF_DODEFAULT;
        if(n->nmcd.dwDrawStage==CDDS_PREPAINT) ret=CDRF_NOTIFYITEMDRAW;
        else if(n->nmcd.dwDrawStage==CDDS_ITEMPREPAINT){
          int i=(int)n->nmcd.dwItemSpec;
          bool total=(i<(int)g_rowMap.size()&&g_rowMap[i]<0);
          if(total){
            n->clrText=RGB(146,64,14); n->clrTextBk=RGB(254,243,199);
            SelectObject(n->nmcd.hdc,g_fontB); ret=CDRF_NEWFONT;
          } else if(n->nmcd.uItemState&CDIS_SELECTED){
            n->clrText=RGB(255,255,255); n->clrTextBk=C_INDIGO;
          } else {
            n->clrText=RGB(15,23,42);
            n->clrTextBk=(i%2)?RGB(238,242,255):RGB(255,255,255);
          }
        }
        SetWindowLongPtrW(h,DWLP_MSGRESULT,ret); return TRUE;
      }
      HWND hdr=ListView_GetHeader(g_hList);
      if(nh->hwndFrom==hdr&&nh->code==NM_CUSTOMDRAW){
        NMCUSTOMDRAW* n=(NMCUSTOMDRAW*)l; LRESULT ret=CDRF_DODEFAULT;
        if(n->dwDrawStage==CDDS_PREPAINT) ret=CDRF_NOTIFYITEMDRAW;
        else if(n->dwDrawStage==CDDS_ITEMPREPAINT){
          HBRUSH b=CreateSolidBrush(RGB(49,46,129));
          FillRect(n->hdc,&n->rc,b); DeleteObject(b);
          HDITEMW hi{}; hi.mask=HDI_TEXT; wchar_t buf[128];
          hi.pszText=buf; hi.cchTextMax=128;
          Header_GetItem(hdr,(int)n->dwItemSpec,&hi);
          SetBkMode(n->hdc,TRANSPARENT); SetTextColor(n->hdc,RGB(255,255,255));
          HGDIOBJ of=SelectObject(n->hdc,g_fontB);
          RECT tr=n->rc; tr.left+=S(6); tr.right-=S(6);
          DrawTextW(n->hdc,buf,-1,&tr,DT_CENTER|DT_VCENTER|DT_SINGLELINE);
          SelectObject(n->hdc,of);
          ret=CDRF_SKIPDEFAULT;
        }
        SetWindowLongPtrW(h,DWLP_MSGRESULT,ret); return TRUE;
      }
      break;
    }
    case WM_COMMAND:{
      switch(LOWORD(w)){
        case 101: DoAdd(h); return 0;
        case 102: DoMore(h); return 0;
        case 103: DoView(h); return 0;
        case 104: PrintCurrent(h); return 0;
        case 105: DoDelete(h); return 0;
        case 106: DoExcel(h); return 0;
        case 107: MessageBoxW(h,DiagnoseAds().c_str(),L"Ad Diagnostics",MB_ICONINFORMATION); return 0;
      }
      break;
    }
    case WM_TIMER:{
      if(w==2){ AdTick(h); return 0; }
      g_today=TodayStr();
      if(g_dirty) SaveXlsx();
      InvalidateRect(h,nullptr,FALSE);
      return 0;
    }
    case WM_CLOSE:{
      if(g_dirty) SaveXlsx();
      if(g_saveFailed){
        if(MessageBoxW(h,L"Data could not be saved to DailyCashEntry.xlsx (is it open in Excel?).\n"
          L"A backup was written to DailyCashEntry_recovery.xlsx.\n\nExit anyway?",
          L"Daily Cash Entry",MB_YESNO|MB_ICONWARNING)!=IDYES) return 0;
      }
      DestroyWindow(h); return 0;
    }
    case WM_DESTROY:
      KillTimer(h,1); KillTimer(h,2); SafeShutdownAd(); g_hMain=nullptr; PostQuitMessage(0); return 0;
  }
  return DefWindowProcW(h,m,w,l);
}


// ------------------------------ built-in self test --------------------------
static int SelfTest(){
  int fails=0;
  auto ck=[&](bool c,const char* m){ if(!c){ fails++; OutputDebugStringA(m); } };
  double v=0;
  ck(ParseMoney(L"refund 200",v)&&v==200.0,"money:words");
  ck(ParseMoney(L"1,500.50",v)&&fabs(v-1500.50)<1e-9,"money:commas");
  ck(ParseMoney(L"rs.250",v)&&v==250.0,"money:abbrev");
  ck(ParseMoney(L"200/-",v)&&v==200.0,"money:slash");
  ck(ParseMoney(L"refund -200",v)&&v==-200.0,"money:negative");
  ck(!ParseMoney(L"refund",v),"money:nodigits");
  std::wstring d;
  ck(NormDate(L"4/12/2026",d)&&d==L"04/12/2026","date:normalize");
  ck(!NormDate(L"99/99/2026",d),"date:invalid");
  ck(DateKey(L"04/12/2026")==20261204,"date:key");
  ck(FmtMoney(313748.0)==L"313,748","format:thousands");
  ck(FmtMoney(-1670.0)==L"-1,670","format:negative");
  std::vector<std::pair<std::string,std::string>> parts;
  parts.push_back(std::make_pair(std::string("a.txt"),std::string("hello")));
  try{
    auto buf=BuildZip(parts);
    auto back=ReadZip(buf);
    ck(back.count("a.txt")&&std::string(back["a.txt"].begin(),back["a.txt"].end())=="hello","zip:roundtrip");
  }catch(...){ ck(false,"zip:exception"); }
  wchar_t tp[MAX_PATH]; GetTempPathW(MAX_PATH,tp);
  std::wstring savedPath=g_filePath;
  auto savedEntries=g_entries;
  g_filePath=std::wstring(tp)+L"dce_selftest.xlsx";
  g_entries.clear();
  Entry e{}; e.session=L"04/12/2026"; e.date=L"04/12/2026"; e.name=L"TEST NAME";
  e.amount=13868; e.exp=0; e.swipe=12198; e.cash=1670;
  g_entries.push_back(e);
  ck(SaveXlsx(),"xlsx:save");
  g_entries.clear();
  try{ LoadXlsx(); }catch(...){ ck(false,"xlsx:load"); }
  ck(g_entries.size()==1,"xlsx:count");
  if(g_entries.size()==1){
    ck(g_entries[0].name==L"TEST NAME","xlsx:name");
    ck(g_entries[0].amount==13868.0&&g_entries[0].cash==1670.0,"xlsx:values");
    ck(g_entries[0].session==L"04/12/2026","xlsx:session");
  }
  DeleteFileW(g_filePath.c_str());
  g_filePath=savedPath; g_entries=savedEntries;
  return fails?1:0;
}

// ------------------------------ entry point --------------------------------
int WINAPI wWinMain(HINSTANCE hInst,HINSTANCE,PWSTR cmd,int nShow){
  g_hInst=hInst;
  if(cmd&&wcsstr(cmd,L"/selftest")) return SelfTest();
  HANDLE mtx=CreateMutexW(nullptr,TRUE,L"Local\\DailyCashEntrySingleInstance");
  if(mtx&&GetLastError()==ERROR_ALREADY_EXISTS){
    HWND prev=FindWindowW(L"DCEMainWnd",nullptr);
    if(prev){ ShowWindow(prev,SW_RESTORE); SetForegroundWindow(prev); }
    return 0;
  }
  OleInitialize(nullptr);
  SetBrowserFeatures();
  INITCOMMONCONTROLSEX icc{sizeof(icc),ICC_LISTVIEW_CLASSES|ICC_STANDARD_CLASSES};
  InitCommonControlsEx(&icc);
  HDC scr=GetDC(nullptr); g_dpi=GetDeviceCaps(scr,LOGPIXELSX); ReleaseDC(nullptr,scr);
  g_font=MakeFont(10,false); g_fontB=MakeFont(10,true); g_fontBig=MakeFont(17,true);
  g_fontTitle=MakeFont(20,true); g_fontSmall=MakeFont(9,false);
  g_brWhite=CreateSolidBrush(RGB(255,255,255));
  g_brCash=CreateSolidBrush(RGB(236,253,245));
  g_brDlg=CreateSolidBrush(C_BG1);
  g_hIcon=LoadIconW(hInst,MAKEINTRESOURCEW(1));
  g_today=TodayStr(); g_view=g_today;
  wchar_t exe[MAX_PATH]; GetModuleFileNameW(nullptr,exe,MAX_PATH);
  std::wstring dir=exe; dir.resize(dir.find_last_of(L'\\'));
  std::wstring test=dir+L"\\.dcetest";
  HANDLE ht=CreateFileW(test.c_str(),GENERIC_WRITE,0,nullptr,CREATE_ALWAYS,
    FILE_ATTRIBUTE_TEMPORARY|FILE_FLAG_DELETE_ON_CLOSE,nullptr);
  if(ht==INVALID_HANDLE_VALUE){
    wchar_t ad[MAX_PATH];
    if(SHGetFolderPathW(nullptr,CSIDL_APPDATA,nullptr,0,ad)==S_OK){
      std::wstring d2=std::wstring(ad)+L"\\DailyCashEntry";
      CreateDirectoryW(d2.c_str(),nullptr);
      dir=d2;
    }
  } else CloseHandle(ht);
  g_filePath=dir+L"\\DailyCashEntry.xlsx";
  bool existed=GetFileAttributesW(g_filePath.c_str())!=INVALID_FILE_ATTRIBUTES;
  if(existed){
    try{ LoadXlsx(); }
    catch(...){
      MoveFileExW(g_filePath.c_str(),(g_filePath+L".corrupt.bak").c_str(),MOVEFILE_REPLACE_EXISTING);
      g_entries.clear();
      MessageBoxW(nullptr,L"The Excel file could not be read and was backed up as .corrupt.bak.\nStarting with a fresh file.",
        L"Daily Cash Entry",MB_ICONWARNING);
    }
  }
  if(!existed) SaveXlsx();
  WNDCLASSW wc{};
  wc.lpfnWndProc=MainProc; wc.hInstance=hInst; wc.hCursor=LoadCursorW(nullptr,IDC_ARROW);
  wc.hIcon=g_hIcon; wc.lpszClassName=L"DCEMainWnd";
  RegisterClassW(&wc);
  WNDCLASSW we{};
  we.lpfnWndProc=EntryProc; we.hInstance=hInst; we.hCursor=LoadCursorW(nullptr,IDC_ARROW);
  we.hIcon=g_hIcon; we.hbrBackground=g_brDlg; we.lpszClassName=L"DCEEntryDlg";
  RegisterClassW(&we);
  WNDCLASSW wv{};
  wv.lpfnWndProc=ViewProc; wv.hInstance=hInst; wv.hCursor=LoadCursorW(nullptr,IDC_ARROW);
  wv.hIcon=g_hIcon; wv.hbrBackground=g_brDlg; wv.lpszClassName=L"DCEViewDlg";
  RegisterClassW(&wv);
  WNDCLASSW wl{};
  wl.lpfnWndProc=ListProc; wl.hInstance=hInst; wl.hCursor=LoadCursorW(nullptr,IDC_ARROW);
  wl.lpszClassName=L"DCEList";
  RegisterClassW(&wl);
  RECT wa; SystemParametersInfoW(SPI_GETWORKAREA,0,&wa,0);
  int W=S(1150),Hh=S(860);
  int maxH=(wa.bottom-wa.top)-S(30); if(Hh>maxH) Hh=maxH;
  int x=wa.left+((wa.right-wa.left)-W)/2,y=wa.top+((wa.bottom-wa.top)-Hh)/2;
  g_hMain=CreateWindowExW(0,L"DCEMainWnd",L"Daily Cash Entry",
    WS_OVERLAPPEDWINDOW|WS_CLIPCHILDREN,x,y,W,Hh,nullptr,nullptr,hInst,nullptr);
  if(!g_hMain) return 1;
  ACCEL acc[]={
    {FCONTROL|FVIRTKEY,'N',101},{FCONTROL|FVIRTKEY,'P',104},
    {FVIRTKEY,VK_DELETE,105},{FVIRTKEY,VK_F5,103},{FVIRTKEY,VK_F9,107}
  };
  g_hAccel=CreateAcceleratorTableW(acc,5);
  ShowWindow(g_hMain,nShow); UpdateWindow(g_hMain);
  MSG msg;
  while(GetMessageW(&msg,nullptr,0,0)>0){
    if(!TranslateAcceleratorW(g_hMain,g_hAccel,&msg)){
      TranslateMessage(&msg); DispatchMessageW(&msg);
    }
  }
  if(g_dirty) SaveXlsx();
  OleUninitialize();
  return (int)msg.wParam;
}
