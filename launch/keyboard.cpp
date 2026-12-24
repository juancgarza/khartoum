// Analytic keycap field for the launch film. Units are key pitches.
// Render a concave, tapered cap per switch. The focus pass uses view depth.
#include <cmath>
#include <algorithm>
#include <cstdint>
using namespace std;
using byte_t=unsigned char;
struct V {
 float x,y,z;
 V operator+(V b)const{return {x+b.x,y+b.y,z+b.z};}
 V operator-(V b)const{return {x-b.x,y-b.y,z-b.z};}
 V operator*(float k)const{return {x*k,y*k,z*k};}
 float dot(V b)const{return x*b.x+y*b.y+z*b.z;}
 V unit()const{return *this*(1/sqrtf(dot(*this)));}
};
float sq(float a){return a*a;}
float sat(float a){return min(1.f,max(0.f,a));}
float mix(float a,float b,float t){return a+(b-a)*t;}
float gauss(float t){return expf(-t*t);}
float corner(float u,float v){return min(max(u,v),0.f)+sqrtf(sq(max(u,0.f))+sq(max(v,0.f)));}
float grain(uint32_t n){
 n^=n>>16;n*=0x7feb352dU;n^=n>>15;n*=0x846ca68bU;n^=n>>16;
 return (n&65535)*0.000015259f-.5f;
}
struct Key{float x,y,z,extra;int label;bool red;};
struct Set{
 int shot; float a,b,c;
 Key at(V p)const{
  int x=(int)nearbyintf(p.x),y=(int)nearbyintf(p.y);
  if(!y){
   if(shot==0&&x==0)return {0,0,.09f-.122f*b,0,0,true};
   if(shot==1&&abs(x)<=1)return {0,0,.075f-.130f*b,1,1,true};
   if(shot==8&&abs(x)<=1)return {float(x),0,.066f-.141f*(x==-1?a:(x==0?b:c)),0,x+3,true};
  }
  return {float(x),float(y),0,0,5+((x+y*7+4096)%22),false};
 }
};
inline float field(V p,Key k){
 float x=fabsf(p.x-k.x),y=fabsf(p.y-k.y),z=p.z-k.z;
 float slope=0.114f*z;
 float side=corner(x-.322f-k.extra+slope,y-.322f+slope)-.071f;
 float bowl=.119f*sq(x/(1+2*k.extra))+.047f*y*y;
 return corner(side,z+.091f-bowl)-.046f;
}
float legend(const byte_t* bank,int label,float x,float y){
 float u=(x+0.5f)*512-0.5f,v=(.5f-y)*512-0.5f;
 if(u<0||v<0||u>=511||v>=511)return 0;
 int i=(int)u,j=(int)v;
 auto p=bank+(label*512+j)*512+i;
 return mix(mix(p[0],p[1],u-i),mix(p[512],p[513],u-i),v-j)/255;
}
extern "C" void keys(byte_t* out,int w,int h,const byte_t* bank,int shot,const float* args){
 float u=args[0],t=args[1],snap=args[2],whip=args[3],end=args[4];
 Set scene{shot,args[6],args[7],args[8]};
 bool portrait=h>w;
 float cx,cy,span,pitch,roll,yaw,focal=5.7f;
 if(shot==0){
   cx=mix(-.20,.11,t);cy=.04-.10*u;span=1.26f+.86f*t+.14f*u;
   pitch=.88f-.32f*u;roll=-.25f+.12f*u;yaw=.31f-.48f*u;
   if(portrait)span*=.67f;
 }else if(shot==1){
   cx=-.32f+.42f*t;cy=-.085f;span=3.75f+.75f*u;
   pitch=.61f+.15f*u;roll=.13f-.08f*u;yaw=-.24f+.28f*u;
   if(portrait){span*=.82f;roll=.30f-.23f*u;cy=-.20f;}
 }else{
   cx=-.46f+.66f*t;cy=-.08f;span=4.45f-.74f*u;
   pitch=.72f-.24f*u;roll=-.15f+.07f*u;yaw=.17f-.24f*u;
   if(portrait){span*=.89f;cy=-.19f;}
 }
 float ca=cosf(yaw),sa=sinf(yaw),cp=cosf(pitch),sp=sinf(pitch);
 V right={ca,-sa,0},up={sa*cp,ca*cp,sp},dir={sa*sp,ca*sp,-cp};
 V dx=right*cosf(roll)+up*sinf(roll),dy=up*cosf(roll)-right*sinf(roll);
 V origin=V{cx,cy,0}-dir*focal;
 float focus=.04f+(shot==0?.13f*(1-snap):.0f)*-1;
 #pragma omp parallel for schedule(static)
 for(int iy=0;iy<h;iy++)for(int ix=0;ix<w;ix++){
  float sx=(ix+.5f)/w-.5f,sy=(h*.5f-iy-.5f)/w;
  V ray=dir+(dx*sx+dy*sy)*(span/focal);
  float d=(.074f-origin.z)/ray.z;
  V p=origin+ray*d;
  Key k;
  int step=0;
  for(;step<26&&p.z>-.50f;step++){
   k=scene.at(p);float ds=field(p,k);if(ds<.00017f)break;
   d+=ds*.91f;p=origin+ray*d;
  }
  V col={3,3,5};
  if(p.z>-.50f&&step<26){
   float x=p.x-k.x,y=p.y-k.y,z=p.z-k.z;
   const V a={.00032f,0,0},b={0,.00032f,0},c={0,0,.00032f};
   V n=V{field(p+a,k)-field(p-a,k),field(p+b,k)-field(p-b,k),field(p+c,k)-field(p-c,k)}.unit();
   V v=ray.unit()*-1.f;
   float fres=1-sat(n.dot(v)),slope=sat(n.z);
   V r=n*(2*n.dot(v))-v;
   float ao=.13f+.87f*sat(1+(z+.05f)*3.15f);
   float light=sat(n.dot({-.38f,.47f,.78f}));
   float lamp=gauss((p.x+(.18f*p.y)+1.45f-2.73f*u)*1.55f);
   float rim=gauss(9*(r.z-.15f))*sat(r.y*1.4f)*(.22f+.9f*lamp);
   float edge=gauss((r.x+.62f)*12)*sat(r.z*1.4f);
   float strip=gauss((r.z-.78f+.16f*r.x)*18)*lamp*sat(r.y*2);
   float hot=gauss(14*(r.x-.78f))*sat(r.z*3.f);
   float bounce=gauss(max(0.f,fabsf(p.x)-(shot==0?0.f:1.f))*1.65f)*gauss(p.y*1.3f)*sat(1-slope*.91f);
   float grain1=grain((int)floorf(p.x*670)*13337u+(int)floorf(p.y*670)*991u+(int)floorf(p.z*870));
   float spec=38*sq(fres)+180*rim+54*edge+33*strip+65*hot;
   if(k.red){
    col=V{227,18,44}*(.40f+.68f*light+.135f*lamp)+V{18,16,17}*(slope*(.2f+lamp));
    col=col+V{1,.47f,.37f}*(spec*.93f+28*sq(fres));
   }else{
    col=V{30,29,32}*(.36f+light*.52f+.34f*lamp)+V{1,.14f,.21f}*(bounce*100+21*sq(fres))+V{1,.93f,.84f}*(spec*.67f);
   }
   float ink=slope>.62f?legend(bank,k.label,x/(1+2*k.extra),y):0;
   if(ink>0){
     V paint=k.red?V{255,249,229}:V{148,141,132}*(.55f+.4f*lamp);
     col=col*(1-ink)+paint*ink;
   }
   col=col*(ao*(.99f+.13f*grain1))+V{1,1,1}*(grain1*(4+spec*.09f));
  }
  byte_t* dst=out+4*(iy*w+ix);
  dst[0]=clamp(col.z,0.f,255.f);dst[1]=clamp(col.y,0.f,255.f);dst[2]=clamp(col.x,0.f,255.f);
  dst[3]=255*sat((abs(d-focal-focus)-.055f)*(shot==0?1.58f:.86f));
 }
}
// Depth-of-field blend from three spatial-frequency bands.
extern "C" void focusmix(byte_t* rgba,byte_t* out,byte_t* mid,byte_t* far,int count){
 for(int i=0;i<count;i++){
  float t=rgba[4*i+3]/255.f;
  for(int c=0;c<3;c++){
   int n=i*3+c;
   out[n]=mix(mix(rgba[i*4+c],mid[n],sat(t*3.4f)),far[n],sat((t-.245f)*1.4f));
  }
 }
}
