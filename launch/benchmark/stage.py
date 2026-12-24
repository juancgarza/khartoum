"""Khartoum's miniature clockwork board. Run inside Blender with stage.sh."""
from pathlib import Path
from math import sin, cos, pi, radians
from mathutils import Vector
import os
import bpy

ROOT = Path(__file__).resolve().parent
CACHE = ROOT.parent / '.cache' / 'benchmark'
RIG = [list(map(float,l.split())) for l in (CACHE/'clock').read_text().splitlines()]
TAKE = os.getenv('TAKE','knight')
WIDTH = int(os.getenv('W', '1920'))
PORTRAIT = os.getenv('VERTICAL')=='1'
SAMPLES = int(os.getenv('SAMPLES', '8'))
PATH = CACHE / (os.getenv('FRAMES','render'))
PATH.mkdir(parents=True,exist_ok=True)
bpy.ops.wm.read_factory_settings(use_empty=True)
bpy.context.preferences.edit.use_global_undo=False
scene=bpy.context.scene
scene.render.engine='CYCLES'
scene.cycles.device='CPU'
scene.cycles.samples=SAMPLES
scene.cycles.max_bounces=3
scene.cycles.diffuse_bounces=1
scene.cycles.glossy_bounces=3
scene.cycles.transparent_max_bounces=4
scene.cycles.use_denoising=os.getenv('DENOISE','1')=='1'
scene.cycles.use_adaptive_sampling=True
scene.cycles.adaptive_threshold=.065
scene.cycles.adaptive_min_samples=4
scene.cycles.seed=1942
scene.render.use_persistent_data=True
scene.render.resolution_percentage=100
scene.render.resolution_x=WIDTH
scene.render.resolution_y=WIDTH*16//9 if PORTRAIT else WIDTH*9//16
scene.render.image_settings.file_format='PNG'
scene.render.image_settings.color_mode='RGB'
scene.render.image_settings.color_depth='8'
scene.render.image_settings.compression=16
scene.render.film_transparent=False
scene.render.fps=30
scene.view_settings.view_transform='AgX'
scene.view_settings.look='AgX - Medium High Contrast'
scene.view_settings.exposure=0
scene.world=bpy.data.worlds.new('Black cyclorama')
scene.world.color=(.008,.005,.007)
TAU=2*pi

def material(name,color,metal=.75,rough=.24,coat=.15,light=0,texture=False):
    m=bpy.data.materials.new(name)
    m.use_nodes=True
    tree=m.node_tree
    p=tree.nodes.get('Principled BSDF')
    p.inputs['Base Color'].default_value=(*color,1)
    p.inputs['Metallic'].default_value=metal
    p.inputs['Roughness'].default_value=rough
    p.inputs['Coat Weight'].default_value=coat
    p.inputs['Coat Roughness'].default_value=.145
    if light:
        p.inputs['Emission Color'].default_value=(*color,1)
        p.inputs['Emission Strength'].default_value=light
    if texture:
        noise=tree.nodes.new('ShaderNodeTexNoise')
        noise.inputs['Scale'].default_value=160
        noise.inputs['Detail'].default_value=3
        noise.inputs['Roughness'].default_value=.48
        uv=tree.nodes.new('ShaderNodeTexCoord')
        tree.links.new(uv.outputs['Object'],noise.inputs['Vector'])
        bump=tree.nodes.new('ShaderNodeBump')
        bump.inputs['Strength'].default_value=.11
        bump.inputs['Distance'].default_value=.0018
        tree.links.new(noise.outputs['Fac'],bump.inputs['Height'])
        tree.links.new(bump.outputs['Normal'],p.inputs['Normal'])
    return m

black=material('Black steel',(.019,.018,.022),.84,.23,.15,texture=True)
void=material('Cavities',(.006,.004,.005),.15,.47,0)
graphite=material('Powder coat',(.048,.045,.05),.57,.35,.12,texture=True)
silver=material('Palladium',(.64,.62,.59),.96,.19,.26,texture=True)
gunmetal=material('Gunmetal',(.24,.22,.23),.95,.245,.17,texture=True)
gold=material('Brushed champagne',(.72,.43,.19),.94,.25,.16,texture=True)
copper=material('Copper',(.62,.183,.061),.88,.26,.2)
red=material('Oxblood lacquer',(.40,.005,.009),.58,.185,.72)
wine=material('Burgundy',(.146,.004,.008),.68,.22,.5)
ruby=material('Enamel',(.69,.011,.014),.53,.18,.65)
neon=material('Signal red',(1,.016,.003),.34,.21,.25,3.2)
hot=material('Filament',(1,.105,.026),.16,.13,.32,6)
ink=material('Engraving',(.74,.61,.52),.45,.27,.2,.32)
dim=material('Low light',(.81,.018,.005),.32,.22,.2,.68)
glass=material('Obsidian',(.009,.006,.009),.27,.12,.8)

def make(name,data=None,loc=(0,0,0),mat=None,parent=None):
    o=bpy.data.objects.new(name,data)
    scene.collection.objects.link(o)
    o.location=loc
    if parent: o.parent=parent
    if mat: o.data.materials.append(mat)
    return o

def mesh(name,verts,faces,loc,mat,parent=None,smooth=False,bev=0,sub=0):
    geo=bpy.data.meshes.new(name)
    geo.from_pydata(verts,[],faces)
    geo.update()
    obj=make(name,geo,loc,mat,parent)
    if smooth:
        for f in geo.polygons: f.use_smooth=True
    if bev:
        if hasattr(geo,"use_auto_smooth"): geo.use_auto_smooth=True
        mod=obj.modifiers.new('Rolled edges','BEVEL')
        mod.width=bev;mod.segments=3;mod.harden_normals=True
        normals=obj.modifiers.new('Polish','WEIGHTED_NORMAL')
        normals.keep_sharp=True
    if sub:
        mod=obj.modifiers.new('Continuous surface','SUBSURF')
        mod.levels=mod.render_levels=sub
    return obj

def box(loc,dims,mat,bev=.02,parent=None):
    x,y,z=[v/2 for v in dims]
    verts=[(i*x,j*y,k*z) for k in (-1,1) for j in (-1,1) for i in (-1,1)]
    faces=[(0,2,3,1),(4,5,7,6),(1,3,7,5),(0,4,6,2),(2,6,7,3),(0,1,5,4)]
    return mesh('Block',verts,faces,loc,mat,parent,bev=bev)

def rings(name,rows,loc,mat,parent=None,smooth=True,cap=True,bev=0,sub=0):
    n=len(rows[0]);m=len(rows)
    faces=[]
    for j in range(m-1):
        for i in range(n):
            a=j*n+i;b=j*n+((i+1)%n)
            faces.append((a,b,b+n,a+n))
    if cap:
        faces.extend([tuple(reversed(range(n))),tuple(range((m-1)*n,m*n))])
    return mesh(name,[v for row in rows for v in row],faces,loc,mat,parent,smooth,bev,sub)

def turn(loc,profile,mat,parent=None,n=96,bev=0,smooth=True):
    return rings('Turned', [[(r*cos(TAU*i/n),r*sin(TAU*i/n),h) for i in range(n)] for r,h in profile],loc,mat,parent,smooth,bev=bev)

def cyl(loc,r,h,mat,parent=None,bev=.008,n=80):
    return turn(loc,[(r,-h/2),(r,h/2)],mat,parent,n,bev,False)

def torus(loc,r,minor,mat,parent=None,n=96,s=12):
    profile=[(r+minor*cos(TAU*i/s),minor*sin(TAU*i/s)) for i in range(s+1)]
    return rings('Ring',[[(d*cos(TAU*j/n),d*sin(TAU*j/n),z) for j in range(n)] for d,z in profile],loc,mat,parent,cap=False)

def sphere(loc,dims,mat,parent=None,rot=0):
    obj=rings('Inset', [[(dims[0]*cos(v)*cos(TAU*i/36),dims[1]*cos(v)*sin(TAU*i/36),dims[2]*sin(v)) for i in range(36)] for v in [pi*(i/18-.5) for i in range(19)]],loc,mat,parent)
    obj.rotation_euler[1]=rot
    return obj

def cord(points,r,mat,parent=None,radii=None):
    geo=bpy.data.curves.new('Line','CURVE')
    geo.dimensions='3D'
    geo.bevel_depth=r;geo.bevel_resolution=3;geo.resolution_u=9
    spline=geo.splines.new('BEZIER');spline.bezier_points.add(len(points)-1)
    for i,(point,co) in enumerate(zip(spline.bezier_points,points)):
        point.co=co;point.handle_left_type=point.handle_right_type='AUTO'
        if radii:point.radius=radii[i]
    return make('Fillet',geo,mat=mat,parent=parent)

def letter(text,loc,size,mat,parent=None,rot=0):
    geo=bpy.data.curves.new('Engraved','FONT')
    geo.body=text;geo.size=size;geo.align_x='CENTER';geo.align_y='CENTER'
    geo.extrude=.0016;geo.bevel_depth=.0005;geo.bevel_resolution=1
    geo.space_character=1.07
    obj=make('Letter',geo,loc,mat,parent);obj.rotation_euler.z=rot
    return obj

def light(name,loc,target,rgb,power,w,h):
    data=bpy.data.lights.new(name,'AREA')
    data.shape='RECTANGLE';data.energy=power;data.color=rgb
    data.size=w;data.size_y=h
    ob=make(name,data,loc)
    ob.rotation_euler=(Vector(target)-Vector(loc)).to_track_quat('-Z','Y').to_euler()
    return ob

def screw(loc,r=.075,parent=None):
    hub=make('Screw',loc=loc,parent=parent)
    cyl((0,0,.002),r*1.2,.025,void,hub,.003,30)
    cyl((0,0,.022),r,.038,gunmetal,hub,.005,32)
    cyl((0,0,.044),r*.55,.008,void,hub,.002,6)
    return hub

camera=bpy.data.cameras.new('Macro')
cam=make('Camera',camera)
scene.camera=cam
camera.sensor_width=36
camera.dof.use_dof=True
camera.dof.aperture_blades=8

def lens(loc,aim,focus,mm,aperture,roll=0):
    if PORTRAIT:
        # Compose the shot in camera. The dial's axle, the knight's eye and
        # the engraving on the switch have different centers of interest.
        if TAKE=='dial':
            aim=(.235+.18*RIG[f][5],.10,.34)
            mm*=.963
        elif f<120:
            aim=(aim[0]-.085,aim[1],aim[2]-.21)
            mm*=.64
        else:
            mm*=1.47
            aim=(aim[0]-.02,aim[1],aim[2]+.04)
    cam.location=loc
    cam.rotation_euler=(Vector(aim)-Vector(loc)).to_track_quat('-Z','Y').to_euler()
    cam.rotation_euler.rotate_axis('Z',roll)
    camera.lens=mm
    camera.dof.aperture_fstop=aperture*.245
    camera.dof.focus_distance=(Vector(loc)-Vector(focus)).length

def wheel(loc,teeth,r,material,parent=None):
    gear=make('Wheel',loc=loc,parent=parent)
    pitch=TAU/teeth
    points=[]
    for j in range(teeth):
        for u,v in [(-.48,-.075),(-.33,-.075),(-.21,.061),(.2,.061),(.32,-.075)]:
            a=(j+u)*pitch
            points.append(((r+v)*cos(a),(r+v)*sin(a)))
    rings('Teeth',[[(x,y,z) for x,y in points] for z in (-.070,.070)],(0,0,0),material,gear,False,bev=.012)
    cyl((0,0,.066),r-.115,.04,black,gear)
    torus((0,0,.088),r-.115,.012,silver,gear)
    cyl((0,0,.09),r-.16,.038,graphite,gear)
    for j in range(8):
        a=j*TAU/8
        cut=cyl(((r-.31)*cos(a),(r-.31)*sin(a),.11),min(.115,r*.12),.024,void,gear,.005,30)
        torus(tuple(cut.location+Vector((0,0,.013))),min(.115,r*.12),.009,copper,gear,n=32)
    cyl((0,0,.133),.26,.085,material,gear)
    cyl((0,0,.195),.193,.062,black,gear)
    torus((0,0,.225),.168,.012,neon,gear)
    screw((0,0,.23),.102,gear)
    return gear

def dial():
    global big,small,third,needle,plate,flare
    box((0,0,-.3),(19,16,.28),black,.05)
    for y in [-1.7,1.65]:
        for j in range(-10,11):
            box((j*.37,y,-.12),(.14,.64,.12),graphite,.02).rotation_euler[2]=.38
    big=wheel((.42,.10,.025),32,1.28,gold)
    small=wheel((-1.53,-.56,.025),19,.76,silver)
    third=wheel((1.94,1.32,.025),17,.68,copper)
    wheel((-.82,2.0,-.02),24,.96,gunmetal)
    for j in range(2):
        cyl((-1.52,.77,.018+j*.08),.44-j*.09,.15,gunmetal if j==0 else black)
    torus((-1.52,.77,.15),.25,.02,dim)
    screw((-1.52,.77,.15),.16)
    plate=make('Dial',loc=(.42,.10,.285))
    cyl((0,0,0),.965,.067,black,plate,.024)
    cyl((0,0,.038),.909,.026,graphite,plate,.01)
    torus((0,0,.053),.929,.018,gold,plate)
    torus((0,0,.054),.904,.008,neon,plate)
    torus((0,0,.058),.650,.005,gunmetal,plate)
    cyl((0,0,.051),.609,.023,black,plate)
    for j in range(81):
        a=radians(225-j*3.375)
        major=j%10==0
        r=.814 if major else .842
        mat=neon if j>=60 else ink if j%2==0 else silver
        tick=box((cos(a)*r,sin(a)*r,.056),(.12 if major else .055,.017 if major else .009,.01),mat,.002,plate)
        tick.rotation_euler.z=a
        if major:
            letter(str(j//10),(.694*cos(a),.694*sin(a),.066),.128,mat,plate,a-pi/2)
    letter('K H A R T O U M',(0,.366,.067),.072,ink,plate)
    letter('MS  /  10',(0,-.351,.067),.076,dim,plate)
    for j in range(4):
        a=TAU*j/4+pi/4
        screw((.485*cos(a),.485*sin(a),.063),.034,plate)
    needle=make('Hand',loc=(0,0,.11),parent=plate)
    rings('Indicator',[[(x,y,z) for x,y in [(-.235,-.036),(.77,-.011),(.83,.0),(.77,.011),(-.235,.036)]] for z in (0,.021)],(0,0,0),neon,needle,False,bev=.005)
    cyl((0,0,.02),.127,.085,gold,needle)
    cyl((0,0,.069),.085,.033,glass,needle)
    torus((0,0,.082),.058,.009,hot,needle)
    light('Rim',(-2.2,2.8,2.5),(0,0,0),(1,.7,.51),165,3,.55)
    light('Wash',(3,1,1.75),(0,0,0),(1,.012,.006),210,1,3)
    light('Side',(-2.7,-3,.95),(-.5,0,0),(.72,.8,1),60,.3,4)
    flare=light('Moving strip',(0,3,3.8),(0,0,0),(1,.18,.095),28,.23,2.75)

def dial_frame(row):
    f,shot,i,n,t,p,enter,leave,step,press,flash,*_=row
    big.rotation_euler.z=-.10-step*TAU/32
    small.rotation_euler.z=.02+step*TAU/19
    third.rotation_euler.z=.09+step*TAU/17
    needle.rotation_euler.z=radians(218-42*step-25*t)
    flare.location.x=-2+4*p
    flare.data.energy=40+25*sin(t*pi)+65*leave
    lens((-1.83+1.58*p,-3.27+.31*p,3.59-.85*p),(-.12+.47*p,.23-.01*p,.26),
         (-1.16+1.64*p,-.26+.39*p,.25+.19*p),52+4*p,1.8,-.18+.21*p)

def loft(name,rows,mat,parent,plane=0,sub=2):
    # A swept elliptical section, with widths, center line and tilt set per ring.
    sections=[]
    for r in rows:
        x,z,side,depth=r[:4]
        y=r[4] if len(r)>4 else 0.
        angle=r[5] if len(r)>5 else plane
        ring=[]
        for i in range(40):
            u=TAU*i/40
            ring.append((x+side*cos(u)*cos(angle),y+depth*sin(u),z+side*cos(u)*sin(angle)))
        sections.append(ring)
    return rings(name,sections,(0,0,0),mat,parent,sub=sub)

def knight(parent):
    # A chess sculpt with a lathed, triple-ring plinth. Body and crest are
    # separate enamel and metal castings. The face looks along negative X.
    for profile,mat in [
        ([(.74,0),(.82,.018),(.86,.065),(.86,.139),(.84,.167),(.765,.2)],black),
        ([(.86,.075),(.87,.087),(.87,.123),(.86,.13)],gold),
        ([(.77,.155),(.8,.18),(.79,.26),(.735,.31),(.70,.325)],red),
        ([(.715,.30),(.723,.318),(.722,.357),(.667,.376)],gold),
        ([(.686,.34),(.68,.39),(.545,.48),(.456,.565),(.463,.625),(.558,.68)],black),
        ([(.524,.637),(.626,.682),(.649,.732),(.627,.764),(.48,.789)],gold),
        ([(.55,.745),(.645,.77),(.697,.819),(.686,.867),(.631,.902),(.53,.92)],red)
    ]:
        turn((0,0,0),profile,mat,parent,128,.009)
    for radius,z,width,m in [(.841,.16,.009,dim),(.717,.326,.008,neon),(.63,.692,.006,ink),(.68,.815,.007,hot),(.668,.881,.012,gold)]:
        torus((0,0,z),radius,width,m,parent)
    loft('Neck',[
        (0,.816,.592,.534),(0,.88,.613,.562),(.01,.997,.608,.548),
        (.13,1.18,.537,.501),(.252,1.41,.443,.45),(.31,1.68,.412,.393),
        (.293,1.91,.41,.367),(.218,2.19,.452,.368),(.078,2.413,.455,.372),
        (-.042,2.62,.418,.363),(-.081,2.77,.34,.314),(-.120,2.895,.232,.229),
        (-.14,2.955,.083,.087)],red,parent)
    loft('Crest',[
        (.42,.91,.089,.22),(.553,.954,.134,.313),(.734,1.192,.168,.325),
        (.849,1.54,.193,.301),(.841,1.87,.218,.244),(.717,2.25,.233,.213),
        (.547,2.52,.247,.197),(.336,2.796,.203,.168),(.096,2.951,.14,.145),
        (-.107,3.03,.052,.120),(-.16,3.025,.02,.031)],wine,parent)
    # Fluted mane follows the outside arc of the neck.
    for sign in (-1,1):
        for j in range(14):
            a=(j+.2)/13.6
            z=1.086+1.86*a
            x=.69+.288*sin(1.32*pi*a)-.459*a*a
            width=sign*(.249-.115*a)
            cord([(x+.07,width*.35,z-.138),(x,width,z-.023),(x-.13,width*1.14,z+.053),(x-.275,width*1.32,z+.04)],
                 .058 if j%3 else .063,black if j%3 else gold,parent,[.2,.9,.72,.07])
    # Section orientation follows the nose to the poll.
    tilt=-.99
    loft('Face',[
        (-1.336,2.048,.028,.045),(-1.32,2.084,.107,.12),(-1.22,2.129,.208,.201),
        (-1.115,2.16,.23,.243),(-1.04,2.216,.22,.25),(-.925,2.304,.199,.21),
        (-.732,2.448,.229,.216),(-.557,2.575,.278,.279),(-.44,2.663,.342,.345),
        (-.294,2.692,.407,.387),(-.142,2.696,.418,.392),(.05,2.665,.351,.34),
        (.179,2.61,.185,.219),(.21,2.58,.04,.07)
    ],red,parent,tilt)
    loft('Under jaw',[
        (-1.264,1.976,.029,.05),(-1.167,1.98,.081,.128),(-1.003,2.029,.082,.174),
        (-.853,2.12,.063,.179),(-.698,2.222,.082,.166),(-.489,2.313,.181,.243),
        (-.278,2.354,.247,.316),(-.099,2.357,.261,.347),(.094,2.36,.185,.274),(.15,2.4,.1,.22)
    ],wine,parent,tilt)
    for sign in (-1,1):
        sy=lambda y:y*sign
        # Hollow ears, glinting eyes, tapered brow and nostrils.
        loft('Ear',[
            (-.105,2.898,.132,.094,sy(.185)),(-.064,3.03,.143,.112,sy(.208)),
            (-.04,3.216,.12,.084,sy(.232)),(-.104,3.377,.062,.043,sy(.254)),
            (-.168,3.494,.009,.008,sy(.266))
        ],red,parent)
        cord([(-.157,sy(.263),3.453),(-.119,sy(.31),3.23),(-.111,sy(.315),3.077)],
             .038,black,parent,[.06,1,.18])
        cord([(-.152,sy(.27),3.462),(-.059,sy(.293),3.30),(.008,sy(.294),3.107)],
             .009,gold,parent,[.24,1,.2])
        sphere((-.493,sy(.295),2.746),(.119,.041,.073),wine,parent,-.31)
        sphere((-.513,sy(.327),2.747),(.085,.024,.046),glass,parent,-.32)
        sphere((-.535,sy(.349),2.743),(.025,.012,.024),neon,parent)
        sphere((-.543,sy(.359),2.752),(.009,.005,.007),hot,parent)
        cord([(-.631,sy(.26),2.736),(-.566,sy(.315),2.8),(-.456,sy(.344),2.827),(-.308,sy(.346),2.805)],
             .025,ruby,parent,[.05,.85,1,.05])
        sphere((-1.152,sy(.202),2.214),(.082,.031,.05),wine,parent,.52)
        sphere((-1.162,sy(.223),2.218),(.059,.021,.032),void,parent,.52)
        cord([(-1.293,sy(.093),2.005),(-1.182,sy(.172),2.002),(-1.053,sy(.205),2.071),(-.946,sy(.177),2.136)],
             .013,black,parent,[.1,1,1,.1])
        # Bridle and snaffle.
        cord([(-.941,sy(.157),2.092),(-.75,sy(.237),2.281),(-.334,sy(.398),2.504),(-.109,sy(.415),2.643),(.066,sy(.327),2.934)],
             .032,black,parent)
        cord([(-.94,sy(.161),2.10),(-.75,sy(.263),2.302),(-.334,sy(.423),2.528),(-.086,sy(.417),2.669),(.079,sy(.334),2.947)],
             .008,gold,parent)
        cord([(-.73,sy(.206),2.25),(-.884,sy(.231),2.368),(-1.05,sy(.15),2.454),(-1.122,0,2.46)],
             .028,black,parent)
        ring=torus((-.844,sy(.242),2.214),.094,.017,gold,parent,n=56)
        ring.rotation_euler[0]=pi/2
        sphere((-.84,sy(.239),2.234),(.031,.026,.033),silver,parent)
        disc=cyl((-.107,sy(.412),2.657),.084,.034,gold,parent,.011,48)
        disc.rotation_euler[0]=pi/2
        sphere((-.107,sy(.433),2.657),(.055,.013,.055),glass,parent)
        sphere((-.107,sy(.445),2.657),(.023,.009,.023),ruby,parent)
        cord([(-.868,sy(.242),2.181),(-.418,sy(.417),1.899),(.159,sy(.46),1.66),(.604,sy(.392),1.625),(.799,sy(.252),1.853)],
             .018,gold,parent)
        cord([(-.879,sy(.233),2.172),(-.428,sy(.413),1.866),(.158,sy(.456),1.616),(.615,sy(.388),1.588),(.817,sy(.249),1.846)],
             .025,black,parent)
        cord([(.423,sy(.37),2.355),(.208,sy(.392),1.907),(.061,sy(.438),1.421),(-.237,sy(.503),1.032)],
             .036,ruby,parent,[.05,1,1,.03])
    # Forelock sweeps to a point between the eyes.
    cord([(-.042,0,3.02),(-.287,0,3.075),(-.583,0,2.947),(-.782,0,2.759)],
         .088,black,parent,[.5,1,.85,.07])
    cord([(-.123,-.015,3.065),(-.345,-.027,3.131),(-.63,-.028,2.949),(-.77,-.016,2.763)],
         .011,gold,parent,[.12,1,1,.07])

def keycap(x,y,code):
    # Each cap is a tapered block with rolled shoulders and a separate skirt.
    box((x,y,-.105),(1.37,1.37,.166),void,.09)
    box((x,y,-.063),(1.294,1.294,.19),black,.063)
    box((x,y,.076),(1.23,1.23,.243),graphite,.095)
    box((x,y,.175),(1.133,1.133,.153),black,.082)
    letter(code,(x-.285,y+.297,.254),.209,ink)
    letter('·',(x+.339,y-.339,.254),.21,dim)
    cord([(x-.39,y-.352,.254),(x-.26,y-.352,.254)],.007,gunmetal)

def board():
    global moving,horse,flare,side,halo
    box((0,0,-.45),(21,19,.52),black,.25)
    for j in range(-4,8):
        for i in range(-6,7):
            if abs(i)<=1 and abs(j)<=1:continue
            x,y=i*1.389,j*1.389
            keycap(x,y,chr(65+i+6)+str(8-j))
    # Floating mechanical assembly, its red switch and a stepped spring.
    box((0,0,-.075),(4.114,4.114,.267),graphite,.25)
    box((0,0,.075),(3.97,3.97,.28),black,.245)
    box((0,0,.139),(3.85,3.85,.186),gunmetal,.21)
    box((0,0,.155),(3.791,3.791,.193),black,.209)
    for i in (-1,1):
        for j in (-1,1):screw((i*1.637,j*1.637,.25),.081)
    cyl((0,0,.26),1.31,.104,graphite,None,.067)
    cyl((0,0,.305),1.249,.064,void,None,.011)
    torus((0,0,.32),1.222,.019,neon)
    torus((0,0,.321),1.168,.012,silver)
    cyl((0,0,.433),.715,.261,red,None,.04)
    for j in range(3):
        torus((0,0,.379+j*.075),.842,.05,silver)
    moving=make('Switch stroke',loc=(0,0,.536))
    cyl((0,0,.037),1.084,.143,black,moving,.036)
    cyl((0,0,.109),1.048,.06,neon,moving,.024)
    cyl((0,0,.191),1.068,.149,gunmetal,moving,.036)
    cyl((0,0,.249),1.007,.069,black,moving,.025)
    torus((0,0,.286),.933,.009,gold,moving)
    for i in range(90):
        a=TAU*i/90
        if i%5==0:
            marker=box((1.348*cos(a),1.348*sin(a),.258),(.1,.018,.019),ink,.005)
        else:
            marker=box((1.338*cos(a),1.338*sin(a),.258),(.04,.013,.016),dim,.005)
        marker.rotation_euler.z=a
    letter('E N T E R',(0,-1.646,.259),.23,neon)
    for s in (-1,1):
        cord([(s*.83,-1.653,.259),(s*1.25,-1.653,.259)],.009,silver)
    horse=make('Horse',loc=(0,0,.279),parent=moving)
    knight(horse)
    light('Key strip',(-4,-3,6),(.05,0,2.7),(1,.70,.54),360,1.1,5.6)
    light('Hard silver rim',(3.3,2.35,5),(0,0,3),(.82,.877,1),430,.73,5)
    light('Top strip',(.4,-.2,7.6),(0,0,3),(1,.39,.24),110,3,.24)
    light('Edge',(-2.42,3.1,3.25),(0,0,2.42),(1,.005,.001),490,2.8,3.8)
    side=light('Front reflection',(2.94,-4.4,1.73),(0,0,2.13),(1,.09,.046),143,.64,3.6)
    flare=light('Moving silver',(-3.9,-.44,3),(0,0,2.7),(1,.83,.75),100,.48,3.2)
    halo=light('Ignite',(0,2.42,2.82),(0,0,1.5),(1,.012,.002),55,2.4,2.1)
    for x in [-6,-4.4,-3.2,-2.5,-1.3,1,1.3,1.7,2.35,3.2,4.9,6,6.4,7]:
        z=1.6+.9*sin(x*1.85)
        box((x,9.5,z),(.047,.15,2.1+.96*cos(x)),dim if x<3 else red,.019)
        sphere((x,8.9,z+.3),(.06,.047,.043),neon)
    for j in range(6):
        y=2.1+j*1.389
        box((0,y,.172),(18,.031,.022),dim,.006)

def board_frame(row):
    f,shot,i,n,t,p,enter,leave,step,press,flash,*_=row
    moving.location.z=.536-.207*press
    if shot==1:
        # Go from a close portrait down to the key just before impact.
        horse.rotation_euler.z=-.32+.20*p
        z=3.29-.17*p-.416*press
        camera_x=-2.48+1.53*p
        lens((camera_x,-4.99-.83*t,3.46+.4*p),(-.237+.052*p,0,z),
             (-.52,-.33,3.55-.24*press),74-24*p,2.1,-.035+.064*t)
        flare.location.x=-4.4+p*2.6
        flare.data.energy=145+115*sin(p*pi)
        side.data.energy=80+48*p
        halo.data.energy=44+750*flash
        scene.view_settings.exposure=-1.2+.64*p+1.35*flash
    else:
        horse.rotation_euler.z=-.25+.21*p
        # A moving camera and a small rotation of the round switch.
        a=-.37+.745*p
        radius=13.20+2.48*p
        lens((radius*sin(a),-radius*cos(a),4.1+2.38*p),
             (-.10,0,2.19-.29*p),(-.27,-.17,2.75),55-3*p,1.70,.04-.064*p)
        side.data.energy=128+81*sin(p*pi)
        halo.data.energy=165+190*p
        flare.location.x=-4.1+p*3.2
        flare.data.energy=110+150*p
        scene.view_settings.exposure=-.625+.19*p

if TAKE=='dial':dial()
else:board()
for interval in os.environ.get('SHOTS','42' if TAKE=='dial' else '84,1280').split(','):
    parts=list(map(int,interval.split(':')))
    frames=range(*parts) if len(parts)>1 else parts
    for f in frames:
        output=PATH/f'{f:04}.png'
        if output.exists() and os.getenv('REPLACE')!='1':continue
        if TAKE=='dial':dial_frame(RIG[f])
        else:board_frame(RIG[f])
        temporary=output.with_suffix('.writing.png')
        scene.render.filepath=str(temporary)
        bpy.ops.render.render(write_still=True)
        temporary.replace(output)
        print('Finished',f,flush=True)
