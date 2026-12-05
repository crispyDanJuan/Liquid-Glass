# -*- coding: utf-8 -*-
"""生成 Connect.cs 里的功能区 XML（每个参数框右侧带上/下箭头的微调按钮）。"""
import io, os, xml.etree.ElementTree as ET

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

groups = [
 ("LGGroupShape", "形状与折射", [
   ("bezel","弧边宽度","0 - 120：边上那圈折射带有多宽，越大越「厚边」。"),
   ("refract","折射力度","0 - 250：边缘弯折的强弱，越大越像凸透镜。"),
   ("thickness","透镜厚度","0 - 160：光程长短，影响整体扭曲与中心缩放。"),
   ("mag","内容缩放","-60 - 80：玻璃里看到的背景相对放大或缩小。"),
   ("blur","背景模糊","0 - 60：高斯模糊的强度，0 表示背景完全清楚。"),
   ("dispersion","彩虹色散","0 - 150：边缘彩虹边的浓度。"),
   ("dispDepth","色散范围","0 - 100：彩虹边往内延伸多深，0 表示只在最边上。"),
 ]),
 ("LGGroupSkin", "表面质感", [
   ("edgeAngle","边缘坡度","50 - 300：倒角的陡缓，越陡折射带越窄、越「立」。"),
   ("tint","颜色浓度","0 - 100：玻璃里掺多少颜色。"),
   ("spec","高光强度","0 - 200：边缘亮边的强度。"),
   ("glowWidth","高光宽度","10 - 60：亮边收口的宽窄。"),
   ("grain","纹理强度","0 - 100：表面细颗粒的多少。"),
   ("grainAngle","纹理方向","-180 - 180：颗粒的方向（度）。"),
   ("grainScale","纹理粗细","50 - 600：颗粒的大小。"),
 ]),
 ("LGGroupLight", "光影", [
   ("lightDeg","光源方向","-180 - 180：亮边从哪边来（度）。"),
   ("shadow","投影浓度","0 - 100：玻璃外投影的深浅。"),
 ]),
]

def param(key, label, tip, ind):
    L=[]
    L.append(ind+'<box id="LGX_%s" boxStyle="horizontal">'%key)
    L.append(ind+'  <editBox id="LGE_%s" label="%s" sizeString="000" getText="GetParamText" onChange="OnParamChange"'%(key,label))
    L.append(ind+'           supertip="%s"/>'%tip)
    L.append(ind+'  <button id="LGMinus_%s" label="−" onAction="OnParamStep" screentip="%s 减一档（Ctrl 一次 10 档）"/>'%(key,label))
    L.append(ind+'  <button id="LGPlus_%s" label="+" onAction="OnParamStep" screentip="%s 加一档（Ctrl 一次 10 档）"/>'%(key,label))
    L.append(ind+'</box>')
    return L

out=[]
out.append('<customUI xmlns="http://schemas.microsoft.com/office/2006/01/customui" onLoad="OnRibbonLoad"><ribbon><tabs>')
out.append('  <tab id="LGTab" label="液态玻璃">')
out.append('''    <group id="LGGroupApply" label="玻璃">
      <button id="LGApply" label="应用玻璃" size="large" imageMso="PictureInsertFromFile"
              onAction="OnApply" screentip="把选中的形状变成液态玻璃"
              supertip="按选中形状的真实轮廓渲染玻璃。玻璃只折射它自己那一层之下的内容，文字留在玻璃上面。"/>
      <button id="LGUpdate" label="更新" size="large" imageMso="Refresh"
              onAction="OnUpdate" screentip="按当前状态重新渲染"
              supertip="形状挪动、背景改过或改过参数后，重新截背景、重新渲染，玻璃会跟着走。"/>
      <button id="LGRemove" label="移除" size="large" imageMso="Delete"
              onAction="OnRemove" screentip="移除玻璃"
              supertip="删掉玻璃并恢复形状原来的填充与线条。"/>
    </group>''')
names=["标准玻璃","磨砂玻璃","水晶高透","烟熏深色","胶囊按钮","白雾面板","冰晶","液态金属","玻璃砖"]
out.append('    <group id="LGGroupMat" label="预设材质">')
out.append('      <menu id="LGMat" label="材质" size="large" imageMso="ShapeStylesGallery"')
out.append('            screentip="九种现成玻璃，打勾的是当前这块玻璃用的材质">')
for i,n in enumerate(names):
    out.append('        <toggleButton id="LGMat_%d" label="%s" getPressed="GetMatPressed" onAction="OnMaterial"/>'%(i,n))
out.append('      </menu>')
out.append('    </group>')

gap=0
for gid,glabel,params in groups:
    out.append('    <group id="%s" label="%s">'%(gid,glabel))
    for i,(k,l,t) in enumerate(params):
        if i>0 and i%3==0 and len(params)>3:
            for _ in range(3):
                gap+=1
                out.append('      <labelControl id="LGGap%d" label=" "/>'%gap)
        out.extend(param(k,l,t,'      '))
    out.append('    </group>')

out.append('''    <group id="LGGroupAnim" label="动画">
      <button id="LGRecAnim" label="录制动画" size="large" imageMso="AnimationCustom"
              onAction="OnRecordAnim" screentip="把这块玻璃的运动录成视频"
              supertip="逐帧重算折射再合成视频，贴在玻璃原来的位置。PowerPoint 自带动画只能挪一张静态图，折射会僵在原地，所以这里走视频。"/>
      <button id="LGAnimHelp" label="说明" imageMso="Help" onAction="OnAnimHelp"/>
    </group>''')
out.append('''    <group id="LGGroupHelp" label="帮助">
      <button id="LGHelp" label="使用说明" imageMso="Help" onAction="OnHelp"/>
      <button id="LGFolder" label="打开目录" imageMso="Folder" onAction="OnOpenFolder"/>
    </group>''')
out.append('  </tab>')
out.append('</tabs></ribbon></customUI>')
xml='\n'.join(out)
ET.fromstring(xml)

open(os.path.join(ROOT,'plugin/csaddin/_ribbon_check.xml'),'w',encoding='utf-8').write(xml)
cs=xml.replace('"','""')
p=os.path.join(ROOT,'plugin/csaddin/Connect.cs')
s=open(p,encoding='utf-8-sig').read()
i=s.index('            sb.Append(@"<customUI')
j=s.index('</tabs></ribbon></customUI>");',i)+len('</tabs></ribbon></customUI>");')
s=s[:i]+'            sb.Append(@"'+cs+'");'+s[j:]
open(p,'w',encoding='utf-8-sig').write(s)
print('ribbon replaced, boxes=%d gaps=%d'%(xml.count('<box '),gap))
