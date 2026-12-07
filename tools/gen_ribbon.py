# -*- coding: utf-8 -*-
"""生成 Connect.cs 里的精简现代 Office 风格功能区 XML（参数调整统一收口到原生右侧任务窗格）。"""
import os, xml.etree.ElementTree as ET

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

names = ["标准玻璃", "磨砂玻璃", "水晶高透", "烟熏深色", "胶囊按钮", "白雾面板", "冰晶", "液态金属", "玻璃砖"]

out = [
    '<customUI xmlns="http://schemas.microsoft.com/office/2006/01/customui" onLoad="OnRibbonLoad"><ribbon><tabs>',
    '  <tab id="LGTab" label="液态玻璃">',
    '''    <group id="LGGroupApply" label="玻璃">
      <button id="LGApply" label="应用玻璃" size="large" imageMso="PictureEffectsPresetGallery"
              onAction="OnApply" screentip="把选中的形状变成液态玻璃"
              supertip="按选中形状的样子做成一块液态玻璃，它会自动透出下面那一层的内容，形状里的文字照常能编辑。"/>
      <button id="LGUpdate" label="刷新背景" size="large" imageMso="Refresh"
              onAction="OnUpdate" screentip="按最新背景重新算一遍玻璃"
              supertip="挪动位置或改过后面的背景后，点这里重新抓取背景并更新玻璃画面。"/>
      <button id="LGRemove" label="移除玻璃" size="large" imageMso="Delete"
              onAction="OnRemove" screentip="去掉液态玻璃，还原成普通形状"
              supertip="删掉玻璃效果，并把形状原来的颜色和边框恢复回来。"/>
    </group>''',
    '    <group id="LGGroupMat" label="预设样式">',
    '      <menu id="LGMat" label="样式预设" size="large" imageMso="ShapeStylesGallery"',
    '            screentip="9 种常用玻璃效果，打勾的是当前正在用的样式">',
]
for i, n in enumerate(names):
    out.append('        <toggleButton id="LGMat_%d" label="%s" getPressed="GetMatPressed" onAction="OnMaterial"/>' % (i, n))
out.extend([
    '      </menu>',
    '    </group>',
    '''    <group id="LGGroupTune" label="参数与层级">
      <toggleButton id="LGPaneToggle" label="参数面板" size="large" imageMso="PropertySheet"
                    getPressed="GetPanePressed" onAction="OnTogglePane"
                    screentip="打开或关闭右侧「设置液态玻璃」面板"
                    supertip="在 PowerPoint 右侧打开参数面板，拖动滑块或直接输入数字就能实时调整玻璃效果。"/>
      <button id="LGZUp" label="上移一层" imageMso="ObjectBringForward" onAction="OnZUp"
              screentip="把玻璃和文字一起往上挪一层"/>
      <button id="LGZDown" label="下移一层" imageMso="ObjectSendBackward" onAction="OnZDown"
              screentip="把玻璃和文字一起往下挪一层"/>
    </group>''',
    '''    <group id="LGGroupAnim" label="动画">
      <button id="LGRecAnim" label="录制动画" size="large" imageMso="AnimationCustom"
              onAction="OnRecordAnim" screentip="把玻璃移动或旋转的过程录成视频"
              supertip="按每一帧重新计算玻璃折射并合成动画视频，自动贴回原位置。"/>
      <button id="LGAnimHelp" label="说明" imageMso="Help" onAction="OnAnimHelp"/>
    </group>''',
    '''    <group id="LGGroupHelp" label="帮助">
      <button id="LGHelp" label="使用说明" imageMso="Help" onAction="OnHelp"/>
      <button id="LGFolder" label="打开目录" imageMso="Folder" onAction="OnOpenFolder"/>
    </group>''',
    '  </tab>',
    '</tabs></ribbon></customUI>'
])

xml = '\n'.join(out)
ET.fromstring(xml)
open(os.path.join(ROOT, 'plugin/csaddin/_ribbon_check.xml'), 'w', encoding='utf-8').write(xml)
print('ribbon xml validated, len=%d' % len(xml))
