import os

application = defines.get('app', 'dist/HOA Excel Mapper.app')
appname = os.path.basename(application)

files = [application]
symlinks = {'Applications': '/Applications'}

icon = 'icon.icns'
background = 'builtin-arrow'
icon_locations = {
    appname: (150, 180),
    'Applications': (450, 180),
}

window_rect = ((100, 100), (600, 400))
icon_size = 100
text_size = 14
