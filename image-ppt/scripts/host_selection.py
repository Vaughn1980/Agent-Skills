"""Explicit user selection; availability must never silently select another app."""
HOSTS=('powerpoint','wps')

def choice_request():
    return {'ok':False,'status':'needs_host_selection',
            'question':'请选择绘图软件：1. 微软 PowerPoint；2. WPS PPT。',
            'choices':[{'number':1,'host_application':'powerpoint','label':'微软 PowerPoint'},
                       {'number':2,'host_application':'wps','label':'WPS PPT'}],
            'application_started':False}
