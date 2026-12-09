{
    'name': 'Custom Sales Target & Achievement V20',
    'version': '20.0.1.0.0',
    'category': 'Sales/CRM',
    'summary': 'Product-wise Sales Targets and Achievement Tracking',
    'author': 'skysecretary',
    'depends': ['base','sale_management','sale_margin','crm','mail','product','report_xlsx',],
    'data': [
        'security/sales_target_vs_achievement_groups.xml',
        'security/ir.access.csv',
        'views/target_achieve_views.xml',
        'report/target_report.xml',
    ],
    'license': 'LGPL-3',
    'installable': True,
    'application': False,
}