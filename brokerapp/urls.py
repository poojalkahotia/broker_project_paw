from django.urls import path
from . import views
from django.contrib.auth import views as auth_views
from django.contrib.auth.decorators import login_required
from django.urls import path, reverse_lazy

urlpatterns = [
    
    # Party URLs
    path('parties/', views.party_view, name='party'),

    path('parties/', views.party_view, name='party_create'),  # create/new
    path('parties/list/', views.party_view, name='party'),    # optional list (same view)
    path('parties/edit/<path:pk>/', views.party_view, name='party_edit'),
    path('parties/delete/<path:pk>/', views.party_delete, name='party_delete'),
    
    path('broker/', views.broker_view, name='broker'), 
    path('broker/', views.broker_view, name='broker_create'),
    path('broker/edit/<path:pk>/', views.broker_view, name='broker_edit'),
    path('broker/delete/<path:pk>/', views.broker_delete, name='broker_delete'),
    
    path('firm/', views.firm_view, name='firm'),
    
    path('items/', views.item_view, name='item'),  
    path('items/create/', views.item_view, name='item_create'),
    
    # Authentication URLs
    path("login/", auth_views.LoginView.as_view(template_name="auth/login.html"), name="login"),
    path("logout/", auth_views.LogoutView.as_view(), name="logout"),
    path("password_change/",login_required (auth_views.PasswordChangeView.as_view(template_name="auth/password_change.html", success_url=reverse_lazy('password_change_done'))), name="password_change"),
    path("password_change/done/",login_required (auth_views.PasswordChangeDoneView.as_view(template_name="auth/password_change_done.html")), name="password_change_done"),

    # Root URL redirects to login page
    path("", auth_views.LoginView.as_view(template_name="auth/login.html")),

    # Dashboard
    path("dashboard/", views.dashboard, name='dashboard'),

    path('sale/', views.sale_form, name='sale_form_new'),
    path('sale/<int:invno>/', views.sale_form, name='sale_form_update'),
    path('sale/invoice/<int:invno>/pdf/', views.sale_invoice_pdf, name='sale_invoice_pdf'),
    path('sale/save/', views.save_sale, name='save_sale'),
    path('sale/update/<int:invno>/', views.update_sale, name='update_sale'),
    path('sale/delete/<int:invno>/', views.delete_sale, name='delete_sale'),
    path('saledata/', views.sale_data_view, name='saledata'),
    path('sale-search/', views.sale_search_view, name='sale_search'),
    path("sale-report/", views.sale_report, name="sale_report"),
    path('reports/sales/pdf/', views.sale_report_pdf, name='sale_report_pdf'),

    path("bardana-report/", views.bardana_report, name="bardana_report"),
    path("bardana-report/pdf/", views.bardana_report_pdf, name="bardana_report_pdf"),
    
    # --- PURCHASE URLs ---
    path('purchase/', views.purchase_form, name='purchase_form_new'),
    path('purchase/<int:invno>/', views.purchase_form, name='purchase_form_update'),
    path('purchase/invoice/<int:invno>/pdf/', views.purchase_invoice_pdf, name='purchase_invoice_pdf'),
    path('purchase/save/', views.save_purchase, name='save_purchase'),
    path('purchase/update/<int:invno>/', views.update_purchase, name='update_purchase'),
    path('purchase/delete/<int:invno>/', views.delete_purchase, name='delete_purchase'),
    path('purchasedata/', views.purchase_data_view, name='purchasedata'),
    path("purchase-search/", views.purchase_search_view, name="purchase_search"),
    path("purchase-report/", views.purchase_report, name="purchase_report"),
    path('reports/purchase/pdf/', views.purchase_report_pdf, name='purchase_report_pdf'),


    
    path('daily-page/', views.daily_page_view, name='daily_page'),
    path('daily-page/show/', views.daily_page_show, name='daily_page_show'),         # GET entries for a date (AJAX)
    path('daily-page/jama/add/', views.daily_page_jama_add, name='daily_page_jama_add'),   # POST
    path('daily-page/naame/add/', views.daily_page_naame_add, name='daily_page_naame_add'),# POST
    path('daily-page/jama/update/', views.daily_page_jama_update, name='daily_page_jama_update'),
    path('daily-page/naame/update/', views.daily_page_naame_update, name='daily_page_naame_update'),
    path('daily-page/jama/delete/<int:entry_no>/', views.daily_page_jama_delete, name='daily_page_jama_delete'),
    path('daily-page/naame/delete/<int:entry_no>/', views.daily_page_naame_delete, name='daily_page_naame_delete'),
    path('daily-page/pdf/', views.daily_page_pdf, name='daily_page_pdf'),
    
    # Accounts
    path("account/all-party-balance/", login_required(views.AllPartyBalanceView.as_view()), name="all_party_balance"),
    path("account/party-statement/", login_required(views.PartyStatementView.as_view()), name="party_statement"),

    path('account/broker-statement/', login_required(views.BrokerStatementView.as_view()), name='broker_statement'),
    path('account/broker-sauda-summary/', views.broker_sauda_summary, name='broker_sauda_summary'),
    path('account/all-broker-balance/', login_required(views.AllBrokerBalanceView.as_view()), name='all_broker_balance'),

    # Awak Book Register & Audit
    path('awak-books/', views.awak_book_list_create, name='awak_books'),
    path('awak-books/delete/<int:pk>/', views.awak_book_delete, name='awak_book_delete'),
    path('awak-books/audit/', views.awak_audit_view, name='awak_audit'),

    # Multi-Delivery Sauda Module
    path('multi-delivery/', views.multi_delivery_list, name='multi_delivery_list'),
    path('multi-delivery/create/', views.multi_delivery_create, name='multi_delivery_create'),
    path('multi-delivery/suggest-no/', views.multi_delivery_suggest_no, name='multi_delivery_suggest_no'),
    path('multi-delivery/<int:pk>/edit/', views.multi_delivery_edit, name='multi_delivery_edit'),
    path('multi-delivery/<int:pk>/pdf/', views.multi_delivery_pdf, name='multi_delivery_pdf'),
    path('multi-delivery/<int:pk>/delete/', views.multi_delivery_delete, name='multi_delivery_delete'),

    # Firm Business Summary & Dashboard
    path('report/firm-summary/', views.firm_business_summary, name='firm_business_summary'),
    path('report/firm-summary/pdf/', views.firm_business_summary_pdf, name='firm_business_summary_pdf'),
    path('report/firm-summary/excel/', views.firm_business_summary_excel, name='firm_business_summary_excel'),
]



