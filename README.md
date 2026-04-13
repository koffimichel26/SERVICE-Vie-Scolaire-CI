# SERVICE-Vie-Scolaire-CI
Logiciel de gestion de la vie scolaire 

<html lang="fr">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Insp. Educ. — Système Inspecteur d'Éducation</title>
<link href="https://fonts.googleapis.com/css2?family=Syne:wght@400;600;700;800&family=DM+Sans:ital,wght@0,300;0,400;0,500;1,400&display=swap" rel="stylesheet">
<script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
<style>
:root{
  --vert:#1B5E20;--vert-m:#2E7D32;--vert-c:#43A047;--vert-p:#E8F5E9;
  --orange:#E65100;--jaune:#F9A825;--rouge:#C62828;--bleu:#1565C0;
  --violet:#6A1B9A;--cyan:#00838F;--wa:#25D366;--wa-dark:#128C7E;
  --blanc:#FAFAFA;--gris:#F1F3F2;--gris2:#ECEFF1;--gris3:#B0BEC5;
  --texte:#1A1A2E;--texte-l:#546E7A;
  --sw:248px;--r:14px;
}
*{margin:0;padding:0;box-sizing:border-box;}
body{font-family:'DM Sans',sans-serif;background:var(--gris);color:var(--texte);overflow-x:hidden;}
button{cursor:pointer;font-family:'DM Sans',sans-serif;}
input,select,textarea{font-family:'DM Sans',sans-serif;}

/* ===== SETUP ===== */
#pg-setup{min-height:100vh;display:flex;align-items:center;justify-content:center;background:linear-gradient(135deg,var(--vert) 0%,var(--vert-m) 100%);}
.setup-card{background:#fff;border-radius:20px;width:530px;max-width:96vw;box-shadow:0 32px 80px rgba(0,0,0,.22);overflow:hidden;}
.setup-head{background:var(--vert);padding:30px;text-align:center;}
.setup-head h1{font-family:'Syne',sans-serif;font-size:2.1rem;font-weight:800;color:#fff;letter-spacing:-1px;}
.setup-head h1 span{color:var(--jaune);}
.setup-head p{color:rgba(255,255,255,.6);font-size:.86rem;margin-top:5px;}
.setup-body{padding:30px;}
.setup-step{display:none;}
.setup-step.active{display:block;}
.setup-prog{display:flex;gap:7px;margin-bottom:26px;}
.sp{flex:1;height:4px;border-radius:4px;background:var(--gris2);transition:background .4s;}
.sp.done{background:var(--vert-c);}
.setup-title{font-family:'Syne',sans-serif;font-size:1.05rem;font-weight:700;margin-bottom:16px;}

/* ===== LOGIN ===== */
#pg-login{min-height:100vh;display:none;align-items:stretch;}
.ll{flex:1;background:var(--vert);display:flex;flex-direction:column;justify-content:center;align-items:center;padding:60px 40px;position:relative;overflow:hidden;}
.ll::before{content:'';position:absolute;width:500px;height:500px;border-radius:50%;background:rgba(255,255,255,.04);top:-150px;left:-150px;}
.ll::after{content:'';position:absolute;width:350px;height:350px;border-radius:50%;background:rgba(255,255,255,.04);bottom:-100px;right:-100px;}
.ll-logo{font-family:'Syne',sans-serif;font-size:3rem;font-weight:800;color:#fff;letter-spacing:-1px;margin-bottom:6px;position:relative;z-index:1;}
.ll-logo span{color:var(--jaune);}
.ll-sub{color:rgba(255,255,255,.65);font-size:.9rem;text-align:center;max-width:300px;line-height:1.6;margin-bottom:40px;position:relative;z-index:1;}
.ll-feat{list-style:none;position:relative;z-index:1;}
.ll-feat li{color:rgba(255,255,255,.85);font-size:.85rem;padding:7px 0;display:flex;align-items:center;gap:11px;}
.ll-feat li::before{content:'✓';background:var(--jaune);color:var(--vert);width:21px;height:21px;border-radius:50%;display:flex;align-items:center;justify-content:center;font-size:.72rem;font-weight:700;flex-shrink:0;}
.lr{width:480px;display:flex;flex-direction:column;justify-content:center;padding:60px 50px;background:#fff;}
.lr h2{font-family:'Syne',sans-serif;font-size:1.85rem;font-weight:700;margin-bottom:4px;}
.lr>p{color:var(--texte-l);font-size:.86rem;margin-bottom:28px;}
.login-user-info{background:var(--vert-p);border-radius:11px;padding:13px 15px;display:flex;align-items:center;gap:11px;margin-bottom:22px;}
.login-user-info .av{background:var(--vert);color:#fff;}
.login-user-info div p{font-size:.86rem;font-weight:600;color:var(--vert);}
.login-user-info div span{font-size:.74rem;color:var(--texte-l);}
.login-err{background:#FFEBEE;color:var(--rouge);font-size:.8rem;padding:9px 13px;border-radius:8px;margin-bottom:14px;display:none;}
.login-foot{margin-top:24px;text-align:center;font-size:.75rem;color:var(--gris3);}

/* ===== FORMS ===== */
.fg{margin-bottom:16px;}
.fg label{display:block;font-size:.73rem;font-weight:600;color:var(--texte-l);text-transform:uppercase;letter-spacing:.5px;margin-bottom:6px;}
.fg input,.fg select,.fg textarea{width:100%;padding:11px 13px;border:2px solid #E0E0E0;border-radius:9px;font-size:.9rem;color:var(--texte);background:#fff;transition:border-color .2s;outline:none;}
.fg input:focus,.fg select:focus,.fg textarea:focus{border-color:var(--vert-c);}
.fg textarea{resize:vertical;min-height:86px;}
.fg select{appearance:none;background-image:url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='11' height='7'%3E%3Cpath d='M1 1l4.5 4.5L10 1' stroke='%23546E7A' stroke-width='1.8' fill='none' stroke-linecap='round'/%3E%3C/svg%3E");background-repeat:no-repeat;background-position:right 13px center;}
.fg .hint{font-size:.72rem;color:var(--gris3);margin-top:4px;}
.row2{display:grid;grid-template-columns:1fr 1fr;gap:12px;}

/* ===== BUTTONS ===== */
.btn-p{width:100%;padding:12px;background:var(--vert);color:#fff;border:none;border-radius:9px;font-family:'Syne',sans-serif;font-size:.92rem;font-weight:700;transition:background .2s,transform .1s;}
.btn-p:hover{background:var(--vert-m);transform:translateY(-1px);}
.btn-s{padding:9px 18px;background:var(--gris);color:var(--texte);border:none;border-radius:8px;font-size:.84rem;font-weight:500;transition:background .2s;}
.btn-s:hover{background:var(--gris2);}
.btn-danger{padding:9px 18px;background:#FFEBEE;color:var(--rouge);border:none;border-radius:8px;font-size:.84rem;font-weight:500;transition:background .2s;}
.btn-danger:hover{background:#FFCDD2;}
.btn-act{background:none;border:none;font-size:.78rem;color:var(--vert-c);padding:3px 7px;border-radius:5px;transition:background .15s;}
.btn-act:hover{background:var(--vert-p);}
.btn-act.red{color:var(--rouge);}
.btn-act.red:hover{background:#FFEBEE;}
.btn-wa{display:inline-flex;align-items:center;gap:6px;padding:7px 14px;background:var(--wa);color:#fff;border:none;border-radius:8px;font-size:.8rem;font-weight:600;transition:background .2s;}
.btn-wa:hover{background:var(--wa-dark);}
.btn-sms-send{display:inline-flex;align-items:center;gap:6px;padding:7px 14px;background:var(--bleu);color:#fff;border:none;border-radius:8px;font-size:.8rem;font-weight:600;transition:background .2s;}
.btn-sms-send:hover{background:#0D47A1;}
.btn-pdf{display:inline-flex;align-items:center;gap:6px;padding:7px 14px;background:#FFEBEE;color:var(--rouge);border:none;border-radius:8px;font-size:.8rem;font-weight:600;transition:background .2s;}
.btn-pdf:hover{background:#FFCDD2;}
.btn-print{display:inline-flex;align-items:center;gap:6px;padding:7px 14px;background:#E3F2FD;color:var(--bleu);border:none;border-radius:8px;font-size:.8rem;font-weight:600;transition:background .2s;}
.btn-print:hover{background:#BBDEFB;}
.btn-xls{display:inline-flex;align-items:center;gap:6px;padding:7px 14px;background:#E8F5E9;color:var(--vert);border:none;border-radius:8px;font-size:.8rem;font-weight:600;transition:background .2s;}
.btn-xls:hover{background:#C8E6C9;}
.btn-ic{background:var(--gris);border:none;width:35px;height:35px;border-radius:9px;display:flex;align-items:center;justify-content:center;font-size:.9rem;position:relative;transition:background .2s;}
.btn-ic:hover{background:var(--gris2);}
.nd{position:absolute;top:5px;right:5px;width:7px;height:7px;background:var(--orange);border-radius:50%;border:2px solid #fff;}

/* ===== APP ===== */
#app{display:none;min-height:100vh;}
.sidebar{position:fixed;left:0;top:0;width:var(--sw);height:100vh;background:var(--vert);display:flex;flex-direction:column;z-index:200;overflow-y:auto;}
.sb-brand{padding:22px 20px 15px;border-bottom:1px solid rgba(255,255,255,.1);}
.sb-brand h1{font-family:'Syne',sans-serif;font-size:1.28rem;font-weight:800;color:#fff;}
.sb-brand h1 span{color:var(--jaune);}
.sb-brand p{font-size:.65rem;color:rgba(255,255,255,.38);margin-top:2px;}
.sb-user{padding:12px 20px;border-bottom:1px solid rgba(255,255,255,.1);display:flex;align-items:center;gap:10px;}
.av{width:34px;height:34px;border-radius:50%;background:var(--jaune);display:flex;align-items:center;justify-content:center;font-family:'Syne',sans-serif;font-weight:700;color:var(--vert);font-size:.78rem;flex-shrink:0;}
.sb-user-info p{font-size:.8rem;font-weight:500;color:#fff;}
.sb-user-info span{font-size:.65rem;color:rgba(255,255,255,.38);}
.sb-nav{flex:1;padding:10px 0;}
.nst{font-size:.6rem;font-weight:600;color:rgba(255,255,255,.28);text-transform:uppercase;letter-spacing:1px;padding:9px 20px 4px;}
.ni{display:flex;align-items:center;gap:10px;padding:9px 20px;color:rgba(255,255,255,.7);cursor:pointer;transition:all .2s;font-size:.82rem;border-left:3px solid transparent;}
.ni:hover{background:rgba(255,255,255,.07);color:#fff;}
.ni.active{background:rgba(255,255,255,.12);color:#fff;border-left-color:var(--jaune);}
.ni-ic{font-size:.95rem;width:18px;text-align:center;}
.nb{margin-left:auto;background:var(--orange);color:#fff;font-size:.6rem;font-weight:700;padding:2px 6px;border-radius:20px;}
.sb-bot{padding:12px 20px;border-top:1px solid rgba(255,255,255,.1);}
.btn-logout{display:flex;align-items:center;gap:8px;color:rgba(255,255,255,.5);background:none;border:none;font-size:.8rem;transition:color .2s;padding:0;}
.btn-logout:hover{color:#fff;}
.main{margin-left:var(--sw);min-height:100vh;display:flex;flex-direction:column;}
.topbar{background:#fff;padding:12px 26px;display:flex;align-items:center;justify-content:space-between;border-bottom:1px solid var(--gris2);position:sticky;top:0;z-index:100;}
.tb-title{font-family:'Syne',sans-serif;font-size:1.1rem;font-weight:700;}
.tb-sub{font-size:.74rem;color:var(--texte-l);margin-top:1px;}
.tb-right{display:flex;align-items:center;gap:9px;}
.content{flex:1;padding:20px 26px;}
.page{display:none;}
.page.active{display:block;}

/* ===== STATS ===== */
.sg{display:grid;grid-template-columns:repeat(4,1fr);gap:14px;margin-bottom:20px;}
.sc{background:#fff;border-radius:var(--r);padding:17px;border:1px solid var(--gris2);transition:transform .2s,box-shadow .2s;}
.sc:hover{transform:translateY(-3px);box-shadow:0 8px 22px rgba(0,0,0,.07);}
.sc-ic{width:38px;height:38px;border-radius:10px;display:flex;align-items:center;justify-content:center;font-size:1.05rem;margin-bottom:10px;}
.sc-ic.g{background:var(--vert-p);}
.sc-ic.o{background:#FFF3E0;}
.sc-ic.r{background:#FFEBEE;}
.sc-ic.b{background:#E3F2FD;}
.sc-v{font-family:'Syne',sans-serif;font-size:1.75rem;font-weight:800;line-height:1;}
.sc-l{font-size:.74rem;color:var(--texte-l);margin-top:4px;}
.sc-t{font-size:.68rem;font-weight:500;margin-top:3px;}
.sc-t.up{color:var(--vert-c);}
.sc-t.dn{color:var(--orange);}
.st{font-family:'Syne',sans-serif;font-size:.9rem;font-weight:700;margin-bottom:12px;display:flex;align-items:center;gap:9px;}
.st::after{content:'';flex:1;height:1px;background:var(--gris2);}

/* ===== ALERTE BANNER ===== */
.alert-banner{background:#FFF3E0;border:1px solid #FFB74D;border-radius:10px;padding:12px 16px;margin-bottom:16px;display:flex;align-items:center;gap:10px;cursor:pointer;transition:background .2s;}
.alert-banner:hover{background:#FFE0B2;}
.alert-banner .ab-ic{font-size:1.2rem;}
.alert-banner p{font-size:.83rem;color:var(--orange);font-weight:500;flex:1;}
.alert-banner span{font-size:.75rem;color:var(--texte-l);}

/* ===== TABLE ===== */
.table-wrap{background:#fff;border-radius:var(--r);border:1px solid var(--gris2);overflow:hidden;margin-bottom:16px;}
.tw-head{padding:13px 16px;border-bottom:1px solid var(--gris2);display:flex;align-items:center;justify-content:space-between;gap:9px;flex-wrap:wrap;}
.tw-head h3{font-family:'Syne',sans-serif;font-size:.88rem;font-weight:700;}
.search-bar{display:flex;align-items:center;gap:6px;background:var(--gris);border-radius:8px;padding:6px 12px;flex:1;max-width:240px;}
.search-bar input{background:none;border:none;outline:none;font-size:.81rem;color:var(--texte);width:100%;}
.tw-actions{display:flex;gap:7px;align-items:center;flex-wrap:wrap;}
table{width:100%;border-collapse:collapse;}
thead th{background:var(--gris);padding:9px 13px;text-align:left;font-size:.68rem;font-weight:600;color:var(--texte-l);text-transform:uppercase;letter-spacing:.4px;}
tbody tr{border-bottom:1px solid var(--gris2);transition:background .15s;}
tbody tr:last-child{border-bottom:none;}
tbody tr:hover{background:#F9FFFE;}
tbody td{padding:10px 13px;font-size:.81rem;}
.td-name{font-weight:500;}
.td-sub{font-size:.71rem;color:var(--texte-l);margin-top:1px;}
.flex-cell{display:flex;align-items:center;gap:8px;}
.empty-state{text-align:center;padding:36px;color:var(--texte-l);}
.empty-state .es-ic{font-size:2.2rem;margin-bottom:9px;}
.empty-state p{font-size:.85rem;}

/* ===== BADGE ===== */
.badge{font-size:.65rem;font-weight:600;padding:3px 9px;border-radius:20px;white-space:nowrap;}
.b-green{background:var(--vert-p);color:var(--vert);}
.b-orange{background:#FFF3E0;color:var(--orange);}
.b-red{background:#FFEBEE;color:var(--rouge);}
.b-blue{background:#E3F2FD;color:var(--bleu);}
.b-violet{background:#F3E5F5;color:var(--violet);}
.b-gray{background:var(--gris2);color:var(--texte-l);}
.b-wa{background:#E8F8F0;color:var(--wa-dark);}

/* ===== PANEL ===== */
.panel{background:#fff;border-radius:var(--r);border:1px solid var(--gris2);overflow:hidden;margin-bottom:14px;}
.ph{padding:13px 16px;border-bottom:1px solid var(--gris2);display:flex;align-items:center;justify-content:space-between;}
.ph h3{font-family:'Syne',sans-serif;font-size:.86rem;font-weight:700;}
.ph a{font-size:.72rem;color:var(--vert-c);cursor:pointer;}
.li{display:flex;align-items:center;gap:11px;padding:10px 16px;border-bottom:1px solid #F5F5F5;transition:background .15s;cursor:pointer;}
.li:last-child{border-bottom:none;}
.li:hover{background:var(--gris);}
.li-info{flex:1;}
.li-name{font-size:.81rem;font-weight:500;}
.li-sub{font-size:.71rem;color:var(--texte-l);margin-top:1px;}
.two-col{display:grid;grid-template-columns:1fr 1fr;gap:14px;}

/* ===== MODULES ===== */
.mg{display:grid;grid-template-columns:repeat(4,1fr);gap:12px;margin-bottom:20px;}
.mc{background:#fff;border-radius:var(--r);padding:18px 15px;display:flex;flex-direction:column;gap:8px;border:1px solid var(--gris2);cursor:pointer;transition:all .22s;position:relative;overflow:hidden;}
.mc::before{content:'';position:absolute;bottom:0;left:0;right:0;height:3px;background:var(--mc,var(--vert-c));transform:scaleX(0);transition:transform .22s;}
.mc:hover{transform:translateY(-3px);box-shadow:0 10px 24px rgba(0,0,0,.08);}
.mc:hover::before{transform:scaleX(1);}
.mc-em{font-size:1.55rem;line-height:1;}
.mc-name{font-family:'Syne',sans-serif;font-size:.84rem;font-weight:700;line-height:1.3;}
.mc-desc{font-size:.7rem;color:var(--texte-l);line-height:1.4;}
.mc-arr{margin-top:auto;font-size:.7rem;color:var(--gris3);font-weight:500;transition:color .2s;display:flex;align-items:center;gap:4px;}
.mc:hover .mc-arr{color:var(--vert-c);gap:8px;}

/* ===== MODAL ===== */
.modal-bg{display:none;position:fixed;inset:0;background:rgba(0,0,0,.45);z-index:500;align-items:center;justify-content:center;}
.modal-bg.open{display:flex;}
.modal{background:#fff;border-radius:16px;width:560px;max-width:96vw;max-height:92vh;overflow-y:auto;box-shadow:0 24px 60px rgba(0,0,0,.18);}
.modal.wide{width:680px;}
.modal-head{padding:18px 22px 14px;border-bottom:1px solid var(--gris2);display:flex;align-items:center;justify-content:space-between;position:sticky;top:0;background:#fff;z-index:1;}
.modal-head h2{font-family:'Syne',sans-serif;font-size:1.02rem;font-weight:700;}
.btn-close{background:var(--gris);border:none;width:29px;height:29px;border-radius:7px;font-size:.88rem;display:flex;align-items:center;justify-content:center;transition:background .2s;}
.btn-close:hover{background:var(--gris2);}
.modal-body{padding:18px 22px;}
.modal-foot{padding:13px 22px;border-top:1px solid var(--gris2);display:flex;justify-content:flex-end;gap:9px;position:sticky;bottom:0;background:#fff;}

/* ===== IMPORT ===== */
.import-zone{border:2px dashed var(--gris2);border-radius:11px;padding:28px;text-align:center;cursor:pointer;transition:all .2s;background:var(--gris);}
.import-zone:hover{border-color:var(--vert-c);background:var(--vert-p);}
.import-zone .iz-ic{font-size:2rem;margin-bottom:9px;}
.import-zone p{font-size:.85rem;color:var(--texte-l);}
.import-zone strong{font-size:.79rem;color:var(--vert-c);}
.import-zone input[type=file]{display:none;}
.import-preview{background:var(--gris);border-radius:9px;padding:12px;margin-top:12px;font-size:.78rem;max-height:150px;overflow-y:auto;}
.import-preview table{width:100%;font-size:.75rem;}
.import-preview th{padding:3px 7px;text-align:left;font-weight:600;border-bottom:1px solid var(--gris2);}
.import-preview td{padding:3px 7px;border-bottom:1px solid #F5F5F5;}
.template-dl{display:flex;gap:9px;flex-wrap:wrap;}
.btn-dl{display:flex;align-items:center;gap:6px;padding:7px 13px;border-radius:7px;background:var(--vert-p);color:var(--vert);border:none;font-size:.78rem;font-weight:500;cursor:pointer;transition:background .2s;}
.btn-dl:hover{background:#C8E6C9;}

/* ===== PROFIL ===== */
.param-section{background:#fff;border-radius:var(--r);border:1px solid var(--gris2);padding:20px;margin-bottom:16px;}
.param-section h3{font-family:'Syne',sans-serif;font-size:.92rem;font-weight:700;margin-bottom:16px;padding-bottom:9px;border-bottom:1px solid var(--gris2);}
.profil-header{display:flex;align-items:center;gap:16px;margin-bottom:20px;}
.profil-av{width:66px;height:66px;border-radius:50%;background:var(--jaune);display:flex;align-items:center;justify-content:center;font-family:'Syne',sans-serif;font-weight:700;color:var(--vert);font-size:1.5rem;flex-shrink:0;}
.profil-av-info p{font-family:'Syne',sans-serif;font-size:1.05rem;font-weight:700;}
.profil-av-info span{font-size:.78rem;color:var(--texte-l);}
.pwd-strength{height:4px;border-radius:4px;margin-top:5px;transition:all .4s;}
.pwd-hint{font-size:.7rem;margin-top:3px;}

/* ===== COMMUNICATION ===== */
.comm-tabs{display:flex;gap:8px;margin-bottom:18px;}
.ct{padding:8px 18px;border-radius:8px;border:2px solid var(--gris2);font-size:.83rem;font-weight:500;cursor:pointer;transition:all .2s;background:#fff;color:var(--texte-l);}
.ct.active{border-color:var(--vert-c);background:var(--vert-p);color:var(--vert);}
.ct.wa-tab.active{border-color:var(--wa);background:#E8F8F0;color:var(--wa-dark);}
.comm-panel{display:none;}
.comm-panel.active{display:block;}
.sms-box{background:#fff;border-radius:var(--r);border:1px solid var(--gris2);padding:18px;margin-bottom:14px;}
.sms-preview{background:var(--gris);border-radius:9px;padding:12px;font-size:.81rem;color:var(--texte-l);margin-top:7px;min-height:52px;line-height:1.5;}
.sms-count{text-align:right;font-size:.71rem;color:var(--gris3);margin-top:4px;}
.rtag{background:var(--vert-p);color:var(--vert);font-size:.74rem;padding:4px 10px;border-radius:20px;display:inline-flex;align-items:center;gap:5px;margin:2px;}
.rtag button{background:none;border:none;color:var(--vert);font-size:.86rem;line-height:1;cursor:pointer;}
.sms-item{padding:10px 0;border-bottom:1px solid var(--gris2);}
.sms-item:last-child{border-bottom:none;}
.sms-meta{display:flex;align-items:center;justify-content:space-between;margin-bottom:3px;}
.sms-dest{font-size:.79rem;font-weight:500;}
.sms-date{font-size:.69rem;color:var(--gris3);}
.sms-msg{font-size:.77rem;color:var(--texte-l);line-height:1.4;}

/* ===== RAPPORTS ===== */
.rapport-grid{display:grid;grid-template-columns:repeat(3,1fr);gap:12px;margin-bottom:18px;}
.rc{background:#fff;border-radius:var(--r);padding:17px;border:1px solid var(--gris2);cursor:pointer;transition:all .2s;}
.rc:hover{border-color:var(--vert-c);box-shadow:0 6px 18px rgba(0,0,0,.07);}
.rc-ic{font-size:1.45rem;margin-bottom:8px;}
.rc-name{font-family:'Syne',sans-serif;font-size:.86rem;font-weight:700;margin-bottom:3px;}
.rc-desc{font-size:.74rem;color:var(--texte-l);}
.bar-chart{background:#fff;border-radius:var(--r);border:1px solid var(--gris2);padding:17px;}
.bar-row{display:flex;align-items:center;gap:10px;margin-bottom:10px;}
.bar-label{font-size:.75rem;color:var(--texte-l);width:80px;flex-shrink:0;}
.bar-track{flex:1;background:var(--gris);border-radius:20px;height:9px;overflow:hidden;}
.bar-fill{height:100%;border-radius:20px;transition:width .7s ease;}
.bar-val{font-size:.74rem;font-weight:600;width:26px;text-align:right;}

/* ===== ÉDUCATEURS ===== */
.educ-cards{display:grid;grid-template-columns:repeat(3,1fr);gap:12px;}
.ec{background:#fff;border-radius:var(--r);padding:17px;border:1px solid var(--gris2);text-align:center;transition:all .2s;}
.ec:hover{transform:translateY(-3px);box-shadow:0 8px 22px rgba(0,0,0,.07);}
.ec-av{width:48px;height:48px;border-radius:50%;display:flex;align-items:center;justify-content:center;font-family:'Syne',sans-serif;font-weight:700;font-size:.96rem;margin:0 auto 9px;}
.ec-name{font-family:'Syne',sans-serif;font-size:.86rem;font-weight:700;margin-bottom:2px;}
.ec-role{font-size:.71rem;color:var(--texte-l);margin-bottom:8px;}
.ec-info{display:flex;justify-content:center;gap:12px;font-size:.71rem;color:var(--texte-l);}
.ec-stat strong{display:block;font-family:'Syne',sans-serif;font-size:.92rem;font-weight:700;color:var(--texte);}

/* ===== PDF PREVIEW ===== */
#pdf-frame{display:none;}
@media print{
  body > *{display:none!important;}
  #print-area{display:block!important;font-family:'DM Sans',sans-serif;padding:20px;}
  #print-area h1{font-family:'Syne',sans-serif;font-size:1.4rem;font-weight:700;margin-bottom:4px;}
  #print-area .print-meta{font-size:.8rem;color:#546E7A;margin-bottom:20px;}
  #print-area table{width:100%;border-collapse:collapse;font-size:.82rem;}
  #print-area th{background:#E8F5E9;padding:8px 10px;text-align:left;border:1px solid #ddd;font-weight:600;}
  #print-area td{padding:8px 10px;border:1px solid #ddd;}
  #print-area tr:nth-child(even){background:#F9FFFE;}
}
#print-area{display:none;}

/* ===== TOAST ===== */
.toast{position:fixed;bottom:22px;right:22px;background:var(--vert);color:#fff;padding:10px 16px;border-radius:9px;font-size:.81rem;font-weight:500;z-index:999;opacity:0;transform:translateY(10px);transition:all .3s;pointer-events:none;max-width:320px;}
.toast.show{opacity:1;transform:translateY(0);}
.toast.err{background:var(--rouge);}
.toast.wa{background:var(--wa);}

/* ===== ANIMS ===== */
@keyframes fadeUp{from{opacity:0;transform:translateY(13px);}to{opacity:1;transform:translateY(0);}}
.fu{animation:fadeUp .3s ease forwards;}
.d1{animation-delay:.05s;opacity:0;}
.d2{animation-delay:.1s;opacity:0;}
.d3{animation-delay:.15s;opacity:0;}
.d4{animation-delay:.2s;opacity:0;}
</style>
</head>
<body>

<!-- ===== SETUP ===== -->
<div id="pg-setup">
  <div class="setup-card">
    <div class="setup-head">
      <h1>Insp.<span>Educ</span></h1>
      <p>Configuration initiale — Inspecteur d'Éducation</p>
    </div>
    <div class="setup-body">
      <div class="setup-prog">
        <div class="sp done" id="sp1"></div>
        <div class="sp" id="sp2"></div>
        <div class="sp" id="sp3"></div>
      </div>
      <div class="setup-step active" id="step1">
        <div class="setup-title">👤 Informations de l'Inspecteur d'Éducation</div>
        <div class="row2"><div class="fg"><label>Nom</label><input type="text" id="s-nom" placeholder="Votre nom"></div><div class="fg"><label>Prénom(s)</label><input type="text" id="s-prenom" placeholder="Vos prénoms"></div></div>
        <div class="fg"><label>Établissement</label><input type="text" id="s-etab" placeholder="Ex: Lycée Moderne de Cocody"></div>
        <div class="row2"><div class="fg"><label>Téléphone</label><input type="tel" id="s-tel" placeholder="07 XX XX XX XX"></div><div class="fg"><label>Ville / Commune</label><input type="text" id="s-ville" placeholder="Ex: Cocody, Abidjan"></div></div>
        <button class="btn-p" onclick="setupStep2()">Continuer →</button>
      </div>
      <div class="setup-step" id="step2">
        <div class="setup-title">🔐 Créer vos identifiants de connexion</div>
        <div class="fg"><label>Identifiant</label><input type="text" id="s-login" placeholder="Ex: ie.konan" autocomplete="off"><div class="hint">Sera utilisé pour vous connecter</div></div>
        <div class="fg"><label>Mot de passe</label><input type="password" id="s-pwd1" placeholder="Minimum 6 caractères" oninput="checkPwd('s-pwd1','pwd-strength','pwd-hint')"><div class="pwd-strength" id="pwd-strength"></div><div class="pwd-hint" id="pwd-hint"></div></div>
        <div class="fg"><label>Confirmer le mot de passe</label><input type="password" id="s-pwd2" placeholder="Répétez le mot de passe"></div>
        <div style="display:flex;gap:9px"><button class="btn-s" onclick="showSetupStep(1)">← Retour</button><button class="btn-p" onclick="setupStep3()">Continuer →</button></div>
      </div>
      <div class="setup-step" id="step3">
        <div class="setup-title">📂 Importer vos données (optionnel)</div>
        <p style="font-size:.82rem;color:var(--texte-l);margin-bottom:16px">Vous pouvez importer maintenant ou plus tard depuis l'application.</p>
        <div style="margin-bottom:14px">
          <div style="font-size:.76rem;font-weight:600;color:var(--texte-l);text-transform:uppercase;letter-spacing:.4px;margin-bottom:7px">Liste des élèves (CSV)</div>
          <div class="import-zone" onclick="document.getElementById('f-setup-e').click()"><div class="iz-ic">👨‍🎓</div><p>Importer CSV élèves</p><strong id="lbl-setup-e">nom, prénom, classe, téléphone parent</strong><input type="file" id="f-setup-e" accept=".csv" onchange="handleCSV(this.files[0],'eleves','lbl-setup-e',null)"></div>
        </div>
        <div style="margin-bottom:18px">
          <div style="font-size:.76rem;font-weight:600;color:var(--texte-l);text-transform:uppercase;letter-spacing:.4px;margin-bottom:7px">Liste des éducateurs (CSV)</div>
          <div class="import-zone" onclick="document.getElementById('f-setup-ed').click()"><div class="iz-ic">👥</div><p>Importer CSV éducateurs</p><strong id="lbl-setup-ed">nom, prénom, rôle, téléphone, zone</strong><input type="file" id="f-setup-ed" accept=".csv" onchange="handleCSV(this.files[0],'educateurs','lbl-setup-ed',null)"></div>
        </div>
        <div style="display:flex;gap:9px"><button class="btn-s" onclick="showSetupStep(2)">← Retour</button><button class="btn-p" onclick="finishSetup()">✓ Terminer la configuration</button></div>
      </div>
    </div>
  </div>
</div>

<!-- ===== LOGIN ===== -->
<div id="pg-login">
  <div class="ll">
    <div class="ll-logo">Insp.<span>Educ</span></div>
    <p class="ll-sub">Système numérique de gestion pour Inspecteurs d'Éducation — Côte d'Ivoire</p>
    <ul class="ll-feat">
      <li>Gestion des absences & retards</li>
      <li>Suivi disciplinaire des élèves</li>
      <li>SMS & WhatsApp (parents & direction)</li>
      <li>Génération PDF & impression</li>
      <li>Export Excel & rapports automatisés</li>
    </ul>
  </div>
  <div class="lr">
    <h2>Connexion</h2>
    <p>Accédez à votre espace Inspecteur d'Éducation</p>
    <div class="login-user-info"><div class="av" id="login-av">IE</div><div><p id="login-fullname">—</p><span id="login-etab">—</span></div></div>
    <div class="login-err" id="login-err">Identifiant ou mot de passe incorrect.</div>
    <div class="fg"><label>Identifiant</label><input type="text" id="inp-login" placeholder="Votre identifiant"></div>
    <div class="fg"><label>Mot de passe</label><input type="password" id="inp-pwd" placeholder="••••••••" onkeydown="if(event.key==='Enter')doLogin()"></div>
    <button class="btn-p" onclick="doLogin()" style="margin-top:4px">Se connecter</button>
    <p class="login-foot">© 2025 Insp. Educ. · Côte d'Ivoire</p>
  </div>
</div>

<!-- ===== APP ===== -->
<div id="app">
  <aside class="sidebar">
    <div class="sb-brand"><h1>Insp.<span>Educ</span></h1><p id="sb-etab">—</p></div>
    <div class="sb-user"><div class="av" id="sb-av">IE</div><div class="sb-user-info"><p id="sb-name">—</p><span>Inspecteur d'Éducation</span></div></div>
    <nav class="sb-nav">
      <div class="nst">Principal</div>
      <div class="ni active" onclick="nav('dashboard')"><span class="ni-ic">🏠</span>Tableau de bord</div>
      <div class="nst">Gestion</div>
      <div class="ni" onclick="nav('eleves')"><span class="ni-ic">👨‍🎓</span>Élèves</div>
      <div class="ni" onclick="nav('absences')"><span class="ni-ic">📅</span>Absences & Retards<span class="nb" id="nb-abs">0</span></div>
      <div class="ni" onclick="nav('discipline')"><span class="ni-ic">⚠️</span>Discipline<span class="nb" id="nb-disc">0</span></div>
      <div class="ni" onclick="nav('educateurs')"><span class="ni-ic">👥</span>Éducateurs</div>
      <div class="nst">Communication</div>
      <div class="ni" onclick="nav('comm-parents')"><span class="ni-ic">💬</span>Parents</div>
      <div class="ni" onclick="nav('comm-chef')"><span class="ni-ic">🏫</span>Chef d'Établissement</div>
      <div class="nst">Analyse</div>
      <div class="ni" onclick="nav('rapports')"><span class="ni-ic">📊</span>Rapports & Stats</div>
      <div class="nst">Compte</div>
      <div class="ni" onclick="nav('profil')"><span class="ni-ic">⚙️</span>Mon profil</div>
    </nav>
    <div class="sb-bot"><button class="btn-logout" onclick="doLogout()"><span>🚪</span>Déconnexion</button></div>
  </aside>

  <main class="main">
    <div class="topbar">
      <div><div class="tb-title" id="tb-title">Tableau de bord</div><div class="tb-sub" id="tb-sub">Chargement...</div></div>
      <div class="tb-right">
        <button class="btn-ic" onclick="nav('rapports')" title="Alertes">🔔<span class="nd" id="alerte-dot" style="display:none"></span></button>
        <div class="av" id="top-av" onclick="nav('profil')" style="cursor:pointer">IE</div>
      </div>
    </div>

    <div class="content">

      <!-- DASHBOARD -->
      <div class="page active" id="pg-dashboard">
        <div id="alerte-zone"></div>
        <div class="sg">
          <div class="sc fu d1"><div class="sc-ic g">👨‍🎓</div><div class="sc-v" id="stat-eleves">0</div><div class="sc-l">Élèves inscrits</div><div class="sc-t up" id="stat-classes-txt"></div></div>
          <div class="sc fu d2"><div class="sc-ic o">📅</div><div class="sc-v" id="stat-abs">0</div><div class="sc-l">Absences enregistrées</div><div class="sc-t dn" id="stat-abs-txt"></div></div>
          <div class="sc fu d3"><div class="sc-ic r">⚠️</div><div class="sc-v" id="stat-inc">0</div><div class="sc-l">Incidents en cours</div><div class="sc-t dn" id="stat-inc-txt"></div></div>
          <div class="sc fu d4"><div class="sc-ic b">👥</div><div class="sc-v" id="stat-educ">0</div><div class="sc-l">Éducateurs actifs</div><div class="sc-t up" id="stat-educ-txt"></div></div>
        </div>
        <div class="st fu">Accès rapide</div>
        <div class="mg">
          <div class="mc fu d1" style="--mc:#2E7D32" onclick="nav('eleves')"><div class="mc-em">👨‍🎓</div><div class="mc-name">Élèves</div><div class="mc-desc">Fiches individuelles</div><div class="mc-arr">Ouvrir →</div></div>
          <div class="mc fu d2" style="--mc:#E65100" onclick="nav('absences')"><div class="mc-em">📅</div><div class="mc-name">Absences</div><div class="mc-desc">Saisie & alertes</div><div class="mc-arr">Ouvrir →</div></div>
          <div class="mc fu d3" style="--mc:#C62828" onclick="nav('discipline')"><div class="mc-em">⚠️</div><div class="mc-name">Discipline</div><div class="mc-desc">Sanctions & convocations</div><div class="mc-arr">Ouvrir →</div></div>
          <div class="mc fu d4" style="--mc:#1565C0" onclick="nav('educateurs')"><div class="mc-em">👥</div><div class="mc-name">Éducateurs</div><div class="mc-desc">Plannings & présence</div><div class="mc-arr">Ouvrir →</div></div>
          <div class="mc fu d1" style="--mc:#25D366" onclick="nav('comm-parents')"><div class="mc-em">💬</div><div class="mc-name">Communication</div><div class="mc-desc">SMS & WhatsApp parents</div><div class="mc-arr">Ouvrir →</div></div>
          <div class="mc fu d2" style="--mc:#6A1B9A" onclick="nav('comm-chef')"><div class="mc-em">🏫</div><div class="mc-name">Chef d'Établissement</div><div class="mc-desc">SMS, WhatsApp & rapports</div><div class="mc-arr">Ouvrir →</div></div>
          <div class="mc fu d3" style="--mc:#00838F" onclick="nav('rapports')"><div class="mc-em">📊</div><div class="mc-name">Rapports & Stats</div><div class="mc-desc">PDF, Excel, impression</div><div class="mc-arr">Ouvrir →</div></div>
          <div class="mc fu d4" style="--mc:#558B2F" onclick="nav('profil')"><div class="mc-em">⚙️</div><div class="mc-name">Mon profil</div><div class="mc-desc">Identifiants & paramètres</div><div class="mc-arr">Ouvrir →</div></div>
        </div>
        <div class="two-col">
          <div class="panel fu"><div class="ph"><h3>📅 Dernières absences</h3><a onclick="nav('absences')">Voir tout</a></div><div id="dash-abs-list"><div class="empty-state"><div class="es-ic">📅</div><p>Aucune absence</p></div></div></div>
          <div class="panel fu"><div class="ph"><h3>⚠️ Derniers incidents</h3><a onclick="nav('discipline')">Voir tout</a></div><div id="dash-disc-list"><div class="empty-state"><div class="es-ic">⚠️</div><p>Aucun incident</p></div></div></div>
        </div>
      </div>

      <!-- ÉLÈVES -->
      <div class="page" id="pg-eleves">
        <div class="table-wrap fu">
          <div class="tw-head">
            <h3>👨‍🎓 Liste des élèves</h3>
            <div class="search-bar"><span>🔍</span><input type="text" placeholder="Rechercher..." oninput="filterTable(this,'tbl-eleves')"></div>
            <div class="tw-actions">
              <select id="fc-eleve" onchange="filterByClass('tbl-eleves',this)" style="padding:6px 11px;border:2px solid var(--gris2);border-radius:8px;font-size:.8rem;outline:none;"><option value="">Toutes les classes</option></select>
              <button class="btn-xls" onclick="exportExcel('eleves')">📊 Excel</button>
              <button class="btn-print" onclick="printTable('eleves')">🖨️ Imprimer</button>
              <button class="btn-s" onclick="openModal('modal-import-eleves')">📂 CSV</button>
              <button class="btn-p" style="width:auto;padding:7px 15px;font-size:.81rem" onclick="openModal('modal-eleve')">+ Nouveau</button>
            </div>
          </div>
          <table id="tbl-eleves">
            <thead><tr><th>Élève</th><th>Classe</th><th>Tél. parent</th><th>Absences</th><th>Statut</th><th>Actions</th></tr></thead>
            <tbody id="tbody-eleves"><tr><td colspan="6"><div class="empty-state"><div class="es-ic">👨‍🎓</div><p>Aucun élève. Ajoutez ou importez un fichier CSV.</p></div></td></tr></tbody>
          </table>
        </div>
      </div>

      <!-- ABSENCES -->
      <div class="page" id="pg-absences">
        <div class="sg" style="grid-template-columns:repeat(3,1fr)">
          <div class="sc fu"><div class="sc-ic o">📅</div><div class="sc-v" id="cnt-abs-total">0</div><div class="sc-l">Absences totales</div></div>
          <div class="sc fu"><div class="sc-ic b">⏰</div><div class="sc-v" id="cnt-ret-total">0</div><div class="sc-l">Retards totaux</div></div>
          <div class="sc fu"><div class="sc-ic g">✉️</div><div class="sc-v" id="cnt-sms-abs">0</div><div class="sc-l">Notifications envoyées</div></div>
        </div>
        <div class="table-wrap fu">
          <div class="tw-head">
            <h3>📅 Registre des absences</h3>
            <div class="search-bar"><span>🔍</span><input type="text" placeholder="Rechercher..." oninput="filterTable(this,'tbl-abs')"></div>
            <div class="tw-actions">
              <select id="fc-abs" onchange="filterByClass('tbl-abs',this)" style="padding:6px 11px;border:2px solid var(--gris2);border-radius:8px;font-size:.8rem;outline:none;"><option value="">Toutes classes</option></select>
              <button class="btn-pdf" onclick="genPDF('absences')">📄 PDF</button>
              <button class="btn-xls" onclick="exportExcel('absences')">📊 Excel</button>
              <button class="btn-print" onclick="printTable('absences')">🖨️ Imprimer</button>
              <button class="btn-p" style="width:auto;padding:7px 15px;font-size:.81rem" onclick="openModal('modal-absence')">+ Saisir</button>
            </div>
          </div>
          <table id="tbl-abs">
            <thead><tr><th>Élève</th><th>Classe</th><th>Date</th><th>Type</th><th>Motif</th><th>Notification</th><th>Actions</th></tr></thead>
            <tbody id="tbody-abs"><tr><td colspan="7"><div class="empty-state"><div class="es-ic">📅</div><p>Aucune absence enregistrée.</p></div></td></tr></tbody>
          </table>
        </div>
      </div>

      <!-- DISCIPLINE -->
      <div class="page" id="pg-discipline">
        <div class="sg" style="grid-template-columns:repeat(3,1fr)">
          <div class="sc fu"><div class="sc-ic r">⚠️</div><div class="sc-v" id="cnt-inc-cours">0</div><div class="sc-l">En cours</div></div>
          <div class="sc fu"><div class="sc-ic o">📋</div><div class="sc-v" id="cnt-inc-total">0</div><div class="sc-l">Total incidents</div></div>
          <div class="sc fu"><div class="sc-ic b">✅</div><div class="sc-v" id="cnt-inc-res">0</div><div class="sc-l">Résolus</div></div>
        </div>
        <div class="table-wrap fu">
          <div class="tw-head">
            <h3>⚠️ Registre disciplinaire</h3>
            <div class="search-bar"><span>🔍</span><input type="text" placeholder="Rechercher..." oninput="filterTable(this,'tbl-disc')"></div>
            <div class="tw-actions">
              <select id="fc-disc" onchange="filterByClass('tbl-disc',this)" style="padding:6px 11px;border:2px solid var(--gris2);border-radius:8px;font-size:.8rem;outline:none;"><option value="">Toutes classes</option></select>
              <button class="btn-pdf" onclick="genPDF('discipline')">📄 PDF</button>
              <button class="btn-xls" onclick="exportExcel('discipline')">📊 Excel</button>
              <button class="btn-print" onclick="printTable('discipline')">🖨️ Imprimer</button>
              <button class="btn-p" style="width:auto;padding:7px 15px;font-size:.81rem" onclick="openModal('modal-incident')">+ Incident</button>
            </div>
          </div>
          <table id="tbl-disc">
            <thead><tr><th>Élève</th><th>Classe</th><th>Date</th><th>Type</th><th>Sanction</th><th>Statut</th><th>Actions</th></tr></thead>
            <tbody id="tbody-disc"><tr><td colspan="7"><div class="empty-state"><div class="es-ic">⚠️</div><p>Aucun incident enregistré.</p></div></td></tr></tbody>
          </table>
        </div>
      </div>

      <!-- ÉDUCATEURS -->
      <div class="page" id="pg-educateurs">
        <div class="sg" style="grid-template-columns:repeat(3,1fr)">
          <div class="sc fu"><div class="sc-ic b">👥</div><div class="sc-v" id="stat-educ2">0</div><div class="sc-l">Enregistrés</div></div>
          <div class="sc fu"><div class="sc-ic g">🟢</div><div class="sc-v" id="stat-educ-p">0</div><div class="sc-l">En service</div></div>
          <div class="sc fu"><div class="sc-ic r">🔴</div><div class="sc-v" id="stat-educ-a">0</div><div class="sc-l">Absents</div></div>
        </div>
        <div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:13px;flex-wrap:wrap;gap:8px">
          <div class="st" style="flex:1;margin-bottom:0">Équipe des éducateurs</div>
          <div style="display:flex;gap:7px;flex-wrap:wrap">
            <button class="btn-print" onclick="printEduc()">🖨️ Imprimer</button>
            <button class="btn-s" onclick="openModal('modal-import-educ')">📂 CSV</button>
            <button class="btn-p" style="width:auto;padding:7px 15px;font-size:.81rem" onclick="openModal('modal-educ')">+ Ajouter</button>
          </div>
        </div>
        <div class="educ-cards fu" id="educ-grid"><div class="empty-state" style="grid-column:1/-1"><div class="es-ic">👥</div><p>Aucun éducateur.</p></div></div>
      </div>

      <!-- COMMUNICATION PARENTS -->
      <div class="page" id="pg-comm-parents">
        <div class="comm-tabs">
          <button class="ct active" onclick="switchCommTab(this,'cp-sms')">📱 SMS</button>
          <button class="ct wa-tab" onclick="switchCommTab(this,'cp-wa')">💚 WhatsApp</button>
        </div>
        <div class="two-col">
          <div>
            <!-- SMS -->
            <div class="comm-panel active" id="cp-sms">
              <div class="sms-box">
                <div class="st">Nouveau SMS aux parents</div>
                <div class="fg"><label>Destinataires</label><select onchange="addRecipient(this,'par')"><option value="">-- Sélectionner --</option><option value="Tous les parents">Tous les parents</option><option disabled>── Par classe ──</option></select></div>
                <div id="tags-par" style="display:flex;flex-wrap:wrap;gap:3px;margin-bottom:11px"></div>
                <div class="fg"><label>Message</label><textarea id="msg-par-sms" placeholder="Rédigez votre message SMS..." oninput="updPreview('msg-par-sms','prev-par-sms','cnt-par-sms')"></textarea></div>
                <div class="sms-count"><span id="cnt-par-sms">0</span>/160 caractères</div>
                <div style="margin-top:9px"><div style="font-size:.71rem;color:var(--texte-l);margin-bottom:4px;font-weight:600;text-transform:uppercase;letter-spacing:.4px">Aperçu</div><div class="sms-preview" id="prev-par-sms">Votre message ici...</div></div>
                <button class="btn-sms-send" style="margin-top:13px;width:100%;justify-content:center;padding:11px" onclick="sendMsg('parents','sms')">📱 Envoyer par SMS</button>
              </div>
            </div>
            <!-- WhatsApp -->
            <div class="comm-panel" id="cp-wa">
              <div class="sms-box" style="border-color:var(--wa)">
                <div class="st" style="color:var(--wa-dark)">Nouveau message WhatsApp aux parents</div>
                <div class="fg"><label>Destinataire (numéro)</label><input type="tel" id="wa-par-tel" placeholder="07 XX XX XX XX (avec indicatif: 225XXXXXXXX)"></div>
                <div class="fg"><label>Message</label><textarea id="msg-par-wa" placeholder="Rédigez votre message WhatsApp..." oninput="updPreview('msg-par-wa','prev-par-wa','cnt-par-wa')"></textarea></div>
                <div class="sms-count"><span id="cnt-par-wa">0</span> caractères</div>
                <div style="margin-top:9px"><div style="font-size:.71rem;color:var(--texte-l);margin-bottom:4px;font-weight:600;text-transform:uppercase;letter-spacing:.4px">Aperçu</div><div class="sms-preview" id="prev-par-wa" style="border-left:3px solid var(--wa)">Votre message ici...</div></div>
                <button class="btn-wa" style="margin-top:13px;width:100%;justify-content:center;padding:11px" onclick="sendWhatsApp('wa-par-tel','msg-par-wa','parents')">💚 Ouvrir dans WhatsApp</button>
                <p style="font-size:.72rem;color:var(--texte-l);margin-top:8px;text-align:center">Ouvre WhatsApp avec le message pré-rempli</p>
              </div>
            </div>
          </div>
          <div>
            <div class="panel">
              <div class="ph"><h3>📋 Historique communications parents</h3></div>
              <div style="padding:13px 16px" id="hist-par"><div class="empty-state"><div class="es-ic">💬</div><p>Aucun message envoyé</p></div></div>
            </div>
          </div>
        </div>
      </div>

      <!-- COMMUNICATION CHEF -->
      <div class="page" id="pg-comm-chef">
        <div class="comm-tabs">
          <button class="ct active" onclick="switchCommTab2(this,'cc-sms')">📱 SMS</button>
          <button class="ct wa-tab" onclick="switchCommTab2(this,'cc-wa')">💚 WhatsApp</button>
        </div>
        <div class="two-col">
          <div>
            <div class="comm-panel active" id="cc-sms">
              <div class="sms-box">
                <div class="st">Message SMS au Chef d'Établissement</div>
                <div class="fg"><label>Type de message</label><select id="chef-type"><option>Rapport quotidien</option><option>Signalement urgent</option><option>Demande de ressources</option><option>Note d'information</option><option>Compte rendu disciplinaire</option></select></div>
                <div class="fg"><label>Objet</label><input type="text" id="chef-objet" placeholder="Objet du message..."></div>
                <div class="fg"><label>Message</label><textarea id="msg-chef-sms" placeholder="Rédigez votre message..." oninput="updPreview('msg-chef-sms','prev-chef-sms','cnt-chef-sms')"></textarea></div>
                <div class="sms-count"><span id="cnt-chef-sms">0</span>/160 caractères</div>
                <div style="margin-top:9px"><div style="font-size:.71rem;color:var(--texte-l);margin-bottom:4px;font-weight:600;text-transform:uppercase;letter-spacing:.4px">Aperçu</div><div class="sms-preview" id="prev-chef-sms">Votre message ici...</div></div>
                <button class="btn-sms-send" style="margin-top:13px;width:100%;justify-content:center;padding:11px" onclick="sendMsg('chef','sms')">📱 Envoyer par SMS</button>
              </div>
            </div>
            <div class="comm-panel" id="cc-wa">
              <div class="sms-box" style="border-color:var(--wa)">
                <div class="st" style="color:var(--wa-dark)">WhatsApp au Chef d'Établissement</div>
                <div class="fg"><label>Numéro du Chef d'Établissement</label><input type="tel" id="wa-chef-tel" placeholder="225XXXXXXXXXX (indicatif CI)"></div>
                <div class="fg"><label>Type de message</label><select id="chef-type-wa"><option>Rapport quotidien</option><option>Signalement urgent</option><option>Demande de ressources</option><option>Note d'information</option><option>Compte rendu disciplinaire</option></select></div>
                <div class="fg"><label>Message</label><textarea id="msg-chef-wa" placeholder="Rédigez votre message WhatsApp..." oninput="updPreview('msg-chef-wa','prev-chef-wa','cnt-chef-wa')"></textarea></div>
                <div class="sms-count"><span id="cnt-chef-wa">0</span> caractères</div>
                <div style="margin-top:9px"><div style="font-size:.71rem;color:var(--texte-l);margin-bottom:4px;font-weight:600;text-transform:uppercase;letter-spacing:.4px">Aperçu</div><div class="sms-preview" id="prev-chef-wa" style="border-left:3px solid var(--wa)">Votre message ici...</div></div>
                <button class="btn-wa" style="margin-top:13px;width:100%;justify-content:center;padding:11px" onclick="sendWhatsApp('wa-chef-tel','msg-chef-wa','chef')">💚 Ouvrir dans WhatsApp</button>
              </div>
            </div>
          </div>
          <div>
            <div class="panel">
              <div class="ph"><h3>📋 Messages au Chef d'Établissement</h3></div>
              <div style="padding:13px 16px" id="hist-chef"><div class="empty-state"><div class="es-ic">🏫</div><p>Aucun message envoyé</p></div></div>
            </div>
          </div>
        </div>
      </div>

      <!-- RAPPORTS -->
      <div class="page" id="pg-rapports">
        <div class="rapport-grid fu">
          <div class="rc" onclick="genPDF('absences')"><div class="rc-ic">📄</div><div class="rc-name">Rapport absences PDF</div><div class="rc-desc">Récapitulatif mensuel par classe</div></div>
          <div class="rc" onclick="genPDF('discipline')"><div class="rc-ic">📄</div><div class="rc-name">Rapport disciplinaire PDF</div><div class="rc-desc">Incidents et sanctions</div></div>
          <div class="rc" onclick="genPDF('convocation')"><div class="rc-ic">📋</div><div class="rc-name">Convocation parent PDF</div><div class="rc-desc">Lettre de convocation officielle</div></div>
          <div class="rc" onclick="exportExcel('eleves')"><div class="rc-ic">📊</div><div class="rc-name">Élèves Excel</div><div class="rc-desc">Liste complète en .xlsx</div></div>
          <div class="rc" onclick="exportExcel('absences')"><div class="rc-ic">📊</div><div class="rc-name">Absences Excel</div><div class="rc-desc">Registre complet en .xlsx</div></div>
          <div class="rc" onclick="exportExcel('discipline')"><div class="rc-ic">📊</div><div class="rc-name">Discipline Excel</div><div class="rc-desc">Incidents en .xlsx</div></div>
          <div class="rc" onclick="printTable('absences')"><div class="rc-ic">🖨️</div><div class="rc-name">Imprimer absences</div><div class="rc-desc">Envoi direct à l'imprimante</div></div>
          <div class="rc" onclick="printTable('discipline')"><div class="rc-ic">🖨️</div><div class="rc-name">Imprimer discipline</div><div class="rc-desc">Registre disciplinaire</div></div>
          <div class="rc" onclick="printTable('eleves')"><div class="rc-ic">🖨️</div><div class="rc-name">Imprimer liste élèves</div><div class="rc-desc">Liste complète avec statuts</div></div>
        </div>
        <div class="two-col">
          <div class="bar-chart fu"><div class="st">Absences par classe</div><div id="chart-abs"><p style="color:var(--texte-l);font-size:.82rem;text-align:center;padding:18px">Aucune donnée</p></div></div>
          <div class="bar-chart fu"><div class="st">Incidents par type</div><div id="chart-inc"><p style="color:var(--texte-l);font-size:.82rem;text-align:center;padding:18px">Aucune donnée</p></div></div>
        </div>
      </div>

      <!-- PROFIL -->
      <div class="page" id="pg-profil">
        <div class="row2" style="align-items:start">
          <div>
            <div class="param-section fu">
              <h3>👤 Informations personnelles</h3>
              <div class="profil-header">
                <div class="profil-av" id="profil-av-big">IE</div>
                <div class="profil-av-info"><p id="profil-fullname">—</p><span>Inspecteur d'Éducation</span></div>
              </div>
              <div class="row2"><div class="fg"><label>Nom</label><input type="text" id="p-nom" placeholder="Nom"></div><div class="fg"><label>Prénom(s)</label><input type="text" id="p-prenom" placeholder="Prénom(s)"></div></div>
              <div class="fg"><label>Établissement</label><input type="text" id="p-etab" placeholder="Nom de l'établissement"></div>
              <div class="row2"><div class="fg"><label>Téléphone</label><input type="tel" id="p-tel" placeholder="07 XX XX XX XX"></div><div class="fg"><label>Ville / Commune</label><input type="text" id="p-ville" placeholder="Ex: Cocody"></div></div>
              <button class="btn-p" onclick="saveProfil()">💾 Enregistrer</button>
            </div>
            <div class="param-section fu">
              <h3>📂 Importer des données</h3>
              <p style="font-size:.8rem;color:var(--texte-l);margin-bottom:14px">Format CSV. Les données existantes seront fusionnées.</p>
              <div class="template-dl" style="margin-bottom:14px"><button class="btn-dl" onclick="downloadTemplate('eleves')">⬇️ Modèle élèves</button><button class="btn-dl" onclick="downloadTemplate('educateurs')">⬇️ Modèle éducateurs</button></div>
              <div style="margin-bottom:12px">
                <div style="font-size:.74rem;font-weight:600;color:var(--texte-l);text-transform:uppercase;letter-spacing:.4px;margin-bottom:7px">Élèves</div>
                <div class="import-zone" onclick="document.getElementById('f-p-e').click()"><div class="iz-ic">👨‍🎓</div><p>Importer CSV élèves</p><strong id="lbl-p-e">nom, prénom, classe, téléphone parent</strong><input type="file" id="f-p-e" accept=".csv" onchange="handleCSV(this.files[0],'eleves','lbl-p-e',null)"></div>
              </div>
              <div>
                <div style="font-size:.74rem;font-weight:600;color:var(--texte-l);text-transform:uppercase;letter-spacing:.4px;margin-bottom:7px">Éducateurs</div>
                <div class="import-zone" onclick="document.getElementById('f-p-ed').click()"><div class="iz-ic">👥</div><p>Importer CSV éducateurs</p><strong id="lbl-p-ed">nom, prénom, rôle, téléphone, zone</strong><input type="file" id="f-p-ed" accept=".csv" onchange="handleCSV(this.files[0],'educateurs','lbl-p-ed',null)"></div>
              </div>
            </div>
          </div>
          <div>
            <div class="param-section fu">
              <h3>🔐 Identifiant de connexion</h3>
              <div class="fg"><label>Identifiant actuel</label><input type="text" id="p-login-disp" disabled style="background:var(--gris);color:var(--texte-l)"></div>
              <div class="fg"><label>Nouvel identifiant</label><input type="text" id="p-new-login" placeholder="Nouveau identifiant"></div>
              <div class="fg"><label>Mot de passe (confirmation)</label><input type="password" id="p-conf-pwd" placeholder="Votre mot de passe actuel"></div>
              <button class="btn-p" onclick="changeLogin()">✓ Modifier l'identifiant</button>
            </div>
            <div class="param-section fu">
              <h3>🔑 Modifier le mot de passe</h3>
              <div class="fg"><label>Mot de passe actuel</label><input type="password" id="p-old-pwd" placeholder="••••••••"></div>
              <div class="fg"><label>Nouveau mot de passe</label><input type="password" id="p-new-pwd" placeholder="Min. 6 caractères" oninput="checkPwd('p-new-pwd','pws-change','pwh-change')"><div class="pwd-strength" id="pws-change"></div><div class="pwd-hint" id="pwh-change"></div></div>
              <div class="fg"><label>Confirmer</label><input type="password" id="p-conf-new-pwd" placeholder="Répétez"></div>
              <button class="btn-p" onclick="changePassword()">🔑 Modifier</button>
            </div>
            <div class="param-section fu">
              <h3>⚠️ Zone de danger</h3>
              <div style="display:flex;flex-direction:column;gap:9px">
                <button class="btn-danger" onclick="if(confirm('Effacer toutes les absences ?'))clearData('absences')">🗑️ Effacer les absences</button>
                <button class="btn-danger" onclick="if(confirm('Effacer tous les incidents ?'))clearData('incidents')">🗑️ Effacer les incidents</button>
                <button class="btn-danger" onclick="if(confirm('Réinitialiser toute l\'application ?'))resetApp()">🔄 Réinitialiser l'application</button>
              </div>
            </div>
          </div>
        </div>
      </div>

    </div><!-- end content -->
  </main>
</div>

<!-- ===== MODALS ===== -->
<div class="modal-bg" id="modal-eleve">
  <div class="modal"><div class="modal-head"><h2>👨‍🎓 Nouvel élève</h2><button class="btn-close" onclick="closeModal('modal-eleve')">✕</button></div>
  <div class="modal-body">
    <div class="row2"><div class="fg"><label>Nom</label><input type="text" id="e-nom" placeholder="Nom"></div><div class="fg"><label>Prénom(s)</label><input type="text" id="e-prenom" placeholder="Prénom(s)"></div></div>
    <div class="row2"><div class="fg"><label>Date de naissance</label><input type="date" id="e-dob"></div><div class="fg"><label>Sexe</label><select id="e-sexe"><option>Masculin</option><option>Féminin</option></select></div></div>
    <div class="row2"><div class="fg"><label>Classe</label><select id="e-classe"><option value="">-- Sélectionner --</option></select></div><div class="fg"><label>Matricule</label><input type="text" id="e-mat" placeholder="Optionnel"></div></div>
    <div class="fg"><label>Parent / Tuteur</label><input type="text" id="e-parent" placeholder="Nom complet"></div>
    <div class="row2"><div class="fg"><label>Tél. parent 1</label><input type="tel" id="e-tel" placeholder="07 XX XX XX XX"></div><div class="fg"><label>Tél. parent 2</label><input type="tel" id="e-tel2" placeholder="Optionnel"></div></div>
    <div class="fg"><label>Adresse</label><input type="text" id="e-adr" placeholder="Quartier, commune..."></div>
  </div>
  <div class="modal-foot"><button class="btn-s" onclick="closeModal('modal-eleve')">Annuler</button><button class="btn-p" style="width:auto;padding:9px 20px" onclick="saveEleve()">Enregistrer</button></div></div>
</div>

<div class="modal-bg" id="modal-absence">
  <div class="modal"><div class="modal-head"><h2>📅 Saisir une absence</h2><button class="btn-close" onclick="closeModal('modal-absence')">✕</button></div>
  <div class="modal-body">
    <div class="fg"><label>Élève</label><select id="a-eleve"><option value="">-- Sélectionner --</option></select></div>
    <div class="row2"><div class="fg"><label>Date</label><input type="date" id="a-date"></div><div class="fg"><label>Type</label><select id="a-type"><option>Absence</option><option>Retard</option><option>Absence répétée</option></select></div></div>
    <div class="fg"><label>Motif</label><select id="a-motif"><option>Non justifiée</option><option>Maladie</option><option>Problème familial</option><option>Transport</option><option>Autre</option></select></div>
    <div class="fg"><label>Observations</label><textarea id="a-obs" placeholder="Notes..."></textarea></div>
    <div class="fg"><label>Notifier le parent via</label><select id="a-notif"><option value="sms">SMS uniquement</option><option value="wa">WhatsApp uniquement</option><option value="both">SMS + WhatsApp</option><option value="non">Ne pas notifier</option></select></div>
  </div>
  <div class="modal-foot"><button class="btn-s" onclick="closeModal('modal-absence')">Annuler</button><button class="btn-p" style="width:auto;padding:9px 20px" onclick="saveAbsence()">Enregistrer</button></div></div>
</div>

<div class="modal-bg" id="modal-incident">
  <div class="modal"><div class="modal-head"><h2>⚠️ Nouvel incident disciplinaire</h2><button class="btn-close" onclick="closeModal('modal-incident')">✕</button></div>
  <div class="modal-body">
    <div class="fg"><label>Élève</label><select id="i-eleve"><option value="">-- Sélectionner --</option></select></div>
    <div class="row2"><div class="fg"><label>Date</label><input type="date" id="i-date"></div><div class="fg"><label>Type</label><select id="i-type"><option>Bagarre</option><option>Insolence</option><option>Triche</option><option>Retards répétés</option><option>Vandalisme</option><option>Fugue</option><option>Autre</option></select></div></div>
    <div class="fg"><label>Description</label><textarea id="i-desc" placeholder="Décrivez l'incident..."></textarea></div>
    <div class="fg"><label>Sanction</label><select id="i-sanction"><option>Avertissement verbal</option><option>Avertissement écrit</option><option>Convocation des parents</option><option>Renvoi temporaire (3 jours)</option><option>Renvoi temporaire (1 semaine)</option><option>Conseil de discipline</option></select></div>
    <div class="fg"><label>Éducateur témoin</label><select id="i-educ"><option value="">Aucun</option></select></div>
  </div>
  <div class="modal-foot"><button class="btn-s" onclick="closeModal('modal-incident')">Annuler</button><button class="btn-p" style="width:auto;padding:9px 20px" onclick="saveIncident()">Enregistrer</button></div></div>
</div>

<div class="modal-bg" id="modal-educ">
  <div class="modal"><div class="modal-head"><h2>👥 Ajouter un éducateur</h2><button class="btn-close" onclick="closeModal('modal-educ')">✕</button></div>
  <div class="modal-body">
    <div class="row2"><div class="fg"><label>Nom</label><input type="text" id="ed-nom" placeholder="Nom"></div><div class="fg"><label>Prénom(s)</label><input type="text" id="ed-prenom" placeholder="Prénom(s)"></div></div>
    <div class="row2"><div class="fg"><label>Téléphone</label><input type="tel" id="ed-tel" placeholder="07 XX XX XX XX"></div><div class="fg"><label>Rôle</label><select id="ed-role"><option>Éducateur</option><option>Éducatrice</option><option>Éducateur principal</option><option>Éducatrice principale</option></select></div></div>
    <div class="fg"><label>Zone d'affectation</label><input type="text" id="ed-zone" placeholder="Ex: Cour principale..."></div>
    <div class="row2"><div class="fg"><label>Heure début</label><input type="time" id="ed-hdeb" value="07:30"></div><div class="fg"><label>Heure fin</label><input type="time" id="ed-hfin" value="16:30"></div></div>
    <div class="fg"><label>Statut</label><select id="ed-statut"><option>En service</option><option>Absent</option><option>Pause</option></select></div>
  </div>
  <div class="modal-foot"><button class="btn-s" onclick="closeModal('modal-educ')">Annuler</button><button class="btn-p" style="width:auto;padding:9px 20px" onclick="saveEduc()">Enregistrer</button></div></div>
</div>

<div class="modal-bg" id="modal-import-eleves">
  <div class="modal"><div class="modal-head"><h2>📂 Importer les élèves</h2><button class="btn-close" onclick="closeModal('modal-import-eleves')">✕</button></div>
  <div class="modal-body">
    <p style="font-size:.82rem;color:var(--texte-l);margin-bottom:12px">Colonnes CSV : <strong>nom, prénom, classe, telephone_parent, date_naissance</strong></p>
    <div class="template-dl" style="margin-bottom:13px"><button class="btn-dl" onclick="downloadTemplate('eleves')">⬇️ Télécharger le modèle</button></div>
    <div class="import-zone" onclick="document.getElementById('f-m-e').click()"><div class="iz-ic">📄</div><p>Cliquer ou glisser le fichier CSV</p><strong id="lbl-m-e">Format accepté : .csv</strong><input type="file" id="f-m-e" accept=".csv" onchange="handleCSV(this.files[0],'eleves','lbl-m-e','prev-m-e')"></div>
    <div id="prev-m-e" class="import-preview" style="display:none"></div>
  </div>
  <div class="modal-foot"><button class="btn-s" onclick="closeModal('modal-import-eleves')">Fermer</button></div></div>
</div>

<div class="modal-bg" id="modal-import-educ">
  <div class="modal"><div class="modal-head"><h2>📂 Importer les éducateurs</h2><button class="btn-close" onclick="closeModal('modal-import-educ')">✕</button></div>
  <div class="modal-body">
    <p style="font-size:.82rem;color:var(--texte-l);margin-bottom:12px">Colonnes CSV : <strong>nom, prénom, rôle, téléphone, zone</strong></p>
    <div class="template-dl" style="margin-bottom:13px"><button class="btn-dl" onclick="downloadTemplate('educateurs')">⬇️ Télécharger le modèle</button></div>
    <div class="import-zone" onclick="document.getElementById('f-m-ed').click()"><div class="iz-ic">📄</div><p>Cliquer ou glisser le fichier CSV</p><strong id="lbl-m-ed">Format accepté : .csv</strong><input type="file" id="f-m-ed" accept=".csv" onchange="handleCSV(this.files[0],'educateurs','lbl-m-ed','prev-m-ed')"></div>
    <div id="prev-m-ed" class="import-preview" style="display:none"></div>
  </div>
  <div class="modal-foot"><button class="btn-s" onclick="closeModal('modal-import-educ')">Fermer</button></div></div>
</div>

<!-- Zone d'impression -->
<div id="print-area"></div>
<div class="toast" id="toast"></div>

<script>
// ===== STORAGE =====
const S={get:k=>{try{return JSON.parse(localStorage.getItem(k));}catch(e){return null;}},set:(k,v)=>localStorage.setItem(k,JSON.stringify(v)),del:k=>localStorage.removeItem(k)};

// ===== DB =====
let DB={profil:null,eleves:[],educateurs:[],absences:[],incidents:[],msgs_par:[],msgs_chef:[],classes:[]};

const CLASSES=['6ème A','6ème B','5ème A','5ème B','4ème A','4ème B','3ème A','3ème B','3ème C','2nde A','2nde B','1ère C','1ère D','Tle A','Tle D'];
const EDUC_COLS=['background:var(--vert-p);color:var(--vert)','background:#E3F2FD;color:var(--bleu)','background:#FFF3E0;color:var(--orange)','background:#F3E5F5;color:var(--violet)','background:#FFEBEE;color:var(--rouge)','background:#E0F2F1;color:var(--cyan)'];

// ===== INIT =====
function init(){
  const p=S.get('ie_profil');
  if(!p){document.getElementById('pg-setup').style.display='flex';}
  else{
    DB.profil=p;DB.eleves=S.get('ie_eleves')||[];DB.educateurs=S.get('ie_educateurs')||[];
    DB.absences=S.get('ie_absences')||[];DB.incidents=S.get('ie_incidents')||[];
    DB.msgs_par=S.get('ie_msgs_par')||[];DB.msgs_chef=S.get('ie_msgs_chef')||[];
    DB.classes=getClasses();showLogin();
  }
}

function getClasses(){return[...new Set([...CLASSES,...DB.eleves.map(e=>e.classe).filter(Boolean)])].sort();}
function ini(e){return((e.prenom||'?')[0]+(e.nom||'?')[0]).toUpperCase();}
function fmtDate(){return new Date().toLocaleDateString('fr-FR');}
function fmtHeure(){return new Date().toLocaleTimeString('fr-FR',{hour:'2-digit',minute:'2-digit'});}

// ===== SETUP =====
let sD={};
function setupStep2(){
  const nom=document.getElementById('s-nom').value.trim(),prenom=document.getElementById('s-prenom').value.trim(),etab=document.getElementById('s-etab').value.trim();
  if(!nom||!prenom||!etab){toast('Remplissez tous les champs obligatoires.','err');return;}
  sD={nom,prenom,etab,tel:document.getElementById('s-tel').value.trim(),ville:document.getElementById('s-ville').value.trim()};
  showSetupStep(2);
}
function setupStep3(){
  const login=document.getElementById('s-login').value.trim(),p1=document.getElementById('s-pwd1').value,p2=document.getElementById('s-pwd2').value;
  if(!login){toast('Saisissez un identifiant.','err');return;}
  if(p1.length<6){toast('Mot de passe : minimum 6 caractères.','err');return;}
  if(p1!==p2){toast('Les mots de passe ne correspondent pas.','err');return;}
  sD.login=login;sD.pwd=p1;showSetupStep(3);
}
function showSetupStep(n){
  document.querySelectorAll('.setup-step').forEach((s,i)=>s.classList.toggle('active',i===n-1));
  document.querySelectorAll('.sp').forEach((s,i)=>s.classList.toggle('done',i<n));
}
function finishSetup(){
  S.set('ie_profil',{nom:sD.nom,prenom:sD.prenom,etab:sD.etab,tel:sD.tel||'',ville:sD.ville||'',login:sD.login,pwd:sD.pwd});
  S.set('ie_eleves',DB.eleves);S.set('ie_educateurs',DB.educateurs);
  DB.profil=S.get('ie_profil');DB.classes=getClasses();
  document.getElementById('pg-setup').style.display='none';showLogin();
  toast('✅ Configuration terminée ! Bienvenue sur Insp. Educ.');
}

// ===== LOGIN =====
function showLogin(){
  const p=DB.profil,init=(p.prenom[0]+p.nom[0]).toUpperCase();
  document.getElementById('login-av').textContent=init;
  document.getElementById('login-fullname').textContent=p.prenom+' '+p.nom;
  document.getElementById('login-etab').textContent=p.etab;
  document.getElementById('pg-login').style.display='flex';
}
function doLogin(){
  const l=document.getElementById('inp-login').value.trim(),p=document.getElementById('inp-pwd').value;
  const err=document.getElementById('login-err');
  if(l===DB.profil.login&&p===DB.profil.pwd){err.style.display='none';document.getElementById('pg-login').style.display='none';document.getElementById('app').style.display='block';loadApp();}
  else{err.style.display='block';}
}
function doLogout(){document.getElementById('app').style.display='none';document.getElementById('inp-pwd').value='';document.getElementById('login-err').style.display='none';document.getElementById('pg-login').style.display='flex';}

// ===== LOAD APP =====
function loadApp(){
  const p=DB.profil,it=(p.prenom[0]+p.nom[0]).toUpperCase();
  ['sb-av','top-av','profil-av-big'].forEach(id=>{const el=document.getElementById(id);if(el)el.textContent=it;});
  document.getElementById('sb-name').textContent=p.prenom+' '+p.nom;
  document.getElementById('sb-etab').textContent=p.etab;
  document.getElementById('tb-sub').textContent=new Date().toLocaleDateString('fr-FR',{weekday:'long',year:'numeric',month:'long',day:'numeric'})+' · '+p.etab;
  document.getElementById('profil-fullname').textContent=p.prenom+' '+p.nom;
  ['p-nom','p-prenom','p-etab','p-tel','p-ville'].forEach(id=>{const el=document.getElementById(id);if(el)el.value=p[id.replace('p-','')]||'';});
  document.getElementById('p-login-disp').value=p.login;
  DB.classes=getClasses();
  updateAllSelects();renderAll();nav('dashboard');
}

// ===== NAV =====
const TITLES={dashboard:'Tableau de bord',eleves:'Gestion des élèves',absences:'Absences & Retards',discipline:'Discipline',educateurs:'Gestion des éducateurs','comm-parents':'Communication — Parents','comm-chef':'Communication — Chef d\'Établissement',rapports:'Rapports & Statistiques',profil:'Mon profil & Paramètres'};
function nav(id){
  document.querySelectorAll('.page').forEach(p=>p.classList.remove('active'));
  const pg=document.getElementById('pg-'+id);if(pg)pg.classList.add('active');
  document.querySelectorAll('.ni').forEach(n=>n.classList.remove('active'));
  document.querySelectorAll('.ni').forEach(n=>{if(n.getAttribute('onclick')&&n.getAttribute('onclick').includes("'"+id+"'"))n.classList.add('active');});
  document.getElementById('tb-title').textContent=TITLES[id]||id;
  if(id==='rapports')renderCharts();
  window.scrollTo(0,0);
}

// ===== SELECTS =====
function updateAllSelects(){
  DB.classes=getClasses();
  // Classe filters + e-classe
  ['fc-eleve','fc-abs','fc-disc','e-classe'].forEach(id=>{
    const sel=document.getElementById(id);if(!sel)return;
    const isF=id.startsWith('fc'),cur=sel.value;
    sel.innerHTML=isF?'<option value="">Toutes les classes</option>':'<option value="">-- Sélectionner --</option>';
    DB.classes.forEach(c=>{const o=document.createElement('option');o.value=c;o.textContent=c;sel.appendChild(o);});
    sel.value=cur;
  });
  // Élève selects
  ['a-eleve','i-eleve'].forEach(id=>{
    const sel=document.getElementById(id);if(!sel)return;
    sel.innerHTML='<option value="">-- Sélectionner un élève --</option>';
    DB.eleves.forEach((e,i)=>{const o=document.createElement('option');o.value=i;o.textContent=e.prenom+' '+e.nom+(e.classe?' — '+e.classe:'');sel.appendChild(o);});
  });
  // Éducateur in incident
  const ied=document.getElementById('i-educ');if(ied){
    ied.innerHTML='<option value="">Aucun</option>';
    DB.educateurs.forEach((ed,i)=>{const o=document.createElement('option');o.value=i;o.textContent=ed.prenom+' '+ed.nom;ied.appendChild(o);});
  }
  // SMS parents classes
  const parSel=document.querySelector('#pg-comm-parents select');
  if(parSel){
    while(parSel.options.length>3)parSel.remove(3);
    DB.classes.forEach(c=>{const o=document.createElement('option');o.value='Parents '+c;o.textContent='Parents '+c;parSel.appendChild(o);});
  }
}

function renderAll(){renderEleves();renderAbsences();renderIncidents();renderEducateurs();renderDashboard();renderHistPar();renderHistChef();checkAlertes();}

// ===== ALERTES =====
function checkAlertes(){
  const alerts=[];
  // Élèves avec 5+ absences
  DB.eleves.forEach((e,i)=>{
    const cnt=DB.absences.filter(a=>a.eleveIdx==i).length;
    if(cnt>=5)alerts.push({msg:`${e.prenom} ${e.nom} (${e.classe||'?'}) — ${cnt} absences`,type:'abs'});
  });
  const zone=document.getElementById('alerte-zone');
  if(alerts.length){
    document.getElementById('alerte-dot').style.display='block';
    zone.innerHTML=alerts.slice(0,3).map(a=>`<div class="alert-banner"><span class="ab-ic">🚨</span><p>Alerte : ${a.msg}</p><span>Cliquer pour voir</span></div>`).join('');
    zone.querySelectorAll('.alert-banner').forEach(b=>b.addEventListener('click',()=>nav('absences')));
  } else {
    document.getElementById('alerte-dot').style.display='none';
    zone.innerHTML='';
  }
}

// ===== ÉLÈVES =====
function renderEleves(){
  const tbody=document.getElementById('tbody-eleves');
  if(!DB.eleves.length){tbody.innerHTML='<tr><td colspan="6"><div class="empty-state"><div class="es-ic">👨‍🎓</div><p>Aucun élève.</p></div></td></tr>';return;}
  tbody.innerHTML=DB.eleves.map((e,i)=>{
    const absCnt=DB.absences.filter(a=>a.eleveIdx==i).length;
    const incCnt=DB.incidents.filter(inc=>inc.eleveIdx==i).length;
    const it=ini(e);
    let stat=incCnt>0?'<span class="badge b-red">Disciplinaire</span>':absCnt>=5?'<span class="badge b-red">Alerte</span>':absCnt>=2?'<span class="badge b-orange">Surveillance</span>':'<span class="badge b-green">Normal</span>';
    let ab=absCnt===0?'<span class="badge b-green">0</span>':absCnt>=5?`<span class="badge b-red">${absCnt}</span>`:`<span class="badge b-orange">${absCnt}</span>`;
    return`<tr><td><div class="flex-cell"><div class="av" style="width:29px;height:29px;font-size:.68rem">${it}</div><div><div class="td-name">${e.prenom} ${e.nom}</div><div class="td-sub">${e.dob||''}</div></div></div></td><td>${e.classe||'—'}</td><td>${e.tel||'—'}</td><td>${ab}</td><td>${stat}</td><td><button class="btn-act red" onclick="delEleve(${i})">🗑️</button></td></tr>`;
  }).join('');
}
function saveEleve(){
  const nom=document.getElementById('e-nom').value.trim(),prenom=document.getElementById('e-prenom').value.trim();
  if(!nom||!prenom){toast('Nom et prénom obligatoires.','err');return;}
  DB.eleves.push({nom,prenom,dob:document.getElementById('e-dob').value,sexe:document.getElementById('e-sexe').value,classe:document.getElementById('e-classe').value,matricule:document.getElementById('e-mat').value,parent:document.getElementById('e-parent').value,tel:document.getElementById('e-tel').value,tel2:document.getElementById('e-tel2').value,adresse:document.getElementById('e-adr').value});
  S.set('ie_eleves',DB.eleves);DB.classes=getClasses();updateAllSelects();renderEleves();renderDashboard();checkAlertes();closeModal('modal-eleve');toast('✅ Élève ajouté !');
  ['e-nom','e-prenom','e-dob','e-mat','e-parent','e-tel','e-tel2','e-adr'].forEach(id=>document.getElementById(id).value='');
}
function delEleve(i){if(!confirm('Supprimer cet élève ?'))return;DB.eleves.splice(i,1);S.set('ie_eleves',DB.eleves);DB.classes=getClasses();updateAllSelects();renderEleves();renderDashboard();checkAlertes();toast('Élève supprimé.');}

// ===== ABSENCES =====
function renderAbsences(){
  const tbody=document.getElementById('tbody-abs');
  if(!DB.absences.length){tbody.innerHTML='<tr><td colspan="7"><div class="empty-state"><div class="es-ic">📅</div><p>Aucune absence.</p></div></td></tr>';}
  else tbody.innerHTML=DB.absences.map((a,i)=>{
    const e=DB.eleves[a.eleveIdx]||{};
    const tb=a.type==='Retard'?'<span class="badge b-blue">Retard</span>':a.type==='Absence répétée'?'<span class="badge b-red">Répétée</span>':'<span class="badge b-orange">Absence</span>';
    const nb=a.notif==='non'?'<span class="badge b-gray">Non notifié</span>':a.notif==='wa'?'<span class="badge b-wa">WhatsApp</span>':a.notif==='both'?'<span class="badge b-green">SMS+WA</span>':'<span class="badge b-blue">SMS</span>';
    return`<tr><td><div class="td-name">${e.prenom||'?'} ${e.nom||'?'}</div><div class="td-sub">${e.classe||''}</div></td><td>${e.classe||'—'}</td><td>${a.date||'—'}</td><td>${tb}</td><td>${a.motif||'—'}</td><td>${nb}</td><td><button class="btn-act red" onclick="delAbs(${i})">🗑️</button></td></tr>`;
  }).join('');
  document.getElementById('cnt-abs-total').textContent=DB.absences.filter(a=>a.type!=='Retard').length;
  document.getElementById('cnt-ret-total').textContent=DB.absences.filter(a=>a.type==='Retard').length;
  document.getElementById('cnt-sms-abs').textContent=DB.absences.filter(a=>a.notif&&a.notif!=='non').length;
  document.getElementById('nb-abs').textContent=DB.absences.length;
}
function saveAbsence(){
  const ei=document.getElementById('a-eleve').value,dt=document.getElementById('a-date').value;
  if(ei===''||!dt){toast('Élève et date obligatoires.','err');return;}
  const notif=document.getElementById('a-notif').value;
  DB.absences.push({eleveIdx:parseInt(ei),date:dt,type:document.getElementById('a-type').value,motif:document.getElementById('a-motif').value,obs:document.getElementById('a-obs').value,notif});
  S.set('ie_absences',DB.absences);renderAbsences();renderDashboard();checkAlertes();closeModal('modal-absence');
  const nm={'sms':'SMS envoyé au parent','wa':'Message WhatsApp préparé','both':'SMS + WhatsApp envoyés','non':'Absence enregistrée sans notification'};
  toast('✅ Absence enregistrée. '+(nm[notif]||''));
  document.getElementById('a-date').value='';document.getElementById('a-obs').value='';
}
function delAbs(i){DB.absences.splice(i,1);S.set('ie_absences',DB.absences);renderAbsences();renderDashboard();checkAlertes();toast('Absence supprimée.');}

// ===== INCIDENTS =====
function renderIncidents(){
  const tbody=document.getElementById('tbody-disc');
  if(!DB.incidents.length){tbody.innerHTML='<tr><td colspan="7"><div class="empty-state"><div class="es-ic">⚠️</div><p>Aucun incident.</p></div></td></tr>';}
  else tbody.innerHTML=DB.incidents.map((inc,i)=>{
    const e=DB.eleves[inc.eleveIdx]||{};
    const sb=inc.statut==='Résolu'?'<span class="badge b-green">Résolu</span>':inc.statut==='Urgent'?'<span class="badge b-red">Urgent</span>':'<span class="badge b-orange">En cours</span>';
    return`<tr><td><div class="td-name">${e.prenom||'?'} ${e.nom||'?'}</div></td><td>${e.classe||'—'}</td><td>${inc.date||'—'}</td><td>${inc.type||'—'}</td><td>${inc.sanction||'—'}</td><td>${sb}</td><td><button class="btn-act" onclick="resolveInc(${i})">✅</button><button class="btn-act" onclick="genConvocation(${i})">📋</button><button class="btn-act red" onclick="delInc(${i})">🗑️</button></td></tr>`;
  }).join('');
  const ec=DB.incidents.filter(i=>i.statut!=='Résolu').length,er=DB.incidents.filter(i=>i.statut==='Résolu').length;
  document.getElementById('cnt-inc-cours').textContent=ec;document.getElementById('cnt-inc-total').textContent=DB.incidents.length;document.getElementById('cnt-inc-res').textContent=er;document.getElementById('nb-disc').textContent=ec;
}
function saveIncident(){
  const ei=document.getElementById('i-eleve').value,dt=document.getElementById('i-date').value;
  if(ei===''||!dt){toast('Élève et date obligatoires.','err');return;}
  DB.incidents.push({eleveIdx:parseInt(ei),date:dt,type:document.getElementById('i-type').value,desc:document.getElementById('i-desc').value,sanction:document.getElementById('i-sanction').value,educIdx:document.getElementById('i-educ').value,statut:'En cours'});
  S.set('ie_incidents',DB.incidents);renderIncidents();renderDashboard();closeModal('modal-incident');toast('✅ Incident enregistré.');
  document.getElementById('i-date').value='';document.getElementById('i-desc').value='';
}
function resolveInc(i){DB.incidents[i].statut='Résolu';S.set('ie_incidents',DB.incidents);renderIncidents();renderDashboard();toast('✅ Incident résolu.');}
function delInc(i){DB.incidents.splice(i,1);S.set('ie_incidents',DB.incidents);renderIncidents();renderDashboard();toast('Incident supprimé.');}

// ===== ÉDUCATEURS =====
function renderEducateurs(){
  const g=document.getElementById('educ-grid');
  const ep=DB.educateurs.filter(e=>e.statut==='En service').length,ea=DB.educateurs.filter(e=>e.statut==='Absent').length;
  document.getElementById('stat-educ2').textContent=DB.educateurs.length;document.getElementById('stat-educ-p').textContent=ep;document.getElementById('stat-educ-a').textContent=ea;
  if(!DB.educateurs.length){g.innerHTML='<div class="empty-state" style="grid-column:1/-1"><div class="es-ic">👥</div><p>Aucun éducateur.</p></div>';return;}
  g.innerHTML=DB.educateurs.map((ed,i)=>{
    const it=ini(ed),col=EDUC_COLS[i%EDUC_COLS.length];
    const sb=ed.statut==='En service'?'<span class="badge b-green">En service</span>':ed.statut==='Absent'?'<span class="badge b-red">Absent</span>':'<span class="badge b-blue">Pause</span>';
    const inc=DB.incidents.filter(inc=>inc.educIdx==i).length;
    return`<div class="ec"><div class="ec-av" style="${col}">${it}</div><div class="ec-name">${ed.prenom} ${ed.nom}</div><div class="ec-role">${ed.role||'Éducateur'}</div><div style="margin-bottom:9px">${sb}</div><div class="ec-info"><div class="ec-stat"><strong>${ed.zone||'—'}</strong><span>Zone</span></div><div class="ec-stat"><strong>${ed.hdeb||'—'}</strong><span>Début</span></div><div class="ec-stat"><strong>${inc}</strong><span>Incidents</span></div></div><button class="btn-act red" style="margin-top:9px;width:100%" onclick="delEduc(${i})">🗑️ Supprimer</button></div>`;
  }).join('');
}
function saveEduc(){
  const nom=document.getElementById('ed-nom').value.trim(),prenom=document.getElementById('ed-prenom').value.trim();
  if(!nom||!prenom){toast('Nom et prénom obligatoires.','err');return;}
  DB.educateurs.push({nom,prenom,tel:document.getElementById('ed-tel').value,role:document.getElementById('ed-role').value,zone:document.getElementById('ed-zone').value,hdeb:document.getElementById('ed-hdeb').value,hfin:document.getElementById('ed-hfin').value,statut:document.getElementById('ed-statut').value});
  S.set('ie_educateurs',DB.educateurs);renderEducateurs();updateAllSelects();renderDashboard();closeModal('modal-educ');toast('✅ Éducateur ajouté !');
}
function delEduc(i){if(!confirm('Supprimer ?'))return;DB.educateurs.splice(i,1);S.set('ie_educateurs',DB.educateurs);renderEducateurs();updateAllSelects();toast('Éducateur supprimé.');}

// ===== DASHBOARD =====
function renderDashboard(){
  document.getElementById('stat-eleves').textContent=DB.eleves.length;
  document.getElementById('stat-abs').textContent=DB.absences.length;
  const ec=DB.incidents.filter(i=>i.statut!=='Résolu').length;
  document.getElementById('stat-inc').textContent=ec;
  document.getElementById('stat-educ').textContent=DB.educateurs.length;
  document.getElementById('stat-classes-txt').textContent=DB.classes.length+' classe(s)';
  document.getElementById('stat-abs-txt').textContent=DB.absences.filter(a=>a.type==='Retard').length+' retard(s)';
  document.getElementById('stat-inc-txt').textContent=ec+' non résolu(s)';
  document.getElementById('stat-educ-txt').textContent=DB.educateurs.filter(e=>e.statut==='En service').length+' en service';
  // Listes
  const ad=document.getElementById('dash-abs-list');
  ad.innerHTML=!DB.absences.length?'<div class="empty-state"><div class="es-ic">📅</div><p>Aucune absence</p></div>':DB.absences.slice(-4).reverse().map(a=>{const e=DB.eleves[a.eleveIdx]||{};const it=ini(e);const b=a.type==='Retard'?'b-blue':a.notif&&a.notif!=='non'?'b-green':'b-orange';const l=a.type==='Retard'?'Retard':a.notif&&a.notif!=='non'?'Notifié':'Non justifié';return`<div class="li"><div class="av" style="width:28px;height:28px;font-size:.66rem">${it}</div><div class="li-info"><div class="li-name">${e.prenom||'?'} ${e.nom||'?'}</div><div class="li-sub">${e.classe||''} · ${a.date||''}</div></div><span class="badge ${b}">${l}</span></div>`;}).join('');
  const dd=document.getElementById('dash-disc-list');
  dd.innerHTML=!DB.incidents.length?'<div class="empty-state"><div class="es-ic">⚠️</div><p>Aucun incident</p></div>':DB.incidents.slice(-4).reverse().map(inc=>{const e=DB.eleves[inc.eleveIdx]||{};const it=ini(e);const b=inc.statut==='Résolu'?'b-green':'b-red';return`<div class="li"><div class="av" style="width:28px;height:28px;font-size:.66rem;background:#FFEBEE;color:var(--rouge)">${it}</div><div class="li-info"><div class="li-name">${e.prenom||'?'} ${e.nom||'?'}</div><div class="li-sub">${e.classe||''} · ${inc.type||''}</div></div><span class="badge ${b}">${inc.statut||'En cours'}</span></div>`;}).join('');
}

// ===== CHARTS =====
function renderCharts(){
  const ac=document.getElementById('chart-abs'),ic=document.getElementById('chart-inc');
  const cl={};DB.absences.forEach(a=>{const c=(DB.eleves[a.eleveIdx]||{}).classe||'?';cl[c]=(cl[c]||0)+1;});
  if(!Object.keys(cl).length){ac.innerHTML='<p style="color:var(--texte-l);font-size:.82rem;text-align:center;padding:18px">Aucune donnée</p>';}
  else{const mx=Math.max(...Object.values(cl));ac.innerHTML=Object.entries(cl).sort((a,b)=>b[1]-a[1]).map(([c,n])=>`<div class="bar-row"><div class="bar-label">${c}</div><div class="bar-track"><div class="bar-fill" style="width:${Math.round(n/mx*100)}%;background:var(--orange)"></div></div><div class="bar-val" style="color:var(--orange)">${n}</div></div>`).join('');}
  const tc={};DB.incidents.forEach(i=>{tc[i.type]=(tc[i.type]||0)+1;});
  if(!Object.keys(tc).length){ic.innerHTML='<p style="color:var(--texte-l);font-size:.82rem;text-align:center;padding:18px">Aucune donnée</p>';}
  else{const mx=Math.max(...Object.values(tc));ic.innerHTML=Object.entries(tc).sort((a,b)=>b[1]-a[1]).map(([t,n])=>`<div class="bar-row"><div class="bar-label">${t}</div><div class="bar-track"><div class="bar-fill" style="width:${Math.round(n/mx*100)}%;background:var(--rouge)"></div></div><div class="bar-val" style="color:var(--rouge)">${n}</div></div>`).join('');}
}

// ===== COMMUNICATION =====
function updPreview(iId,pId,cId){const v=document.getElementById(iId).value;document.getElementById(pId).textContent=v||'Votre message ici...';document.getElementById(cId).textContent=v.length;}
function addRecipient(sel,type){
  if(!sel.value)return;
  const c=document.getElementById('tags-'+type);
  if([...c.querySelectorAll('.rtag')].some(t=>t.dataset.v===sel.value)){sel.value='';return;}
  const t=document.createElement('span');t.className='rtag';t.dataset.v=sel.value;
  t.innerHTML=sel.value+'<button onclick="this.parentElement.remove()">×</button>';
  c.appendChild(t);sel.value='';
}
function switchCommTab(btn,panelId){
  document.querySelectorAll('#pg-comm-parents .ct').forEach(b=>b.classList.remove('active'));
  document.querySelectorAll('#pg-comm-parents .comm-panel').forEach(p=>p.classList.remove('active'));
  btn.classList.add('active');document.getElementById(panelId).classList.add('active');
}
function switchCommTab2(btn,panelId){
  document.querySelectorAll('#pg-comm-chef .ct').forEach(b=>b.classList.remove('active'));
  document.querySelectorAll('#pg-comm-chef .comm-panel').forEach(p=>p.classList.remove('active'));
  btn.classList.add('active');document.getElementById(panelId).classList.add('active');
}

function sendMsg(dest,type){
  let msgId,destStr,tagsId;
  if(dest==='parents'){msgId='msg-par-sms';tagsId='tags-par';}else{msgId='msg-chef-sms';}
  const msg=document.getElementById(msgId).value.trim();
  if(!msg){toast('Saisissez un message.','err');return;}
  if(dest==='parents'){
    const tags=[...document.getElementById(tagsId).querySelectorAll('.rtag')];
    if(!tags.length){toast('Sélectionnez au moins un destinataire.','err');return;}
    destStr=tags.map(t=>t.dataset.v).join(', ');
    document.getElementById(tagsId).innerHTML='';
  }else{
    const ob=document.getElementById('chef-objet').value;
    const tp=document.getElementById('chef-type').value;
    destStr=tp+(ob?' · '+ob:'');
  }
  const entry={dest:destStr,msg,date:fmtDate(),heure:fmtHeure(),canal:'SMS'};
  if(dest==='parents'){DB.msgs_par.unshift(entry);S.set('ie_msgs_par',DB.msgs_par);renderHistPar();}
  else{DB.msgs_chef.unshift(entry);S.set('ie_msgs_chef',DB.msgs_chef);renderHistChef();}
  document.getElementById(msgId).value='';
  const pId=dest==='parents'?'prev-par-sms':'prev-chef-sms',cId=dest==='parents'?'cnt-par-sms':'cnt-chef-sms';
  document.getElementById(pId).textContent='Votre message ici...';document.getElementById(cId).textContent='0';
  if(dest==='chef'){document.getElementById('chef-objet').value='';}
  toast('📱 SMS envoyé avec succès !');
}

function sendWhatsApp(telId,msgId,dest){
  const tel=document.getElementById(telId).value.trim().replace(/\s/g,'');
  const msg=document.getElementById(msgId).value.trim();
  if(!tel){toast('Saisissez un numéro de téléphone.','err');return;}
  if(!msg){toast('Saisissez un message.','err');return;}
  // Format numéro CI: enlever le 0 initial et ajouter 225
  let num=tel.replace(/^\+/,'');
  if(num.startsWith('0')&&num.length===10)num='225'+num.substring(1);
  else if(!num.startsWith('225'))num='225'+num;
  const url=`https://wa.me/${num}?text=${encodeURIComponent(msg)}`;
  // Enregistrer dans historique
  const tp=dest==='chef'?document.getElementById('chef-type-wa').value:'Parents';
  const entry={dest:dest==='chef'?tp:'Parent ('+tel+')',msg,date:fmtDate(),heure:fmtHeure(),canal:'WhatsApp'};
  if(dest==='parents'){DB.msgs_par.unshift(entry);S.set('ie_msgs_par',DB.msgs_par);renderHistPar();}
  else{DB.msgs_chef.unshift(entry);S.set('ie_msgs_chef',DB.msgs_chef);renderHistChef();}
  document.getElementById(msgId).value='';
  window.open(url,'_blank');
  toast('💚 Ouverture de WhatsApp...','wa');
}

function renderHistPar(){
  const d=document.getElementById('hist-par');
  if(!DB.msgs_par.length){d.innerHTML='<div class="empty-state"><div class="es-ic">💬</div><p>Aucun message</p></div>';return;}
  d.innerHTML=DB.msgs_par.map(m=>`<div class="sms-item"><div class="sms-meta"><span class="sms-dest">${m.dest}</span><span class="sms-date">${m.date} · ${m.heure}</span></div><div class="sms-msg">${m.msg}</div><div style="margin-top:4px">${m.canal==='WhatsApp'?'<span class="badge b-wa">💚 WhatsApp</span>':'<span class="badge b-blue">📱 SMS</span>'}</div></div>`).join('');
}
function renderHistChef(){
  const d=document.getElementById('hist-chef');
  if(!DB.msgs_chef.length){d.innerHTML='<div class="empty-state"><div class="es-ic">🏫</div><p>Aucun message</p></div>';return;}
  d.innerHTML=DB.msgs_chef.map(m=>`<div class="sms-item"><div class="sms-meta"><span class="sms-dest">${m.dest}</span><span class="sms-date">${m.date} · ${m.heure}</span></div><div class="sms-msg">${m.msg}</div><div style="margin-top:4px">${m.canal==='WhatsApp'?'<span class="badge b-wa">💚 WhatsApp</span>':'<span class="badge b-blue">📱 SMS</span>'}</div></div>`).join('');
}

// ===== PDF =====
function genPDF(type){
  const p=DB.profil;
  let title,rows,headers;
  if(type==='absences'){
    title='Registre des Absences';headers=['Élève','Classe','Date','Type','Motif','Notification'];
    rows=DB.absences.map(a=>{const e=DB.eleves[a.eleveIdx]||{};return[e.prenom+' '+e.nom,e.classe||'—',a.date||'—',a.type,a.motif,a.notif==='non'?'Non notifié':a.notif==='wa'?'WhatsApp':a.notif==='both'?'SMS+WA':'SMS'];});
  }else if(type==='discipline'){
    title='Registre Disciplinaire';headers=['Élève','Classe','Date','Type d\'incident','Sanction','Statut'];
    rows=DB.incidents.map(i=>{const e=DB.eleves[i.eleveIdx]||{};return[e.prenom+' '+e.nom,e.classe||'—',i.date||'—',i.type,i.sanction,i.statut];});
  }else if(type==='convocation'){
    const i=DB.incidents.find(i=>i.statut!=='Résolu');
    if(!i){toast('Aucun incident en cours pour générer une convocation.','err');return;}
    const e=DB.eleves[i.eleveIdx]||{};
    const pa=document.getElementById('print-area');
    pa.innerHTML=`<h1>Insp. Educ. — ${p.etab}</h1><div class="print-meta">Inspecteur d'Éducation : ${p.prenom} ${p.nom} | Date : ${fmtDate()}</div><h2 style="margin-bottom:12px">CONVOCATION</h2><p style="margin-bottom:10px">Monsieur / Madame <strong>${e.parent||'le parent / tuteur'}</strong>,</p><p style="margin-bottom:10px">Vous êtes convoqué(e) à l'établissement <strong>${p.etab}</strong> concernant votre enfant :</p><table><tr><th>Élève</th><td>${e.prenom} ${e.nom}</td></tr><tr><th>Classe</th><td>${e.classe||'—'}</td></tr><tr><th>Motif</th><td>${i.type}</td></tr><tr><th>Sanction</th><td>${i.sanction}</td></tr><tr><th>Date de l'incident</th><td>${i.date}</td></tr></table><p style="margin-top:20px">Veuillez vous présenter à la direction dès que possible.</p><p style="margin-top:30px">L'Inspecteur d'Éducation<br><strong>${p.prenom} ${p.nom}</strong></p>`;
    window.print();toast('📄 Convocation envoyée à l\'imprimante.');return;
  }
  if(!rows||!rows.length){toast('Aucune donnée à exporter.','err');return;}
  const pa=document.getElementById('print-area');
  pa.innerHTML=`<h1>Insp. Educ. — ${p.etab}</h1><div class="print-meta">Inspecteur d'Éducation : ${p.prenom} ${p.nom} | Généré le ${fmtDate()}</div><h2 style="margin-bottom:12px">${title}</h2><table><thead><tr>${headers.map(h=>'<th>'+h+'</th>').join('')}</tr></thead><tbody>${rows.map(r=>'<tr>'+r.map(c=>'<td>'+c+'</td>').join('')+'</tr>').join('')}</tbody></table>`;
  window.print();toast('📄 PDF envoyé à l\'imprimante.');
}

// ===== IMPRESSION =====
function printTable(type){genPDF(type==='eleves'?'_eleves':type);
  if(type==='eleves'){
    const p=DB.profil;
    const pa=document.getElementById('print-area');
    pa.innerHTML=`<h1>Insp. Educ. — ${p.etab}</h1><div class="print-meta">Inspecteur d'Éducation : ${p.prenom} ${p.nom} | Généré le ${fmtDate()}</div><h2 style="margin-bottom:12px">Liste des Élèves</h2><table><thead><tr><th>Nom</th><th>Prénom</th><th>Classe</th><th>Tél. Parent</th><th>Absences</th></tr></thead><tbody>${DB.eleves.map((e,i)=>`<tr><td>${e.nom}</td><td>${e.prenom}</td><td>${e.classe||'—'}</td><td>${e.tel||'—'}</td><td>${DB.absences.filter(a=>a.eleveIdx==i).length}</td></tr>`).join('')}</tbody></table>`;
    window.print();toast('🖨️ Envoyé à l\'imprimante.');
  }
}

function printEduc(){
  const p=DB.profil,pa=document.getElementById('print-area');
  pa.innerHTML=`<h1>Insp. Educ. — ${p.etab}</h1><div class="print-meta">Inspecteur d'Éducation : ${p.prenom} ${p.nom} | Généré le ${fmtDate()}</div><h2 style="margin-bottom:12px">Liste des Éducateurs</h2><table><thead><tr><th>Nom</th><th>Prénom</th><th>Rôle</th><th>Zone</th><th>Téléphone</th><th>Statut</th></tr></thead><tbody>${DB.educateurs.map(e=>`<tr><td>${e.nom}</td><td>${e.prenom}</td><td>${e.role}</td><td>${e.zone||'—'}</td><td>${e.tel||'—'}</td><td>${e.statut}</td></tr>`).join('')}</tbody></table>`;
  window.print();toast('🖨️ Envoyé à l\'imprimante.');
}

function genConvocation(i){
  DB.incidents[i].statut=DB.incidents[i].statut;
  // Temporarily set as current incident
  const saved=DB.incidents;const single=[DB.incidents[i]];
  DB.incidents=single;genPDF('convocation');DB.incidents=saved;
}

// ===== EXPORT EXCEL =====
function exportExcel(type){
  if(typeof XLSX==='undefined'){toast('Bibliothèque Excel non chargée.','err');return;}
  let data,filename;
  if(type==='eleves'){
    if(!DB.eleves.length){toast('Aucun élève à exporter.','err');return;}
    data=[['Nom','Prénom','Classe','Tél. Parent','Date Naissance','Parent/Tuteur','Adresse','Absences'],...DB.eleves.map((e,i)=>[e.nom,e.prenom,e.classe||'',e.tel||'',e.dob||'',e.parent||'',e.adresse||'',DB.absences.filter(a=>a.eleveIdx==i).length])];
    filename='eleves_insp_educ.xlsx';
  }else if(type==='absences'){
    if(!DB.absences.length){toast('Aucune absence à exporter.','err');return;}
    data=[['Élève','Classe','Date','Type','Motif','Notification'],...DB.absences.map(a=>{const e=DB.eleves[a.eleveIdx]||{};return[e.prenom+' '+e.nom,e.classe||'—',a.date||'—',a.type,a.motif,a.notif];})];
    filename='absences_insp_educ.xlsx';
  }else if(type==='discipline'){
    if(!DB.incidents.length){toast('Aucun incident à exporter.','err');return;}
    data=[['Élève','Classe','Date','Type','Sanction','Statut'],...DB.incidents.map(i=>{const e=DB.eleves[i.eleveIdx]||{};return[e.prenom+' '+e.nom,e.classe||'—',i.date||'—',i.type,i.sanction,i.statut];})];
    filename='discipline_insp_educ.xlsx';
  }
  const ws=XLSX.utils.aoa_to_sheet(data);
  const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,'Données');
  XLSX.writeFile(wb,filename);
  toast('📊 Export Excel téléchargé !');
}

// ===== PROFIL =====
function saveProfil(){
  ['nom','prenom','etab','tel','ville'].forEach(k=>{const v=document.getElementById('p-'+k).value.trim();if(v)DB.profil[k]=v;});
  S.set('ie_profil',DB.profil);
  const it=(DB.profil.prenom[0]+DB.profil.nom[0]).toUpperCase();
  ['sb-av','top-av','profil-av-big'].forEach(id=>{const el=document.getElementById(id);if(el)el.textContent=it;});
  document.getElementById('sb-name').textContent=DB.profil.prenom+' '+DB.profil.nom;
  document.getElementById('sb-etab').textContent=DB.profil.etab;
  document.getElementById('profil-fullname').textContent=DB.profil.prenom+' '+DB.profil.nom;
  toast('✅ Profil mis à jour !');
}
function changeLogin(){
  const nl=document.getElementById('p-new-login').value.trim(),cp=document.getElementById('p-conf-pwd').value;
  if(!nl){toast('Saisissez un identifiant.','err');return;}
  if(cp!==DB.profil.pwd){toast('Mot de passe incorrect.','err');return;}
  DB.profil.login=nl;S.set('ie_profil',DB.profil);document.getElementById('p-login-disp').value=nl;
  document.getElementById('p-new-login').value='';document.getElementById('p-conf-pwd').value='';
  toast('✅ Identifiant modifié !');
}
function changePassword(){
  const op=document.getElementById('p-old-pwd').value,np=document.getElementById('p-new-pwd').value,cp=document.getElementById('p-conf-new-pwd').value;
  if(op!==DB.profil.pwd){toast('Mot de passe actuel incorrect.','err');return;}
  if(np.length<6){toast('Minimum 6 caractères.','err');return;}
  if(np!==cp){toast('Les mots de passe ne correspondent pas.','err');return;}
  DB.profil.pwd=np;S.set('ie_profil',DB.profil);
  ['p-old-pwd','p-new-pwd','p-conf-new-pwd'].forEach(id=>document.getElementById(id).value='');
  toast('✅ Mot de passe modifié !');
}
function checkPwd(iId,bId,hId){
  const pw=document.getElementById(iId).value,b=document.getElementById(bId),h=document.getElementById(hId);
  const sc=pw.length<6?0:pw.length<8?1:/[A-Z]/.test(pw)&&/[0-9]/.test(pw)?3:2;
  const cols=['','#C62828','#E65100','#2E7D32'],labs=['','Faible','Moyen','Fort'];
  b.style.cssText=`background:${cols[sc]||'var(--gris2)'};width:${['0%','33%','66%','100%'][sc]};height:4px;border-radius:4px;`;
  h.style.color=cols[sc];h.textContent=sc?labs[sc]:'';
}

// ===== CSV IMPORT =====
function handleCSV(file,type,lblId,prevId){
  if(!file)return;
  const r=new FileReader();
  r.onload=e=>{
    const lines=e.target.result.trim().split('\n').filter(l=>l.trim());
    if(lines.length<2){toast('Fichier vide ou invalide.','err');return;}
    const hdrs=lines[0].split(',').map(h=>h.trim().toLowerCase().replace(/["']/g,'').replace(/[^a-z_éèê]/g,'_'));
    const rows=lines.slice(1).map(l=>{const v=l.split(',').map(c=>c.trim().replace(/^"|"$/g,''));const o={};hdrs.forEach((h,i)=>o[h]=v[i]||'');return o;});
    let added=0;
    if(type==='eleves'){
      rows.forEach(r=>{if(!r.nom&&!r.prenom)return;DB.eleves.push({nom:r.nom||'',prenom:r.prenom||'',classe:r.classe||r.class||'',tel:r.telephone_parent||r.tel||r.telephone||'',dob:r.date_naissance||r.dob||'',parent:r.parent||'',adresse:r.adresse||''});added++;});
      S.set('ie_eleves',DB.eleves);DB.classes=getClasses();updateAllSelects();renderEleves();renderDashboard();checkAlertes();
    }else{
      rows.forEach(r=>{if(!r.nom&&!r.prenom)return;DB.educateurs.push({nom:r.nom||'',prenom:r.prenom||'',role:r.r_le||r.role||'Éducateur',tel:r.t_l_phone||r.telephone||r.tel||'',zone:r.zone||'',statut:r.statut||'En service',hdeb:'07:30',hfin:'16:30'});added++;});
      S.set('ie_educateurs',DB.educateurs);renderEducateurs();updateAllSelects();
    }
    if(lblId)document.getElementById(lblId).textContent=`✅ ${added} ligne(s) importée(s) — ${file.name}`;
    if(prevId){const p=document.getElementById(prevId);if(p){p.style.display='block';p.innerHTML=`<table><thead><tr>${hdrs.map(h=>'<th>'+h+'</th>').join('')}</tr></thead><tbody>${rows.slice(0,5).map(r=>'<tr>'+hdrs.map(h=>'<td>'+(r[h]||'')+'</td>').join('')+'</tr>').join('')}</tbody></table>`;}}
    toast(`✅ ${added} ${type==='eleves'?'élève(s)':'éducateur(s)'} importé(s) !`);
  };
  r.readAsText(file,'UTF-8');
}

// ===== TEMPLATE CSV =====
function downloadTemplate(type){
  let csv,fn;
  if(type==='eleves'){csv='nom,prenom,classe,telephone_parent,date_naissance,parent,adresse\nKouamé,Martial,3ème B,07 58 23 41,12/03/2008,Kouamé Jean,Cocody\nDiabaté,Fatoumata,Tle D,05 44 12 67,05/07/2007,Diabaté Ibrahim,Yopougon';fn='modele_eleves.csv';}
  else{csv='nom,prenom,role,telephone,zone,statut\nKonaté,Oumar,Éducateur principal,07 11 22 33,Cour principale,En service\nAssi,Delphine,Éducatrice,05 44 55 66,Couloirs bâtiment A,En service';fn='modele_educateurs.csv';}
  const b=new Blob([csv],{type:'text/csv;charset=utf-8;'});const u=URL.createObjectURL(b);
  const a=document.createElement('a');a.href=u;a.download=fn;a.click();URL.revokeObjectURL(u);
  toast('⬇️ Modèle téléchargé !');
}

// ===== CLEAR / RESET =====
function clearData(type){
  if(type==='absences'){DB.absences=[];S.del('ie_absences');renderAbsences();}
  else{DB.incidents=[];S.del('ie_incidents');renderIncidents();}
  renderDashboard();checkAlertes();toast('✅ Données effacées.');
}
function resetApp(){localStorage.clear();location.reload();}

// ===== FILTER =====
function filterTable(inp,tId){const v=inp.value.toLowerCase();document.querySelectorAll('#'+tId+' tbody tr').forEach(r=>{if(r.querySelector('.empty-state'))return;r.style.display=r.textContent.toLowerCase().includes(v)?'':'none';});}
function filterByClass(tId,sel){const v=sel.value.toLowerCase();document.querySelectorAll('#'+tId+' tbody tr').forEach(r=>{if(r.querySelector('.empty-state'))return;r.style.display=!v||r.textContent.toLowerCase().includes(v)?'':'none';});}

// ===== MODALS =====
function openModal(id){
  if(id==='modal-eleve')updateAllSelects();
  if(id==='modal-absence'||id==='modal-incident')updateAllSelects();
  const dts={modal_absence:'a-date',modal_incident:'i-date'};
  const dk=id.replace('-','_');if(dts[dk]){const el=document.getElementById(dts[dk]);if(el&&!el.value)el.value=new Date().toISOString().split('T')[0];}
  document.getElementById(id).classList.add('open');
}
function closeModal(id){document.getElementById(id).classList.remove('open');}
document.querySelectorAll('.modal-bg').forEach(m=>m.addEventListener('click',e=>{if(e.target===m)m.classList.remove('open');}));

// ===== TOAST =====
let tT;
function toast(msg,type=''){
  const t=document.getElementById('toast');t.textContent=msg;
  t.className='toast show'+(type==='err'?' err':type==='wa'?' wa':'');
  clearTimeout(tT);tT=setTimeout(()=>t.classList.remove('show'),3400);
}

// ===== GO =====
init();
</script>
</body>
</html>
