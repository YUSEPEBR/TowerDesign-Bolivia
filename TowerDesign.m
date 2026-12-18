function out = TowerDesign(varargin)
% TOWERDESIGN  Refrigeracion evaporativa: calculo y preseleccion comercial.
% Ejecutar TowerDesign. No requiere archivos adicionales ni toolboxes.
% TowerDesign('test') ejecuta la comprobacion numerica y de catalogo sin GUI.
% TowerDesign('calculate',datos) devuelve resultados sin GUI (ver defaults).
% Metodologia: Torre refrigeracion_261104_175849.pdf, p.1; Tema 32,
% Torre refrigeracion (1)(1).pdf, p.19. Base comercial al 17/12/2026.
% Compatible prevista: MATLAB R2020b o posterior. No es diseno certificado.
out=[];
if nargin>0
    switch lower(char(varargin{1}))
        case 'test'
            out=selftest(); return
        case 'calculate'
            if nargin~=2, error('Proporcione un struct de datos.'); end
            out=solveTower(varargin{2}); return
        case 'defaults'
            out=defaults(); return
        otherwise
            error('Opcion desconocida. Use TowerDesign o TowerDesign(''test'').');
    end
end
[M,P]=embeddedCatalogue();
catalogSource='Catálogo integrado | 17/12/2026';
current=[]; selection=table(); summary=table();
navy=[.10 .19 .28]; blue=[.10 .42 .64]; teal=[.02 .48 .47];
pale=[.94 .97 .98]; white=[1 1 1]; ink=[.14 .22 .30];
sc=get(groot,'ScreenSize'); fw=min(1320,max(900,sc(3)-55)); fh=min(820,max(620,sc(4)-100));
fig=uifigure('Name','TowerDesign Bolivia | Torres de refrigeración',...
    'Position',[max(10,(sc(3)-fw)/2) max(35,(sc(4)-fh)/2) fw fh],...
    'Color',pale);
main=uigridlayout(fig,[3 2],'RowHeight',{62,'1x',34},'ColumnWidth',{315,'1x'},...
    'Padding',[12 10 12 10],'RowSpacing',10,'ColumnSpacing',12,'BackgroundColor',pale);
head=uipanel(main,'BackgroundColor',navy,'BorderType','none');
head.Layout.Row=1; head.Layout.Column=[1 2];
hg=uigridlayout(head,[1 2],'ColumnWidth',{'1x',270},'Padding',[17 5 17 5],...
    'BackgroundColor',navy);
uilabel(hg,'Text','TowerDesign Bolivia','FontSize',24,'FontWeight','bold','FontColor',white);
uilabel(hg,'Text','ELT / MEC 3338  |  REFRIGERACIÓN','FontSize',12,'FontColor',[.70 .86 .90],...
    'HorizontalAlignment','right');
inputs=uipanel(main,'Title','Condiciones de operación','FontSize',14,'FontWeight','bold',...
    'BackgroundColor',white,'ForegroundColor',ink);
inputs.Layout.Row=2; inputs.Layout.Column=1;
ig=uigridlayout(inputs,[16 2],'RowHeight',{23,27,27,27,27,27,27,27,27,27,27,27,34,32,32,'1x'},...
    'ColumnWidth',{'1x',106},'Padding',[10 8 10 8],'RowSpacing',5,'ColumnSpacing',5,...
    'BackgroundColor',white);
if isprop(ig,'Scrollable'),ig.Scrollable='on';end
placeLabel(ig,1,1,'Lugar / caso');
city=uidropdown(ig,'Items',{'Oruro (referencia)','Cochabamba (aprox.)','Nivel del mar','Personalizado'},...
    'Value','Oruro (referencia)','ValueChangedFcn',@cityChanged);
city.Layout.Row=1;city.Layout.Column=2;
d=defaults();
z=entry(2,'Altitud [m]',d.z,[0 6000]);
pres=entry(3,'Presión [kPa]; 0 = auto',d.pressure,[0 110]);
ta=entry(4,'Aire: T seca [°C]',d.ta,[0 55]);
rh=entry(5,'Humedad relativa [%]',d.rh,[1 100]);
th=entry(6,'Agua caliente [°C]',d.th,[1 85]);
tc=entry(7,'Agua fría deseada [°C]',d.tc,[1 85]);
vw=entry(8,'Caudal agua [m³/h]',d.vw,[.01 50000]);
va=entry(9,'Caudal aire [m³/s]',d.va,[.001 50000]);
le=entry(10,'Factor Lewis [-]',d.le,[.5 1.5]);
dh=entry(11,'Incremento Δh [kJ/kgas]',d.dh,[.05 10]);
placeLabel(ig,12,1,'Cp agua [kJ/kg K]');
cp= uieditfield(ig,'numeric','Value',4.186,'Limits',[3.8 4.6]);
cp.Layout.Row=12;cp.Layout.Column=2;
calc=uibutton(ig,'push','Text','CALCULAR TORRE','FontWeight','bold','FontColor',white,...
    'BackgroundColor',teal,'ButtonPushedFcn',@calculate);
calc.Layout.Row=13;calc.Layout.Column=[1 2];
ref=uibutton(ig,'push','Text','Ejemplo Oruro','ButtonPushedFcn',@referenceCase);
ref.Layout.Row=14;ref.Layout.Column=1;
nom=uibutton(ig,'push','Text','Ejemplo catálogo','ButtonPushedFcn',@catalogCase);
nom.Layout.Row=14;nom.Layout.Column=2;
loadButton=uibutton(ig,'push','Text','Cargar catálogo Excel','ButtonPushedFcn',@loadCatalogue);
loadButton.Layout.Row=15;loadButton.Layout.Column=[1 2];
inputNote=uilabel(ig,'Text',{'Presión manual: 65 kPa en el ejemplo.';'Caudal de aire: condiciones de entrada.';'El catálogo no certifica altura ni montaje.'},...
    'FontSize',10,'FontColor',[.33 .40 .45],'WordWrap','on','VerticalAlignment','top');
inputNote.Layout.Row=16;inputNote.Layout.Column=[1 2];

tabs=uitabgroup(main);tabs.Layout.Row=2;tabs.Layout.Column=2;
tDash=uitab(tabs,'Title','Simulación');tIter=uitab(tabs,'Title','Iteraciones');
tPlots=uitab(tabs,'Title','Gráficas');tSelect=uitab(tabs,'Title','Selección');
tSize=uitab(tabs,'Title','Dimensiones');tCatalogue=uitab(tabs,'Title','Catálogo');tHelp=uitab(tabs,'Title','Método y ayuda');
dash=uigridlayout(tDash,[3 2],'RowHeight',{85,'1x',100},'ColumnWidth',{'6x','5x'},...
    'Padding',[10 10 10 10],'RowSpacing',9,'BackgroundColor',white);
metrics=uigridlayout(dash,[1 4],'ColumnWidth',{'1x','1x','1x','1x'},'Padding',[0 0 0 0],...
    'ColumnSpacing',8,'BackgroundColor',white);metrics.Layout.Row=1;metrics.Layout.Column=[1 2];
mq=metric(metrics,'Carga sensible','—','kW');mn=metric(metrics,'NTU requerido','—','adimensional');
mc=metric(metrics,'Característica CT','—','adimensional');me=metric(metrics,'Evaporación','—','L/h');
schem=uiaxes(dash,'Box','off','Color',white);schem.Layout.Row=2;schem.Layout.Column=1;
rt=uitable(dash,'ColumnName',{'Magnitud','Resultado','Unidad'},'ColumnWidth',{'auto',90,80},...
    'RowName',{},'FontSize',11);
rt.Layout.Row=2;rt.Layout.Column=2;
dashNote=uitextarea(dash,'Editable','off','FontSize',11,'BackgroundColor',pale);
dashNote.Layout.Row=3;dashNote.Layout.Column=[1 2];

itGrid=uigridlayout(tIter,[2 1],'RowHeight',{48,'1x'},'Padding',[10 10 10 10]);
itLabel=uilabel(itGrid,'Text','Cada fila corresponde a un estado desde la base hasta la parte superior de la torre.',...
    'WordWrap','on','FontSize',12);
itTable=uitable(itGrid,'RowName',{},'FontSize',11,'ColumnWidth','auto');
pg=uigridlayout(tPlots,[2 2],'RowHeight',{'1x','1x'},'ColumnWidth',{'1x','1x'},...
    'Padding',[10 10 10 10],'RowSpacing',8,'ColumnSpacing',8,'BackgroundColor',white);
a1=uiaxes(pg);a2=uiaxes(pg);a3=uiaxes(pg);a4=uiaxes(pg);
sg=uigridlayout(tSelect,[4 1],'RowHeight',{50,33,'1x',110},'Padding',[10 10 10 10],...
    'BackgroundColor',white);
selNote=uilabel(sg,'Text','Calcule para evaluar las condiciones térmicas.','WordWrap','on','FontSize',12);
filters=uigridlayout(sg,[1 3],'ColumnWidth',{155,210,'1x'},'Padding',[0 0 0 0],'BackgroundColor',white);
brand=uidropdown(filters,'Items',{'Todas','FRIOTEK','EVAPCO','BAC'},...
    'ValueChangedFcn',@refreshSelection);
only=uidropdown(filters,'Items',{'Todos los estados','Cumplen condición tabulada'},...
    'ValueChangedFcn',@refreshSelection);
selCount=uilabel(filters,'Text','—','HorizontalAlignment','right');
selTable=uitable(sg,'RowName',{},'FontSize',11,'ColumnWidth','auto');
selExplain=uitextarea(sg,'Editable','off','FontSize',11,'BackgroundColor',pale,...
    'Value',{'La condición térmica debe estar dentro de la matriz original.';'Los resultados son una preselección, no una aprobación de compra.'});
cg=uigridlayout(tCatalogue,[3 1],'RowHeight',{34,'1x',76},'Padding',[10 10 10 10],...
    'BackgroundColor',white);
cbar=uigridlayout(cg,[1 2],'ColumnWidth',{150,'1x'},'Padding',[0 0 0 0],'BackgroundColor',white);
catBrand=uidropdown(cbar,'Items',{'Todas','FRIOTEK','EVAPCO','BAC'},'ValueChangedFcn',@refreshCatalogue);
catCount=uilabel(cbar,'Text',catalogSource,'HorizontalAlignment','right');
catTable=uitable(cg,'RowName',{},'FontSize',11,'ColumnWidth','auto');
catFoot=uitextarea(cg,'Editable','off','FontSize',11,'BackgroundColor',pale,'Value',...
    {'Datos nominales: no comparar directamente capacidades de diferentes condiciones.';...
    'FTM-H2/H3/H4-100: capacidad y caudal de ficha no concordantes; excluidos.';...
    'NC o NaN significa dato no disponible. Las fuentes completas están en el Excel original.'});
% Parametric preliminary sizing. Inputs are illustrative, not manufacturer ratings.
zg=uigridlayout(tSize,[5 2],'RowHeight',{48,32,32,'1x',105},...
    'ColumnWidth',{300,'1x'},'Padding',[12 12 12 12],'BackgroundColor',white);
zl=uilabel(zg,'Text','Dimensionamiento preliminar | modifique las cargas admisibles según el fabricante del relleno.',...
    'WordWrap','on','FontSize',13,'FontWeight','bold');zl.Layout.Row=1;zl.Layout.Column=[1 2];
placeLabel(zg,2,1,'Velocidad superficial máx. de aire [m/s]');
szAir=uieditfield(zg,'numeric','Value',2,'Limits',[.01 20],'ValueChangedFcn',@refreshSizing);
szAir.Layout.Row=2;szAir.Layout.Column=2;
placeLabel(zg,3,1,'Carga hídrica máx. [m³/(m² h)]');
szWater=uieditfield(zg,'numeric','Value',10,'Limits',[.01 100],'ValueChangedFcn',@refreshSizing);
szWater.Layout.Row=3;szWater.Layout.Column=2;
zpanel=uigridlayout(zg,[2 2],'RowHeight',{32,'1x'},'ColumnWidth',{300,'1x'},'Padding',[0 0 0 0],'BackgroundColor',white);
zpanel.Layout.Row=4;zpanel.Layout.Column=[1 2];
placeLabel(zpanel,1,1,'hD · a [kgas/(m³ s)]; 0 = desconocido');
szK=uieditfield(zpanel,'numeric','Value',0,'Limits',[0 100000],'ValueChangedFcn',@refreshSizing);
szK.Layout.Row=1;szK.Layout.Column=2;
sizeTable=uitable(zpanel,'ColumnName',{'Magnitud','Resultado','Unidad'},'RowName',{},'ColumnWidth',{'auto',110,100});
sizeTable.Layout.Row=2;sizeTable.Layout.Column=[1 2];
sizeNote=uitextarea(zg,'Editable','off','Value',{'Las cargas iniciales 2 m/s y 10 m³/(m² h) son supuestos ilustrativos; no son valores certificados.';...
    'A = máx(Qaire real máx./velocidad, Vagua/carga hídrica). Si conoce hD·a: Vrelleno = NTU·ma/(hD·a).';...
    'Sin coeficiente del relleno no se inventa su altura. No incluye altura de balsa, ventilador, separadores ni estructura.'},...
    'FontSize',11,'BackgroundColor',pale);sizeNote.Layout.Row=5;sizeNote.Layout.Column=[1 2];
helpGrid=uigridlayout(tHelp,[1 1],'Padding',[12 12 12 12],'BackgroundColor',white);
uitextarea(helpGrid,'Editable','off','FontSize',13,'Value',helpText());
foot=uigridlayout(main,[1 3],'ColumnWidth',{'1x',145,165},'Padding',[0 0 0 0],...
    'BackgroundColor',pale);foot.Layout.Row=3;foot.Layout.Column=[1 2];
status=uilabel(foot,'Text','Listo','FontSize',11,'FontColor',ink);
uibutton(foot,'push','Text','Verificar cálculo','ButtonPushedFcn',@verify);
uibutton(foot,'push','Text','Exportar resultados','FontWeight','bold','ButtonPushedFcn',@exportResults);
refreshCatalogue(); drawTower(schem,[],struct());calculate([],[]);
if nargout>0,out=fig;end

    function ed=entry(row,label,val,limits)
        placeLabel(ig,row,1,label);
        ed=uieditfield(ig,'numeric','Value',val,'Limits',limits);
        ed.Layout.Row=row;ed.Layout.Column=2;
    end
    function cityChanged(~,~)
        switch city.Value
            case 'Oruro (referencia)', z.Value=3706;pres.Value=65;
            case 'Cochabamba (aprox.)',z.Value=2558;pres.Value=0;
            case 'Nivel del mar',z.Value=0;pres.Value=0;
        end
    end
    function referenceCase(~,~)
        v=defaults();city.Value='Oruro (referencia)';
        z.Value=v.z;pres.Value=v.pressure;ta.Value=v.ta;rh.Value=v.rh;
        th.Value=v.th;tc.Value=v.tc;vw.Value=v.vw;va.Value=v.va;
        le.Value=v.le;dh.Value=v.dh;cp.Value=v.cp;calculate([],[]);
        tabs.SelectedTab=tDash;
    end
    function catalogCase(~,~)
        % Coincide con condiciones nominales CTI: 95/85/78 F.
        city.Value='Nivel del mar';z.Value=0;pres.Value=101.325;
        ta.Value=32;rh.Value=rhForWetBulb(32,(78-32)*5/9,101.325);
        th.Value=35;tc.Value=(85-32)*5/9;vw.Value=36;va.Value=15;
        le.Value=.896;dh.Value=2;cp.Value=4.186;calculate([],[]);
        tabs.SelectedTab=tSelect;
    end
    function data=readInput()
        data=struct('z',z.Value,'pressure',pres.Value,'ta',ta.Value,'rh',rh.Value,...
            'th',th.Value,'tc',tc.Value,'vw',vw.Value,'va',va.Value,...
            'le',le.Value,'dh',dh.Value,'cp',cp.Value);
    end
    function calculate(~,~)
        status.Text='Calculando balances y comprobando convergencia...';drawnow;
        data=readInput();
        try
            r=solveTower(data);
            newSelection=selectCatalogue(M,P,r.wb,data.th,data.tc,data.vw);
            current=r;selection=newSelection;
            mq.Text=sprintf('%.1f kW',r.Qs);
            mn.Text=sprintf('%.4f',r.NTU);mc.Text=sprintf('%.4f',r.CT);
            me.Text=sprintf('%.1f L/h',r.evap*3600);
            [vals,units,labels]=resultRows(r);
            summary=table(string(labels(:)),vals(:),string(units(:)),...
                'VariableNames',{'Magnitud','Valor','Unidad'});
            rt.Data=[labels(:),arrayfun(@(x)sprintf('%.5g',x),vals(:),'UniformOutput',false),units(:)];
            itTable.Data=r.steps;itTable.ColumnName=r.steps.Properties.VariableNames;
            itLabel.Text=sprintf('%d incrementos | %d iteraciones externas de W2 | Δh máx. %.3g kJ/kgas | NTU = Σ ΔW/(Ws−W)',...
                height(r.steps)-1,r.outer,data.dh);
            drawTower(schem,r,data);drawPlots(a1,a2,a3,a4,r);
            warn='Convergencia de humedad y balance de energía verificados.';
            if r.maxRH>100.1,warn='ADVERTENCIA: trayecto sobresaturado; el modelo sin niebla no es válido para diseño.';end
            dashNote.Value={sprintf('%s Error relativo de energía: %.3g %%',warn,100*r.errorEnergy);...
                sprintf('Presión %.3f kPa | T bulbo húmedo %.2f °C | Rango %.2f °C | Aproximación %.2f °C.',r.p,r.wb,r.range,r.ap);...
                'El NTU calculado es requerido, no el NTU disponible del equipo. No hay KaV/L publicado para estas torres.'};
            refreshSizing();refreshSelection();status.Text=sprintf('Cálculo completado | %d modelos evaluados | %s',height(M),catalogSource);
        catch err
            current=[];selection=table();summary=table();rt.Data={};itTable.Data={};sizeTable.Data={};
            for ax=[a1 a2 a3 a4],cla(ax);end
            mq.Text='—';mn.Text='—';mc.Text='—';me.Text='—';
            drawTower(schem,[],struct());dashNote.Value={['No se obtuvo solución: ' err.message]};
            selTable.Data={};selNote.Text='No hay resultados vigentes. Corrija los datos de entrada.';
            selCount.Text='—';status.Text='Cálculo no válido';
            uialert(fig,err.message,'Revise los datos');
        end
    end
    function refreshSizing(varargin)
        if isempty(current),sizeTable.Data={};return;end
        aa=current.steps;
        actualV=current.ma*.287042*(aa.Ta_C+273.15).*(1+1.607858*aa.Wa_kgkgas)/current.p;
        aAir=max(actualV)/szAir.Value;aWater=current.data.vw/szWater.Value;
        area=max(aAir,aWater);vol=NaN;fillH=NaN;
        if szK.Value>0,vol=current.NTU*current.ma/szK.Value;fillH=vol/area;end
        sizeTable.Data={'Caudal de aire real máximo',sprintf('%.4g',max(actualV)),'m³/s';...
            'Área mínima por aire',sprintf('%.4g',aAir),'m²';...
            'Área mínima por agua',sprintf('%.4g',aWater),'m²';...
            'Área preliminar de sección',sprintf('%.4g',area),'m²';...
            'Lado de sección cuadrada',sprintf('%.4g',sqrt(area)),'m';...
            'Diámetro de sección circular',sprintf('%.4g',sqrt(4*area/pi)),'m';...
            'Volumen de relleno',displayOrND(vol),'m³';...
            'Altura de relleno',displayOrND(fillH),'m'};
    end
    function refreshSelection(varargin)
        if isempty(selection),return;end
        x=selection;
        if ~strcmp(brand.Value,'Todas'),x=x(x.Marca==string(brand.Value),:);end
        if strcmp(only.Value,'Cumplen condición tabulada'),x=x(x.Cumple,:);end
        shown={'Marca','Modelo','Caudal_cond_m3h','Q_cond_kW','Margen_pct','Motor_kW','Estado','Metodo'};
        selTable.Data=x(:,shown);selTable.ColumnName={'Marca','Modelo','Caudal [m³/h]','Q [kW]','Margen [%]','Motor [kW]','Estado','Método'};
        selCount.Text=sprintf('%d mostrados | %d cumplen',height(x),sum(x.Cumple));
        if isempty(current),return;end
        selNote.Text=sprintf('Condición: BH %.2f °C | agua %.2f → %.2f °C | %.2f m³/h. Cumplen en catálogo: %d de %d.',...
            current.wb,current.data.th,current.data.tc,current.data.vw,sum(selection.Cumple),height(selection));
        ok=selection(selection.Cumple,:);
        if isempty(ok)
            first='Sin candidato confirmado en las condiciones tabuladas. Solicite selección al fabricante; no se extrapolan datos.';
        else
            first=sprintf('Primera opción por potencia nominal instalada: %s %s (%.2f kW; margen %.1f %%).',...
                char(ok.Marca(1)),char(ok.Modelo(1)),ok.Motor_kW(1),ok.Margen_pct(1));
        end
        selExplain.Value={first;'Exacto: condición publicada. Interpolado: dentro de dos planos de BH y triángulos válidos; no usa NC.';...
            'AVISO: aptitud térmica de catálogo solamente; altitud y frecuencia eléctrica requieren confirmación del fabricante.';...
            'No se compara NTU requerido contra KaV/L del fabricante: ese dato no está disponible.'};
    end
    function refreshCatalogue(varargin)
        x=M;
        if ~strcmp(catBrand.Value,'Todas'),x=x(x.Marca==string(catBrand.Value),:);end
        names={'Marca','Modelo','Q_nom_kW','Caudal_nom_m3h','Pot_motor_kW','Caudal_aire_m3h','T_entrada_C','T_salida_C','T_bh_C','Altura_mm','Largo_mm','Ancho_mm','Diametro_mm','Peso_oper_kg','Estado_nominal','Fuente_ID','Pagina'};
        catTable.Data=x(:,names);catTable.ColumnName={'Marca','Modelo','Q nom [kW]','Agua [m³/h]','Motor [kW]','Aire [m³/h]','T entrada [°C]','T salida [°C]','BH [°C]','Altura [mm]','Largo [mm]','Ancho [mm]','Diám. [mm]','Peso op. [kg]','Estado','Fuente','Página'};
        catCount.Text=sprintf('%d modelos | %d condiciones | %s',height(x),height(P),catalogSource);
    end
    function loadCatalogue(~,~)
        [f,pth]=uigetfile('*.xlsx','Seleccionar base de datos TowerDesign');
        if isequal(f,0),return;end
        try
            [mx,px]=readCatalogue(fullfile(pth,f));
            M=mx;P=px;catalogSource=f;refreshCatalogue();calculate([],[]);
        catch err
            uialert(fig,['No se cargó el catálogo: ' err.message],'Formato de catálogo');
        end
    end
    function verify(~,~)
        try
            t=selftest();uialert(fig,sprintf('Pruebas correctas. NTU = %.4f, CT = %.4f, evaporación = %.2f L/h; %d modelos y %d puntos.',...
                t.NTU,t.CT,t.evap*3600,t.models,t.points),'Verificación numérica','Icon','success');
        catch err
            uialert(fig,err.message,'Prueba fallida');
        end
    end
    function exportResults(~,~)
        if isempty(current),uialert(fig,'Primero calcule una condición válida.','Sin resultados');return;end
        [f,pth]=uiputfile('*.xlsx','Guardar resultados','TowerDesign_Resultados.xlsx');
        if isequal(f,0),return;end
        fn=fullfile(pth,f);
        try
            % New file avoids stale rows when the selected existing file is overwritten.
            if isfile(fn)
                [~,stem,ext]=fileparts(fn);fn=fullfile(pth,[stem '_' datestr(now,'yyyymmdd_HHMMSS') ext]);
            end
            if istable(summary),writetable(summary,fn,'Sheet','Resumen');end
            writetable(struct2table(current.data),fn,'Sheet','Entradas');
            writetable(current.steps,fn,'Sheet','Iteraciones');
            writetable(selection,fn,'Sheet','Seleccion');
            writecell([{'Magnitud','Resultado','Unidad'};sizeTable.Data],fn,'Sheet','Dimensionamiento');
            status.Text=['Resultados exportados: ' fn];
        catch err,uialert(fig,err.message,'Error de exportación');end
    end
end

function d=defaults()
% Example in the class incremental PDF (corrected pressure: 65000 Pa).
d=struct('z',3706,'pressure',65,'ta',18,'rh',45,'th',35,'tc',25,...
    'vw',24.12,'va',8.7,'le',.89814,'dh',4,'cp',4.186);
end

function r=solveTower(d)
% Mass-flow coordinate: top water inlet mw, dry air flow ma.
% Integrate upward with the class maneuver line and energy balance.
fields={'z','pressure','ta','rh','th','tc','vw','va','le','dh','cp'};
for k=1:numel(fields)
    assert(isfield(d,fields{k}) && isnumeric(d.(fields{k})) && isscalar(d.(fields{k})) && ...
        isfinite(d.(fields{k})),'Entrada faltante o no numérica: %s',fields{k});
end
assert(d.z>=0 && d.z<=6000 && d.ta>=0 && d.ta<=55 && d.rh>=1 && d.rh<=100,...
    'Altitud, temperatura seca o humedad fuera del dominio admitido.');
assert(d.th>d.tc && d.tc>=1 && d.th<=85 && d.vw>0 && d.va>0,...
    'Se requiere T agua caliente > T agua fría y caudales positivos.');
assert(d.le>=.5 && d.le<=1.5 && d.dh>=.05 && d.dh<=10 && d.cp>=3.8 && d.cp<=4.6,...
    'Lewis, incremento de entalpía o Cp fuera del dominio admitido.');
if d.pressure==0,p=101.325*(1-2.25577e-5*d.z)^5.25588;else,p=d.pressure;end
assert(p>=40 && p<=110,'Presión absoluta válida: 40–110 kPa; 0 = atmósfera estándar por altitud.');
assert(psat(d.th)<p,'La temperatura del agua debe estar por debajo de ebullición a esta presión.');
[w0,h0,v0]=airState(d.ta,d.rh,p);
wb=wetBulb(d.ta,w0,h0,p,d.cp);
assert(d.tc>wb+.02,'La temperatura de salida del agua debe superar el bulbo húmedo.');
mw=d.vw/3.6;ma=d.va/v0;ratio=mw/ma;
w2=w0+ratio*d.cp*(d.th-d.tc)/(2501+1.805*d.ta);
% Solve W2 = Wcomputed, with damped fixed-point iteration.
tol=1e-9; maxOuter=100; conv=false;
for outer=1:maxOuter
    [A,wEnd]=march(d,p,w0,h0,ratio,w2);
    if abs(wEnd-w2)<tol,conv=true;break;end
    w2=.5*(w2+wEnd);
end
assert(conv,'La humedad de salida no convergió. Revise caudales, temperaturas o reduzca Δh.');
ev=ma*(wEnd-w0);assert(mw>ev,'El caudal evaporado excede el agua de entrada.');
Q=ma*(A(end,4)-h0); Qw=d.cp*(mw*d.th-(mw-ev)*d.tc);
NTU=A(end,14); CT=NTU/ratio;
r=struct('data',d,'p',p,'wb',wb,'range',d.th-d.tc,'ap',d.tc-wb,'ma',ma,'mw',mw,...
    'mwOut',mw-ev,'w0',w0,'w2',wEnd,'h0',h0,'h2',A(end,4),'v0',v0,...
    't2',A(end,2),'rh2',A(end,3),'maxRH',max(A(:,3)),...
    'Qs',mw*d.cp*(d.th-d.tc),'Q',Q,'Qw',Qw,'evap',ev,...
    'NTU',NTU,'CT',CT,'outer',outer,'ratio',ratio,...
    'errorEnergy',abs(Q-Qw)/max(abs(Qw),eps),'errorW',abs(wEnd-w2));
r.steps=array2table(A,'VariableNames',{'Etapa','Ta_C','HR_pct','ha_kJkgas','Wa_kgkgas',...
    'Tw_C','hsw_kJkgas','Wsw_kgkgas','DeltaW','DeltaH','DeltaTw_C','DeltaNTU','L_local_kgsobrekgas','NTU_acum'});
end

function [A,w]=march(d,p,w,h,ratio,w2)
% Instructor: dh=[Le*(hs-h)/(ws-w)+(1-Le)*(2501+1.805*Tw)]dw.
% Conservative finite energy balance uses the local water flow at the END
% of each increment instead of the old flow; agrees to first order and
% closes the total energy balance without taking abs() of an invalid step.
tw=d.tc;ntu=0;row=0;A=zeros(20001,14);
while true
    ta=(h-2501*w)/(1.006+1.805*w);rh=100*(p*w/(.62198+w))/psat(ta);
    [sw,sh]=satState(tw,p);m=ratio-(w2-w);
    assert(m>0 && isfinite(ta) && isfinite(rh),'Flujo local de agua no positivo o estado psicrométrico inválido.');
    row=row+1;
    assert(row<=20000,'Demasiados incrementos. Revise caudal o aumente Δh.');
    A(row,:)=[row ta rh h w tw sh sw 0 0 0 0 m ntu];
    if tw>=d.th-1e-9,break;end
    drive=sw-w;D=d.le*(sh-h)+(1-d.le)*(2501+1.805*tw)*drive;
    assert(drive>1e-10 && sh-h>1e-8 && D>0,...
        'Fuerza impulsora no positiva: el aire no puede cumplir el enfriamiento solicitado. Aumente caudal de aire o T agua fría.');
    k=drive/D;den=1-d.cp*d.th*k;
    assert(den>0,'El incremento de temperatura calculado no es físicamente positivo.');
    % Cut final enthalpy increment to land exactly at the hot-water inlet.
    de=min(d.dh,d.cp*m*(d.th-tw)/den);dw=k*de;
    dt=(de-d.cp*tw*dw)/(d.cp*(m+dw));
    assert(isfinite(dt) && dt>1e-12,'Incremento de temperatura no válido; no se aplicó valor absoluto.');
    dn=dw/drive;A(row,9:12)=[dw,de,dt,dn];
    h=h+de;w=w+dw;tw=tw+dt;ntu=ntu+dn;
end
A=A(1:row,:);
end

function pvs=psat(t)
% Correlation used in the lecturer's companion incremental spreadsheet.
T=t+273.15;pvs=10.^((2148.496-10.2858.*T)./(35.859-T))/1000;
end
function [w,h,v]=airState(t,rh,p)
pv=rh/100*psat(t);assert(p>pv,'Presión de vapor mayor que presión total.');
w=.62198*pv/(p-pv); h=enthalpy(t,w);v=.287042*(t+273.15)*(1+1.607858*w)/p;
end
function h=enthalpy(t,w)
h=1.006*t+w.*(2501+1.805*t);
end
function [w,h]=satState(t,p)
pv=psat(t);assert(pv<p,'Estado saturado fuera de límites de presión.');
w=.62198*pv/(p-pv);h=enthalpy(t,w);
end
function tw=wetBulb(t,w,h,p,cp)
% Thermodynamic wet bulb: adiabatic saturation with liquid water enthalpy.
lo=-40;hi=t;
for i=1:65
    mid=(lo+hi)/2;[ws,hs]=satState(mid,p);
    if hs-(ws-w)*cp*mid>h,hi=mid;else,lo=mid;end
end
tw=(lo+hi)/2;
end
function rh=rhForWetBulb(t,tw,p)
[ws,hs]=satState(tw,p);
w=(hs-ws*4.186*tw-1.006*t)/(2501+1.805*t-4.186*tw);
rh=100*(p*w/(.62198+w))/psat(t);rh=max(1,min(100,rh));
end

function S=selectCatalogue(M,P,wb,th,tc,flow)
n=height(M);avail=nan(n,1);q=avail;margin=avail;
method=repmat("—",n,1);state=repmat("Sin cobertura",n,1);
ok=false(n,1);rg=th-tc;ap=tc-wb;
for i=1:n
    if M.Estado_nominal(i)~="OK_NOMINAL"
        state(i)="Revisar ficha";continue;
    end
    rows=P(P.ID_modelo==M.ID_modelo(i),:);
    [f,m]=capacityAt(rows,M.Marca(i),wb,rg,ap);
    if ~isfinite(f),continue;end
    avail(i)=f;q(i)=f*1000*4.186*rg/3600;margin(i)=100*(f/flow-1);method(i)=m;
    if f>=flow*(1-1e-8),ok(i)=true;state(i)="Cumple catálogo";
    else,state(i)="Caudal insuficiente";end
end
S=table(M.Marca,M.Modelo,round(avail,3),round(q,2),round(margin,2),...
    M.Pot_motor_kW,state,method,ok,M.ID_modelo,M.Fuente_ID,...
    'VariableNames',{'Marca','Modelo','Caudal_cond_m3h','Q_cond_kW','Margen_pct','Motor_kW','Estado','Metodo','Cumple','ID_modelo','Fuente_ID'});
ranking=2*ones(n,1);ranking(isfinite(avail))=1;ranking(S.Cumple)=0;motor=S.Motor_kW;motor(~isfinite(motor))=inf;
rankMargin=margin;rankMargin(~isfinite(rankMargin))=-inf;
[~,ord]=sortrows([ranking motor -rankMargin],[1 2 3]);S=S(ord,:);
end

function [f,method]=capacityAt(R,brand,wb,rg,ap)
f=NaN;method="—";if isempty(R),return;end
% Exact point, including special CTI conditions (same units as source file).
tol=.015;
ex=abs(R.T_bh_C-wb)<=tol & abs(R.Rango_C-rg)<=tol & abs(R.Aprox_C-ap)<=tol;
ex=ex&isfinite(R.Caudal_m3h)&R.Estado~="NC"&R.Estado~="REVISAR_BALANCE";
if any(ex)
    f=min(R.Caudal_m3h(ex));method="Punto exacto";return;
end
if brand=="FRIOTEK",return;end
% Regular CTI grid: five range/approach points per wet-bulb plane.
if brand=="EVAPCO",nb=9;b0=50;else,nb=8;b0=55;end
B=((b0:5:b0+5*(nb-1))-32)*5/9;
coords=[10 7;10 10;10 12;15 7;15 12]*5/9;
if wb<B(1)-tol||wb>B(end)+tol,return;end
wb=max(B(1),min(B(end),wb));
j=find(B<=wb+1e-8,1,'last');k=find(B>=wb-1e-8,1,'first');
if isempty(j)||isempty(k),return;end
f1=plane(R,j,coords,rg,ap);
if j==k,f=f1;else
    f2=plane(R,k,coords,rg,ap);
    if ~isfinite(f1)||~isfinite(f2),return;end
    f=f1+(f2-f1)*(wb-B(j))/(B(k)-B(j));
end
if isfinite(f),method="Interpolación CTI";end
end
function f=plane(R,j,xy,rg,ap)
f=NaN;v=nan(5,1);
for i=1:5
    ref=(j-1)*5+i;
    ind=find(R.Ref_num==ref & isfinite(R.Caudal_m3h) & R.Estado~="NC",1);
    if ~isempty(ind),v(i)=R.Caudal_m3h(ind);end
end
% Exact vertex; then edges/triangles, using only vertices with nonzero weights.
[dist,i]=min(sum((xy-[rg ap]).^2,2));
if dist<1e-8,f=v(i);return;end
TR=[1 2 4;2 3 5;2 4 5];possible=[];
for t=1:size(TR,1)
    ix=TR(t,:);b=[xy(ix,:)';ones(1,3)]\[rg;ap;1];
    if all(b>=-1e-8)&&all(b<=1+1e-8)
        use=b>1e-8;vv=v(ix);
        if all(isfinite(vv(use))),possible(end+1)=sum(b(use).*vv(use));end %#ok<AGROW>
    end
end
if ~isempty(possible),f=min(possible);end
end

function [M,P]=readCatalogue(path)
% Full Excel table begins B5. Explicit header row prevents title import.
M=readtable(path,'Sheet','Modelos','Range','B5','ReadVariableNames',true);
P=readtable(path,'Sheet','Rendimiento','Range','B5','ReadVariableNames',true);
[M,P]=normaliseCatalogue(M,P);
end
function [M,P]=normaliseCatalogue(M,P)
requiredM={'ID_modelo','Marca','Modelo','Q_nom_kW','Caudal_nom_m3h','Pot_motor_kW','Caudal_aire_m3h',...
'T_entrada_C','T_salida_C','T_bh_C','Altura_mm','Largo_mm','Ancho_mm','Diametro_mm','Peso_oper_kg','Estado_nominal','Fuente_ID','Pagina'};
requiredP={'ID_modelo','Ref_condicion','T_bh_C','Rango_C','Aprox_C','Caudal_m3h','Estado'};
assert(all(ismember(requiredM,M.Properties.VariableNames))&&all(ismember(requiredP,P.Properties.VariableNames)),...
    'Hojas Modelos y Rendimiento deben contener los encabezados del catálogo original en B5.');
for k={'ID_modelo','Marca','Modelo','Estado_nominal','Fuente_ID','Pagina'}
    v=k{1};M.(v)=string(M.(v));
end
for k={'Q_nom_kW','Caudal_nom_m3h','Pot_motor_kW','Caudal_aire_m3h','T_entrada_C','T_salida_C','T_bh_C','Altura_mm','Largo_mm','Ancho_mm','Diametro_mm','Peso_oper_kg'}
    v=k{1};if ~isnumeric(M.(v)),M.(v)=str2double(string(M.(v)));end
end
for k={'ID_modelo','Estado'},v=k{1};P.(v)=string(P.(v));end
P.Ref_num=str2double(string(P.Ref_condicion));
for k={'T_bh_C','Rango_C','Aprox_C','Caudal_m3h'}
    v=k{1};if ~isnumeric(P.(v)),P.(v)=str2double(string(P.(v)));end
end
assert(height(M)>0&&height(P)>0,'El catálogo está vacío.');
assert(numel(unique(M.ID_modelo))==height(M)&&all(ismember(P.ID_modelo,M.ID_modelo)),...
    'Identificadores duplicados o registros huérfanos.');
assert(all(isfinite(P.T_bh_C)&P.Rango_C>0&P.Aprox_C>0),...
    'Hay condiciones térmicas de catálogo inválidas.');
P.Caudal_m3h(P.Caudal_m3h<=0)=NaN;
end

function out=selftest()
r=solveTower(defaults());assert(abs(r.w0-.00901638)<1e-6,'Error de psicrometría.');
assert(abs(r.NTU-.5705714)<.0001&&abs(r.CT-.5680084)<.0001,'Error de NTU o CT.');
assert(abs(r.evap-.1012073)<1e-5&&r.errorEnergy<1e-6&&r.errorW<1e-9,'Error de cierre.');
assert(abs(r.steps.Tw_C(end)-35)<1e-7,'No se alcanzó agua caliente.');
d=defaults();d.dh=.5;rr=solveTower(d);assert(abs(rr.NTU-r.NTU)/r.NTU<.03,'Error de refinamiento.');
[M,P]=embeddedCatalogue();assert(height(M)==72&&height(P)==2212,'Catálogo incompleto.');
assert(sum(P.Estado=="NC")==75&&sum(M.Estado_nominal=="REVISAR_BALANCE")==3,'Estados del catálogo inconsistentes.');
S=selectCatalogue(M,P,(78-32)*5/9,35,(85-32)*5/9,36);assert(any(S.Cumple),'Falla caso nominal comercial.');
% No extrapolation beyond all available conditions.
S2=selectCatalogue(M,P,0,30,20,36);assert(~any(S2.Cumple),'Extrapolación no permitida.');
% Synthetic plane confirms barycentric interpolation and NC exclusion.
T=table((1:5)',[10;20;30;40;50],repmat("TABULADO",5,1),'VariableNames',{'Ref_num','Caudal_m3h','Estado'});
xy=[10 7;10 10;10 12;15 7;15 12]*5/9;
assert(abs(plane(T,1,xy,12.5*5/9,7*5/9)-25)<1e-8,'Falla interpolación de arista.');
T.Caudal_m3h(4)=NaN;assert(isnan(plane(T,1,xy,12.5*5/9,7*5/9)),'Se interpoló un punto NC.');
out=r;out.models=height(M);out.points=height(P);
fprintf('TowerDesign OK | NTU %.5f | CT %.5f | Evap %.2f L/h | %d modelos | %d condiciones\n',...
    r.NTU,r.CT,r.evap*3600,height(M),height(P));
end

function [v,u,l]=resultRows(r)
l={'Presión absoluta','Bulbo húmedo ingreso','Rango','Aproximación','Agua entrada','Agua salida','Aire seco','Volumen específico aire','W1 aire','W2 aire','h1 aire','h2 aire','T aire salida','HR aire salida','Relación L/G','Carga nominal sensible','Calor ganado por aire','Evaporación','Balance relativo'};
v=[r.p r.wb r.range r.ap r.mw r.mwOut r.ma r.v0 r.w0 r.w2 r.h0 r.h2 r.t2 r.rh2 r.ratio r.Qs r.Q r.evap*3600 r.errorEnergy*100];
u={'kPa','°C','°C','°C','kg/s','kg/s','kgas/s','m³/kgas','kgv/kgas','kgv/kgas','kJ/kgas','kJ/kgas','°C','%','kg/kgas','kW','kW','L/h','%'};
end
function s=displayOrND(x)
if isfinite(x),s=sprintf('%.4g',x);else,s='No disponible';end
end
function placeLabel(parent,row,col,name)
u=uilabel(parent,'Text',name,'FontSize',11,'FontColor',[.15 .23 .31]);u.Layout.Row=row;u.Layout.Column=col;
end
function value=metric(parent,name,initial,~)
p=uipanel(parent,'BackgroundColor',[.92 .96 .97],'BorderType','none');
g=uigridlayout(p,[2 1],'RowHeight',{24,'1x'},'Padding',[9 6 9 6],'BackgroundColor',[.92 .96 .97]);
uilabel(g,'Text',name,'FontSize',11,'FontColor',[.25 .36 .41]);
value=uilabel(g,'Text',initial,'FontSize',21,'FontWeight','bold','FontColor',[.05 .35 .43]);
end

function drawPlots(a,b,c,d,r)
s=r.steps;x=s.Tw_C;
cla(a);plot(a,x,s.Ta_C,'-o','MarkerSize',3,'LineWidth',1.8,'Color',[.90 .44 .18]);hold(a,'on');
plot(a,x,x,'LineWidth',1.7,'Color',[.08 .45 .72]);hold(a,'off');
legend(a,{'Aire','Agua'},'Location','northwest');grid(a,'on');title(a,'Temperatura a lo largo de la torre');xlabel(a,'T agua [°C]');ylabel(a,'Temperatura [°C]');
cla(b);plot(b,x,1000*s.Wa_kgkgas,'LineWidth',1.8,'Color',[.03 .53 .51]);hold(b,'on');
plot(b,x,1000*s.Wsw_kgkgas,'--','LineWidth',1.6,'Color',[.10 .39 .65]);hold(b,'off');
legend(b,{'W aire','Ws saturación'},'Location','northwest');grid(b,'on');title(b,'Transferencia de humedad');xlabel(b,'T agua [°C]');ylabel(b,'g vapor/kgas');
cla(c);plot(c,x,s.ha_kJkgas,'LineWidth',1.8,'Color',[.90 .44 .18]);hold(c,'on');
plot(c,x,s.hsw_kJkgas,'--','LineWidth',1.6,'Color',[.10 .39 .65]);hold(c,'off');
legend(c,{'h aire','hs saturación'},'Location','northwest');grid(c,'on');title(c,'Entalpía y fuerza impulsora');xlabel(c,'T agua [°C]');ylabel(c,'kJ/kgas');
cla(d);plot(d,x,s.NTU_acum,'LineWidth',2,'Color',[.03 .53 .51]);grid(d,'on');
title(d,'NTU acumulado');xlabel(d,'T agua [°C]');ylabel(d,'NTU [-]');
end

function drawTower(ax,r,d)
cla(ax);hold(ax,'on');axis(ax,[0 10 0 10]);ax.XTick=[];ax.YTick=[];ax.XColor='none';ax.YColor='none';
ax.PlotBoxAspectRatio=[1 1 1];
steel=[.22 .36 .46];water=[.07 .43 .76];air=[.04 .55 .49];
% Technical schematic, counterflow with fan, drift eliminator, fill and basin.
patch(ax,[2.8 7.2 7 3],[1.2 1.2 7.8 7.8],[.91 .95 .97],'EdgeColor',steel,'LineWidth',2);
patch(ax,[3 7 6.4 3.6],[7.8 7.8 8.55 8.55],[.79 .87 .91],'EdgeColor',steel,'LineWidth',1.5);
patch(ax,[2.6 7.4 7.4 2.6],[.9 .9 1.65 1.65],[.54 .80 .94],'EdgeColor',water,'LineWidth',1.5);
rectangle(ax,'Position',[3.15 3.6 3.7 2.05],'FaceColor',[.75 .85 .87],'EdgeColor',steel,'LineWidth',1.2);
for i=3.25:.4:6.65,plot(ax,[i min(6.8,i+.6)],[3.65 5.6],'Color',[.41 .57 .59],'LineWidth',1);end
for i=3.25:.4:6.65,plot(ax,[i min(6.8,i+.6)],[5.6 3.65],'Color',[.41 .57 .59],'LineWidth',1);end
for i=3.2:.45:6.6,plot(ax,[i i+.15 i+.3],[6.65 6.85 6.65],'Color',steel,'LineWidth',1.4);end
plot(ax,[3.25 6.75],[7.25 7.25],'Color',water,'LineWidth',2);
for i=3.45:.62:6.65
    plot(ax,[i i],[7.25 7.0],'Color',water,'LineWidth',1.2);
    plot(ax,[i-.15 i i+.15],[6.96 7.08 6.96],'Color',water,'LineWidth',1);
end
theta=linspace(0,2*pi,100);plot(ax,5+.65*cos(theta),8.2+.23*sin(theta),'Color',steel,'LineWidth',1.5);
plot(ax,[4.4 5.6],[8.2 8.2],'Color',steel,'LineWidth',3);
arrow(ax,5,8.55,0,1,air);arrow(ax,1.2,2.35,1.6,0,air);arrow(ax,8.8,2.35,-1.6,0,air);
arrow(ax,4.45,2.0,0,1.35,air);arrow(ax,5.65,2.0,0,1.35,air);
arrow(ax,4.35,6.6,0,-.82,water);arrow(ax,5.65,6.6,0,-.82,water);
arrow(ax,8.85,7.25,-1.9,0,water);arrow(ax,7.4,1.15,1.5,0,water);
text(ax,5,9.8,'Aire de salida','FontSize',10,'FontWeight','bold','HorizontalAlignment','center','Color',air);
text(ax,5,8.5,'Ventilador','FontSize',9,'HorizontalAlignment','center','Color',steel,'VerticalAlignment','bottom');
text(ax,5,6.35,'Eliminador de gotas','FontSize',9,'HorizontalAlignment','center','Color',steel);
text(ax,5,4.58,'RELLENO','FontSize',11,'HorizontalAlignment','center','FontWeight','bold','Color',steel,'BackgroundColor',[.83 .90 .91]);
text(ax,5,1.28,'Balsa de agua','FontSize',9,'HorizontalAlignment','center','FontWeight','bold','Color',steel);
text(ax,.15,2.85,'Aire entrada','FontSize',9,'Color',air);text(ax,9.8,7.65,'Agua caliente','FontSize',9,'Color',water,'HorizontalAlignment','right');
text(ax,9.8,.55,'Agua fría','FontSize',9,'Color',water,'HorizontalAlignment','right');
if ~isempty(r)
    text(ax,5,9.35,sprintf('%.1f °C | %.0f %% HR',r.t2,r.rh2),'FontSize',9,'Color',air,'HorizontalAlignment','center');
    text(ax,.15,1.95,sprintf('%.1f °C\n%.0f %% HR\n%.2f kgas/s',d.ta,d.rh,r.ma),'FontSize',9,'Color',air,'VerticalAlignment','top');
    text(ax,9.8,6.9,sprintf('%.1f °C\n%.2f kg/s',d.th,r.mw),'FontSize',9,'Color',water,'HorizontalAlignment','right','VerticalAlignment','top');
    text(ax,9.8,.17,sprintf('%.1f °C | %.2f kg/s',d.tc,r.mwOut),'FontSize',9,'Color',water,'HorizontalAlignment','right');
end
title(ax,'Torre evaporativa a contracorriente','FontSize',11,'Color',steel);hold(ax,'off');
end
function arrow(ax,x,y,dx,dy,c)
quiver(ax,x,y,dx,dy,0,'Color',c,'LineWidth',2,'MaxHeadSize',.65);
end
function t=helpText()
t={'MÉTODO INCREMENTAL — TORRE ABIERTA A CONTRACORRIENTE';...
    'Fuentes: Torre refrigeracion_261104_175849.pdf, p. 1; Torre refrigeracion (1)(1).pdf, p. 19; ejemplo Método iterativo y hoja del curso.';...
    ' ';...
    '1. Presión absoluta en kPa. Si se deja 0, se estima con atmósfera estándar y altitud. En Oruro se usa 65 kPa como referencia del ejercicio; medir para un proyecto real.';...
    '2. W = 0.62198 Pv/(P−Pv); h = 1.006 Ta + W(2501+1.805 Ta); v = 0.287042(Ta+273.15)(1+1.607858 W)/P.';...
    '3. ma = Qa/v; mw = Vw·1000/3600. Densidad del agua aproximada: 1000 kg/m³. Le editable; 0.896 en diapositiva, 0.89814 en ejercicio.';...
    '4. ΔW = Δh / [Le (hsw−h)/(Wsw−W) + (1−Le)(2501+1.805 Tw)]. Valores saturados evaluados a Tw.';...
    '5. Balance: ΔTw = (Δh−Cp Tw ΔW)/{Cp[mw/ma−(W2−W)+ΔW]}. El término +ΔW conserva exactamente la energía por etapa; diferencia de orden superior frente a Euler de la diapositiva.';...
    '6. Iterar W2 hasta que W calculado coincida; reducir el último Δh para alcanzar Tw entrada. NTU = Σ ΔW/(Wsw−W), CT = NTU/(mw/ma).';...
    '7. Q sensible = mw Cp (Th−Tc); Q aire = ma(h2−h1). Q aire incluye la entalpía del agua evaporada. Evaporación = ma(W2−W1).';...
    '8. El NTU depende del tamaño de paso. Reducir Δh para comprobar refinamiento. No se fuerza la solución si la fuerza impulsora o el caudal local son no positivos.';...
    ' ';...
    'CATÁLOGO COMERCIAL';...
    'Base integrada de 72 modelos / 2212 registros: FRIOTEK 22, EVAPCO 30, BAC 20. Fuentes en Base_Datos_Torres_FRIOTEK_EVAPCO_BAC.xlsx.';...
    'Selección: coincidencias exactas o interpolación de tablas CTI sin extrapolar ni rellenar NC. FRIOTEK dispone solo de puntos nominales. Se excluyen las tres fichas con balance inconsistente.';...
    'La capacidad tabulada es para las condiciones del fabricante y no incorpora corrección de altitud. La comparación de potencia es nominal mecánica, no consumo eléctrico real.';...
    'La preselección no certifica la torre, relleno, altura, dimensiones constructivas, adaptación eléctrica, pérdidas por arrastre/purga ni disponibilidad. Validar con fabricante.';...
    ' ';...
    'PRUEBA DE REFERENCIA';...
    'Ta 18 °C, HR 45 %, P 65 kPa, agua 35/25 °C, 24.12 m³/h, aire 8.7 m³/s, Le 0.89814, Δh 4. NTU ≈ 0.57057, CT ≈ 0.56801, evaporación ≈ 364.35 L/h.';...
    'Para repetir en la consola: TowerDesign(''test''). Para cálculo sin GUI: d = TowerDesign(''defaults''); r = TowerDesign(''calculate'',d);';...
    'Los resultados se verifican por cierre del balance y refinamiento. La hoja del ejemplo sumaba Wsw en vez de ΔW/(Wsw−W); aquí se corrige.'};
end

function [M,P]=embeddedCatalogue()
% Snapshot from the validated commercial Excel workbook, all original columns.
mc={
    'FRIOTEK_FTB-N-05','FRIOTEK','FTB-N-05','Botella','Contracorriente','Inducido',22.6785,3.9,0.12428,NaN,37,32,27,5,5,NaN,1318,NaN,NaN,750,35,85,1,0.16666666666666666,500,40,19500,'kcal/h',65,'L/min','Publicado',22.6785,0,'OK_NOMINAL','FR-01','Tabla web','Conexiones de entrada/salida de catálogo.';
    'FRIOTEK_FTB-N-10','FRIOTEK','FTB-N-10','Botella','Contracorriente','Inducido',45.357,7.8,0.18642,NaN,37,32,27,5,5,NaN,1563,NaN,NaN,860,45,130,1,0.25,500,40,39000,'kcal/h',130,'L/min','Publicado',45.357,0,'OK_NOMINAL','FR-01','Tabla web','Conexiones de entrada/salida de catálogo.';
    'FRIOTEK_FTB-N-15','FRIOTEK','FTB-N-15','Botella','Contracorriente','Inducido',68.0355,11.7,0.18642,NaN,37,32,27,5,5,NaN,1773,NaN,NaN,1165,66,210,1,0.25,600,50,58500,'kcal/h',195,'L/min','Publicado',68.0355,0,'OK_NOMINAL','FR-01','Tabla web','Conexiones de entrada/salida de catálogo.';
    'FRIOTEK_FTB-N-20','FRIOTEK','FTB-N-20','Botella','Contracorriente','Inducido',90.714,15.6,0.37285,NaN,37,32,27,5,5,NaN,1773,NaN,NaN,1165,90,260,1,0.5,600,50,78000,'kcal/h',260,'L/min','Publicado',90.714,0,'OK_NOMINAL','FR-01','Tabla web','Conexiones de entrada/salida de catálogo.';
    'FRIOTEK_FTB-N-25','FRIOTEK','FTB-N-25','Botella','Contracorriente','Inducido',113.3925,19.5,0.7457,NaN,37,32,27,5,5,NaN,1795,NaN,NaN,1440,137,505,1,1,700,65,97500,'kcal/h',325,'L/min','Publicado',113.3925,0,'OK_NOMINAL','FR-01','Tabla web','Conexiones de entrada/salida de catálogo.';
    'FRIOTEK_FTB-N-30','FRIOTEK','FTB-N-30','Botella','Contracorriente','Inducido',136.071,23.4,0.7457,NaN,37,32,27,5,5,NaN,1795,NaN,NaN,1440,144,522,1,1,700,65,117000,'kcal/h',390,'L/min','Publicado',136.071,0,'OK_NOMINAL','FR-01','Tabla web','Conexiones de entrada/salida de catálogo.';
    'FRIOTEK_FTB-N-40','FRIOTEK','FTB-N-40','Botella','Contracorriente','Inducido',181.428,31.2,0.7457,NaN,37,32,27,5,5,NaN,1775,NaN,NaN,1560,185,577,1,1,700,65,156000,'kcal/h',520,'L/min','Publicado',181.428,0,'OK_NOMINAL','FR-01','Tabla web','Conexiones de entrada/salida de catálogo.';
    'FRIOTEK_FTB-N-50','FRIOTEK','FTB-N-50','Botella','Contracorriente','Inducido',226.785,39,1.4914,NaN,37,32,27,5,5,NaN,1845,NaN,NaN,1800,228,650,1,2,900,80,195000,'kcal/h',650,'L/min','Publicado',226.785,0,'OK_NOMINAL','FR-01','Tabla web','Conexiones de entrada/salida de catálogo.';
    'FRIOTEK_FTB-N-60','FRIOTEK','FTB-N-60','Botella','Contracorriente','Inducido',272.142,46.8,1.4914,NaN,37,32,27,5,5,NaN,1845,NaN,NaN,1800,277,719,1,2,900,80,234000,'kcal/h',780,'L/min','Publicado',272.142,0,'OK_NOMINAL','FR-01','Tabla web','Conexiones de entrada/salida de catálogo.';
    'FRIOTEK_FTB-N-70','FRIOTEK','FTB-N-70','Botella','Contracorriente','Inducido',317.499,54.6,1.4914,NaN,37,32,27,5,5,NaN,2140,NaN,NaN,1900,337,798,1,2,1200,100,273000,'kcal/h',910,'L/min','Publicado',317.499,0,'OK_NOMINAL','FR-01','Tabla web','Conexiones de entrada/salida de catálogo.';
    'FRIOTEK_FTB-N-80','FRIOTEK','FTB-N-80','Botella','Contracorriente','Inducido',362.856,62.4,1.4914,NaN,37,32,27,5,5,NaN,1980,NaN,NaN,2140,352,982,1,2,1200,100,312000,'kcal/h',1040,'L/min','Publicado',362.856,0,'OK_NOMINAL','FR-01','Tabla web','Conexiones de entrada/salida de catálogo.';
    'FRIOTEK_FTB-N-100','FRIOTEK','FTB-N-100','Botella','Contracorriente','Inducido',453.57,78,2.2371,NaN,37,32,27,5,5,NaN,2365,NaN,NaN,2410,474,1205,1,3,1500,125,390000,'kcal/h',1300,'L/min','Publicado',453.57,0,'OK_NOMINAL','FR-01','Tabla web','Conexiones de entrada/salida de catálogo.';
    'FRIOTEK_FTM-M1-050','FRIOTEK','FTM-M1-050','Modular estándar','Contracorriente','Inducido',226.785,39,1.4914,NaN,37,32,27,5,5,NaN,2252,1520,1520,NaN,490,980,1,2,900,80,195000,'kcal/h',650,'L/min','Publicado (total)',226.785,0,'OK_NOMINAL','FR-02','Tabla modular estándar','Caudal y HP totales; diámetro de conexión según ficha.';
    'FRIOTEK_FTM-M1-100','FRIOTEK','FTM-M1-100','Modular estándar','Contracorriente','Inducido',453.57,78,2.2371,NaN,37,32,27,5,5,NaN,3850,2130,2130,NaN,730,1580,1,3,1500,100,390000,'kcal/h',1300,'L/min','Publicado (total)',453.57,0,'OK_NOMINAL','FR-02','Tabla modular estándar','Caudal y HP totales; diámetro de conexión según ficha.';
    'FRIOTEK_FTM-M2-100','FRIOTEK','FTM-M2-100','Modular estándar','Contracorriente','Inducido',907.14,156,4.4742,NaN,37,32,27,5,5,NaN,3850,3590,2130,NaN,1410,2960,2,6,1500,100,780000,'kcal/h',2600,'L/min','Publicado (total)',907.14,0,'OK_NOMINAL','FR-02','Tabla modular estándar','Caudal y HP totales; diámetro de conexión según ficha.';
    'FRIOTEK_FTM-M3-100','FRIOTEK','FTM-M3-100','Modular estándar','Contracorriente','Inducido',1360.71,234,6.7113,NaN,37,32,27,5,5,NaN,3850,5790,2130,NaN,2090,4340,3,9,1500,100,1170000,'kcal/h',3900,'L/min','Publicado (total)',1360.71,0,'OK_NOMINAL','FR-02','Tabla modular estándar','Caudal y HP totales; diámetro de conexión según ficha.';
    'FRIOTEK_FTM-M4-100','FRIOTEK','FTM-M4-100','Modular estándar','Contracorriente','Inducido',1814.28,312,8.9484,NaN,37,32,27,5,5,NaN,3850,7620,2130,NaN,2770,5720,4,12,1500,100,1560000,'kcal/h',5200,'L/min','Publicado (total)',1814.28,0,'OK_NOMINAL','FR-02','Tabla modular estándar','Caudal y HP totales; diámetro de conexión según ficha.';
    'FRIOTEK_FTM-H1-050','FRIOTEK','FTM-H1-050','Modular alta T','Contracorriente','Inducido',697.8,24,1.4914,NaN,60,35,27,25,8,NaN,2252,1520,1520,NaN,490,980,1,2,900,80,600000,'kcal/h',400,'L/min','Publicado (total)',697.8,0,'OK_NOMINAL','FR-02','Tabla alta temperatura','Caudal y HP totales; diámetro de conexión según ficha.';
    'FRIOTEK_FTM-H1-100','FRIOTEK','FTM-H1-100','Modular alta T','Contracorriente','Inducido',1378.155,47.4,2.2371,NaN,60,35,27,25,8,NaN,3850,2130,2130,NaN,730,1580,1,3,1500,100,1185000,'kcal/h',790,'L/min','Publicado (total)',1378.155,0,'OK_NOMINAL','FR-02','Tabla alta temperatura','Caudal y HP totales; diámetro de conexión según ficha.';
    'FRIOTEK_FTM-H2-100','FRIOTEK','FTM-H2-100','Modular alta T','Contracorriente','Inducido',2756.31,84,4.4742,NaN,60,35,27,25,8,NaN,3850,3590,2130,NaN,1410,2960,2,6,1500,100,2370000,'kcal/h',1400,'L/min','Publicado (total)',2442.3,-0.11392,'REVISAR_BALANCE','FR-02','Tabla alta temperatura','Capacidad y caudal originales no concuerdan con balance. Solicitar aclaración.';
    'FRIOTEK_FTM-H3-100','FRIOTEK','FTM-H3-100','Modular alta T','Contracorriente','Inducido',4134.465,126,6.7113,NaN,60,35,27,25,8,NaN,3850,5790,2130,NaN,2090,4340,3,9,1500,100,3555000,'kcal/h',2100,'L/min','Publicado (total)',3663.45,-0.11392,'REVISAR_BALANCE','FR-02','Tabla alta temperatura','Capacidad y caudal originales no concuerdan con balance. Solicitar aclaración.';
    'FRIOTEK_FTM-H4-100','FRIOTEK','FTM-H4-100','Modular alta T','Contracorriente','Inducido',5512.62,168,8.9484,NaN,60,35,27,25,8,NaN,3850,7620,2130,NaN,2770,5720,4,12,1500,100,4740000,'kcal/h',2800,'L/min','Publicado (total)',4884.6,-0.11392,'REVISAR_BALANCE','FR-02','Tabla alta temperatura','Capacidad y caudal originales no concuerdan con balance. Solicitar aclaración.';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','AT','Contracorriente','Inducido',145.07018,22.48535,1.4914,16310.50364,35,29.44444,25.55556,5.55556,3.88889,NaN,2908.3,1216.025,1365.25,NaN,489.87976,775.64295,1,2,NaN,101.6,33,'ton torre',99,'USGPM','3 USGPM/ton nominal',145.28032,0.00145,'OK_NOMINAL','EV-01','Impresa 3 / PDF 4','Peso de embarque; dimensiones del plano de catálogo. No usar para obra sin plano certificado.';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','AT','Contracorriente','Inducido',171.44658,26.57359,2.2371,18519.21767,35,29.44444,25.55556,5.55556,3.88889,NaN,2908.3,1216.025,1365.25,NaN,512.55938,798.32257,1,3,NaN,101.6,39,'ton torre',117,'USGPM','3 USGPM/ton nominal',171.69492,0.00145,'OK_NOMINAL','EV-01','Impresa 3 / PDF 4','Peso de embarque; dimensiones del plano de catálogo. No usar para obra sin plano certificado.';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','AT','Contracorriente','Inducido',162.65444,25.21084,1.4914,16140.60256,35,29.44444,25.55556,5.55556,3.88889,NaN,3213.1,1216.025,1365.25,NaN,526.16715,811.93034,1,2,NaN,101.6,37,'ton torre',111,'USGPM','3 USGPM/ton nominal',162.89005,0.00145,'OK_NOMINAL','EV-01','Impresa 3 / PDF 4','Peso de embarque; dimensiones del plano de catálogo. No usar para obra sin plano certificado.';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','AT','Contracorriente','Inducido',189.03084,29.29909,2.2371,18179.41551,35,29.44444,25.55556,5.55556,3.88889,NaN,3213.1,1216.025,1365.25,NaN,548.84677,834.60996,1,3,NaN,101.6,43,'ton torre',129,'USGPM','3 USGPM/ton nominal',189.30466,0.00145,'OK_NOMINAL','EV-01','Impresa 3 / PDF 4','Peso de embarque; dimensiones del plano de catálogo. No usar para obra sin plano certificado.';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','AT','Contracorriente','Inducido',250.57576,38.83832,2.2371,25994.86517,35,29.44444,25.55556,5.55556,3.88889,NaN,2908.3,1825.625,1365.25,NaN,630.49339,1093.15761,1,3,NaN,101.6,57,'ton torre',171,'USGPM','3 USGPM/ton nominal',250.93873,0.00145,'OK_NOMINAL','EV-01','Impresa 3 / PDF 4','Peso de embarque; dimensiones del plano de catálogo. No usar para obra sin plano certificado.';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','AT','Contracorriente','Inducido',294.53643,45.65207,3.7285,30582.19432,35,29.44444,25.55556,5.55556,3.88889,NaN,2908.3,1825.625,1365.25,NaN,639.56524,1102.22946,1,5,NaN,101.6,67,'ton torre',201,'USGPM','3 USGPM/ton nominal',294.96307,0.00145,'OK_NOMINAL','EV-01','Impresa 3 / PDF 4','Peso de embarque; dimensiones del plano de catálogo. No usar para obra sin plano certificado.';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','AT','Contracorriente','Inducido',281.34823,43.60794,2.2371,25655.06301,35,29.44444,25.55556,5.55556,3.88889,NaN,3213.1,1825.625,1365.25,NaN,675.85263,1138.51685,1,3,NaN,101.6,64,'ton torre',192,'USGPM','3 USGPM/ton nominal',281.75577,0.00145,'OK_NOMINAL','EV-01','Impresa 3 / PDF 4','Peso de embarque; dimensiones del plano de catálogo. No usar para obra sin plano certificado.';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','AT','Contracorriente','Inducido',325.30889,50.42168,3.7285,30072.49108,35,29.44444,25.55556,5.55556,3.88889,NaN,3213.1,1825.625,1365.25,NaN,684.92448,1147.5887,1,5,NaN,101.6,74,'ton torre',222,'USGPM','3 USGPM/ton nominal',325.78011,0.00145,'OK_NOMINAL','EV-01','Impresa 3 / PDF 4','Peso de embarque; dimensiones del plano de catálogo. No usar para obra sin plano certificado.';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','AT','Contracorriente','Inducido',391.24988,60.6423,2.2371,38397.64398,35,29.44444,25.55556,5.55556,3.88889,NaN,3257.55,1825.625,2578.1,NaN,1397.0645,2322.39293,1,3,NaN,152.39999999999998,89,'ton torre',267,'USGPM','3 USGPM/ton nominal',391.81662,0.00145,'OK_NOMINAL','EV-01','Impresa 16 / PDF 17','Peso de embarque; dimensiones del plano de catálogo. No usar para obra sin plano certificado.';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','AT','Contracorriente','Inducido',492.3594,76.3139,3.7285,45023.78608,35,29.44444,25.55556,5.55556,3.88889,NaN,3257.55,1825.625,2578.1,NaN,1424.28004,2349.60848,1,5,NaN,152.39999999999998,112,'ton torre',336,'USGPM','3 USGPM/ton nominal',493.0726,0.00145,'OK_NOMINAL','EV-01','Impresa 16 / PDF 17','Peso de embarque; dimensiones del plano de catálogo. No usar para obra sin plano certificado.';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','AT','Contracorriente','Inducido',540.71612,83.80902,5.59275,51310.12602,35,29.44444,25.55556,5.55556,3.88889,NaN,3257.55,1825.625,2578.1,NaN,1442.42374,2367.75217,1,7.5,NaN,152.39999999999998,123,'ton torre',369,'USGPM','3 USGPM/ton nominal',541.49937,0.00145,'OK_NOMINAL','EV-01','Impresa 16 / PDF 17','Peso de embarque; dimensiones del plano de catálogo. No usar para obra sin plano certificado.';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','AT','Contracorriente','Inducido',444.00267,68.81879,2.2371,37718.03966,35,29.44444,25.55556,5.55556,3.88889,NaN,3562.35,1825.625,2578.1,NaN,1487.78297,2413.11141,1,3,NaN,152.39999999999998,101,'ton torre',303,'USGPM','3 USGPM/ton nominal',444.64582,0.00145,'OK_NOMINAL','EV-01','Impresa 16 / PDF 17','Peso de embarque; dimensiones del plano de catálogo. No usar para obra sin plano certificado.';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','AT','Contracorriente','Inducido',545.11219,84.49039,3.7285,44344.18176,35,29.44444,25.55556,5.55556,3.88889,NaN,3562.35,1825.625,2578.1,NaN,1514.99852,2440.32695,1,5,NaN,152.39999999999998,124,'ton torre',372,'USGPM','3 USGPM/ton nominal',545.9018,0.00145,'OK_NOMINAL','EV-01','Impresa 16 / PDF 17','Peso de embarque; dimensiones del plano de catálogo. No usar para obra sin plano certificado.';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','AT','Contracorriente','Inducido',606.65712,94.02963,5.59275,50460.62063,35,29.44444,25.55556,5.55556,3.88889,NaN,3562.35,1825.625,2578.1,NaN,1533.14221,2458.47065,1,7.5,NaN,152.39999999999998,138,'ton torre',414,'USGPM','3 USGPM/ton nominal',607.53588,0.00145,'OK_NOMINAL','EV-01','Impresa 16 / PDF 17','Peso de embarque; dimensiones del plano de catálogo. No usar para obra sin plano certificado.';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','AT','Contracorriente','Inducido',659.40991,102.20612,7.457,55217.85085,35,29.44444,25.55556,5.55556,3.88889,NaN,3562.35,1825.625,2578.1,NaN,1546.74998,2472.07842,1,10,NaN,152.39999999999998,150,'ton torre',450,'USGPM','3 USGPM/ton nominal',660.36509,0.00145,'OK_NOMINAL','EV-01','Impresa 16 / PDF 17','Peso de embarque; dimensiones del plano de catálogo. No usar para obra sin plano certificado.';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','AT','Contracorriente','Inducido',479.1712,74.26978,2.2371,37208.33642,35,29.44444,25.55556,5.55556,3.88889,NaN,3867.15,1825.625,2578.1,NaN,1587.5733,2512.90173,1,3,NaN,152.39999999999998,109,'ton torre',327,'USGPM','3 USGPM/ton nominal',479.8653,0.00145,'OK_NOMINAL','EV-01','Impresa 16 / PDF 17','Peso de embarque; dimensiones del plano de catálogo. No usar para obra sin plano certificado.';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','AT','Contracorriente','Inducido',571.48859,88.57864,3.7285,43664.57744,35,29.44444,25.55556,5.55556,3.88889,NaN,3867.15,1825.625,2578.1,NaN,1614.78884,2540.11727,1,5,NaN,152.39999999999998,130,'ton torre',390,'USGPM','3 USGPM/ton nominal',572.31641,0.00145,'OK_NOMINAL','EV-01','Impresa 16 / PDF 17','Peso de embarque; dimensiones del plano de catálogo. No usar para obra sin plano certificado.';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','AT','Contracorriente','Inducido',628.63745,97.4365,5.59275,49611.11523,35,29.44444,25.55556,5.55556,3.88889,NaN,3867.15,1825.625,2578.1,NaN,1632.93253,2558.26097,1,7.5,NaN,152.39999999999998,143,'ton torre',429,'USGPM','3 USGPM/ton nominal',629.54805,0.00145,'OK_NOMINAL','EV-01','Impresa 16 / PDF 17','Peso de embarque; dimensiones del plano de catálogo. No usar para obra sin plano certificado.';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','AT','Contracorriente','Inducido',690.18237,106.97574,7.457,54368.34546,35,29.44444,25.55556,5.55556,3.88889,NaN,3867.15,1825.625,2578.1,NaN,1646.5403,2571.86874,1,10,NaN,152.39999999999998,157,'ton torre',471,'USGPM','3 USGPM/ton nominal',691.18212,0.00145,'OK_NOMINAL','EV-01','Impresa 16 / PDF 17','Peso de embarque; dimensiones del plano de catálogo. No usar para obra sin plano certificado.';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','AT','Contracorriente','Inducido',751.72729,116.51497,11.1855,61843.99296,35,29.44444,25.55556,5.55556,3.88889,NaN,3867.15,1825.625,2578.1,NaN,1678.29177,2603.6202,1,15,NaN,152.39999999999998,171,'ton torre',513,'USGPM','3 USGPM/ton nominal',752.8162,0.00145,'OK_NOMINAL','EV-01','Impresa 16 / PDF 17','Peso de embarque; dimensiones del plano de catálogo. No usar para obra sin plano certificado.';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','AT','Contracorriente','Inducido',487.96333,75.63253,2.2371,37887.94074,35,29.44444,25.55556,5.55556,3.88889,NaN,4171.95,1825.625,2578.1,NaN,1626.12865,2551.45708,1,3,NaN,152.39999999999998,111,'ton torre',333,'USGPM','3 USGPM/ton nominal',488.67016,0.00145,'OK_NOMINAL','EV-01','Impresa 16 / PDF 17','Peso de embarque; dimensiones del plano de catálogo. No usar para obra sin plano certificado.';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','AT','Contracorriente','Inducido',580.28072,89.94138,3.7285,44514.08284,35,29.44444,25.55556,5.55556,3.88889,NaN,4171.95,1825.625,2578.1,NaN,1653.34419,2578.67262,1,5,NaN,152.39999999999998,132,'ton torre',396,'USGPM','3 USGPM/ton nominal',581.12128,0.00145,'OK_NOMINAL','EV-01','Impresa 16 / PDF 17','Peso de embarque; dimensiones del plano de catálogo. No usar para obra sin plano certificado.';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','AT','Contracorriente','Inducido',637.42958,98.79925,5.59275,50630.52171,35,29.44444,25.55556,5.55556,3.88889,NaN,4171.95,1825.625,2578.1,NaN,1671.48788,2596.81632,1,7.5,NaN,152.39999999999998,145,'ton torre',435,'USGPM','3 USGPM/ton nominal',638.35292,0.00145,'OK_NOMINAL','EV-01','Impresa 16 / PDF 17','Peso de embarque; dimensiones del plano de catálogo. No usar para obra sin plano certificado.';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','AT','Contracorriente','Inducido',698.9745,108.33849,7.457,55387.75193,35,29.44444,25.55556,5.55556,3.88889,NaN,4171.95,1825.625,2578.1,NaN,1685.09565,2610.42409,1,10,NaN,152.39999999999998,159,'ton torre',477,'USGPM','3 USGPM/ton nominal',699.98699,0.00145,'OK_NOMINAL','EV-01','Impresa 16 / PDF 17','Peso de embarque; dimensiones del plano de catálogo. No usar para obra sin plano certificado.';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','AT','Contracorriente','Inducido',764.91549,118.5591,11.1855,63033.30051,35,29.44444,25.55556,5.55556,3.88889,NaN,4171.95,1825.625,2578.1,NaN,1716.84712,2642.17556,1,15,NaN,152.39999999999998,174,'ton torre',522,'USGPM','3 USGPM/ton nominal',766.0235,0.00145,'OK_NOMINAL','EV-01','Impresa 16 / PDF 17','Peso de embarque; dimensiones del plano de catálogo. No usar para obra sin plano certificado.';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','AT','Contracorriente','Inducido',501.15153,77.67665,2.2371,37208.33642,35,29.44444,25.55556,5.55556,3.88889,NaN,4476.75,1825.625,2578.1,NaN,1732.72285,2658.05129,1,3,NaN,152.39999999999998,114,'ton torre',342,'USGPM','3 USGPM/ton nominal',501.87747,0.00145,'OK_NOMINAL','EV-01','Impresa 16 / PDF 17','Peso de embarque; dimensiones del plano de catálogo. No usar para obra sin plano certificado.';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','AT','Contracorriente','Inducido',597.86498,92.66688,3.7285,43664.57744,35,29.44444,25.55556,5.55556,3.88889,NaN,4476.75,1825.625,2578.1,NaN,1759.9384,2685.26683,1,5,NaN,152.39999999999998,136,'ton torre',408,'USGPM','3 USGPM/ton nominal',598.73101,0.00145,'OK_NOMINAL','EV-01','Impresa 16 / PDF 17','Peso de embarque; dimensiones del plano de catálogo. No usar para obra sin plano certificado.';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','AT','Contracorriente','Inducido',655.01384,101.52474,5.59275,49781.01631,35,29.44444,25.55556,5.55556,3.88889,NaN,4476.75,1825.625,2578.1,NaN,1778.08209,2703.41053,1,7.5,NaN,152.39999999999998,149,'ton torre',447,'USGPM','3 USGPM/ton nominal',655.96265,0.00145,'OK_NOMINAL','EV-01','Impresa 16 / PDF 17','Peso de embarque; dimensiones del plano de catálogo. No usar para obra sin plano certificado.';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','AT','Contracorriente','Inducido',716.55877,111.06398,7.457,54368.34546,35,29.44444,25.55556,5.55556,3.88889,NaN,4476.75,1825.625,2578.1,NaN,1791.68986,2717.0183,1,10,NaN,152.39999999999998,163,'ton torre',489,'USGPM','3 USGPM/ton nominal',717.59673,0.00145,'OK_NOMINAL','EV-01','Impresa 16 / PDF 17','Peso de embarque; dimensiones del plano de catálogo. No usar para obra sin plano certificado.';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','AT','Contracorriente','Inducido',782.49976,121.28459,11.1855,61843.99296,35,29.44444,25.55556,5.55556,3.88889,NaN,4476.75,1825.625,2578.1,NaN,1823.44133,2748.76976,1,15,NaN,152.39999999999998,178,'ton torre',534,'USGPM','3 USGPM/ton nominal',783.63324,0.00145,'OK_NOMINAL','EV-01','Impresa 16 / PDF 17','Peso de embarque; dimensiones del plano de catálogo. No usar para obra sin plano certificado.';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','FXT','Cruzado','Forzado',202.21904,31.34321,1.11855,24635.65654,35,29.44444,25.55556,5.55556,3.88889,NaN,2235.2,1854.2,2387.6,NaN,544.31084,1415.20819,NaN,1.5,NaN,152.39999999999998,46,'ton torre',138,'USGPM','3 USGPM/ton nominal',202.51196,0.00145,'OK_NOMINAL','BA-01','PDF 1','Potencia instalada publicada; número de ventiladores no extraído.';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','FXT','Cruzado','Forzado',219.8033,34.06871,1.4914,27184.17273,35,29.44444,25.55556,5.55556,3.88889,NaN,2235.2,1854.2,2387.6,NaN,548.84677,1419.74412,NaN,2,NaN,152.39999999999998,50,'ton torre',150,'USGPM','3 USGPM/ton nominal',220.1217,0.00145,'OK_NOMINAL','BA-01','PDF 1','Potencia instalada publicada; número de ventiladores no extraído.';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','FXT','Cruzado','Forzado',254.97183,39.5197,2.2371,31431.69972,35,29.44444,25.55556,5.55556,3.88889,NaN,2235.2,1854.2,2387.6,NaN,553.38269,1424.28004,NaN,3,NaN,152.39999999999998,58,'ton torre',174,'USGPM','3 USGPM/ton nominal',255.34117,0.00145,'OK_NOMINAL','BA-01','PDF 1','Potencia instalada publicada; número de ventiladores no extraído.';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','FXT','Cruzado','Forzado',298.93249,46.33344,3.7285,36868.53426,35,29.44444,25.55556,5.55556,3.88889,NaN,2235.2,1854.2,2387.6,NaN,557.91862,1428.81597,NaN,5,NaN,152.39999999999998,68,'ton torre',204,'USGPM','3 USGPM/ton nominal',299.36551,0.00145,'OK_NOMINAL','BA-01','PDF 1','Potencia instalada publicada; número de ventiladores no extraído.';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','FXT','Cruzado','Forzado',281.34823,43.60794,1.4914,31941.40296,35,29.44444,25.55556,5.55556,3.88889,NaN,2540,1854.2,2235.2,NaN,775.64295,1914.1598,NaN,2,NaN,203.2,64,'ton torre',192,'USGPM','3 USGPM/ton nominal',281.75577,0.00145,'OK_NOMINAL','BA-01','PDF 1','Potencia instalada publicada; número de ventiladores no extraído.';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','FXT','Cruzado','Forzado',325.30889,50.42168,2.2371,37038.43534,35,29.44444,25.55556,5.55556,3.88889,NaN,2540,1854.2,2235.2,NaN,780.17888,1918.69573,NaN,3,NaN,203.2,74,'ton torre',222,'USGPM','3 USGPM/ton nominal',325.78011,0.00145,'OK_NOMINAL','BA-01','PDF 1','Potencia instalada publicada; número de ventiladores no extraído.';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','FXT','Cruzado','Forzado',382.45775,59.27955,3.7285,43494.67637,35,29.44444,25.55556,5.55556,3.88889,NaN,2540,1854.2,2235.2,NaN,784.7148,1923.23165,NaN,5,NaN,203.2,87,'ton torre',261,'USGPM','3 USGPM/ton nominal',383.01175,0.00145,'OK_NOMINAL','BA-01','PDF 1','Potencia instalada publicada; número de ventiladores no extraído.';
    'BAC_FXT-0706B-J','BAC','FXT-0706B-J','FXT','Cruzado','Forzado',417.62627,64.73054,5.59275,49441.21415,35,29.44444,25.55556,5.55556,3.88889,NaN,2540,1854.2,2235.2,NaN,802.85849,1941.37534,NaN,7.5,NaN,203.2,95,'ton torre',285,'USGPM','3 USGPM/ton nominal',418.23122,0.00145,'OK_NOMINAL','BA-01','PDF 1','CTI parcial: últimas 4 referencias identificadas, las demás omitidas por pérdida de alineación.';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','FXT','Cruzado','Forzado',426.41841,66.09329,2.2371,48421.80767,35,29.44444,25.55556,5.55556,3.88889,NaN,2540,2794,2235.2,NaN,988.83137,2739.69791,NaN,3,NaN,203.2,97,'ton torre',291,'USGPM','3 USGPM/ton nominal',427.03609,0.00145,'OK_NOMINAL','BA-01','PDF 1','Potencia instalada publicada; número de ventiladores no extraído.';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','FXT','Cruzado','Forzado',505.5476,78.35802,3.7285,57596.46597,35,29.44444,25.55556,5.55556,3.88889,NaN,2540,2794,2235.2,NaN,1006.97506,2757.84161,NaN,5,NaN,203.2,115,'ton torre',345,'USGPM','3 USGPM/ton nominal',506.2799,0.00145,'OK_NOMINAL','BA-01','PDF 1','Potencia instalada publicada; número de ventiladores no extraído.';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','FXT','Cruzado','Forzado',571.48859,88.57864,5.59275,65072.11347,35,29.44444,25.55556,5.55556,3.88889,NaN,2540,2794,2235.2,NaN,1025.11876,2775.9853,NaN,7.5,NaN,203.2,130,'ton torre',390,'USGPM','3 USGPM/ton nominal',572.31641,0.00145,'OK_NOMINAL','BA-01','PDF 1','Potencia instalada publicada; número de ventiladores no extraído.';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','FXT','Cruzado','Forzado',597.86498,92.66688,7.457,71018.65125,35,29.44444,25.55556,5.55556,3.88889,NaN,2540,2794,2235.2,NaN,1043.26245,2794.129,NaN,10,NaN,203.2,136,'ton torre',408,'USGPM','3 USGPM/ton nominal',598.73101,0.00145,'OK_NOMINAL','BA-01','PDF 1','Potencia instalada publicada; número de ventiladores no extraído.';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','FXT','Cruzado','Forzado',615.44925,95.39238,3.7285,69319.64046,35,29.44444,25.55556,5.55556,3.88889,NaN,2540,3683,2235.2,NaN,1288.20233,3624.20304,NaN,5,NaN,203.2,140,'ton torre',420,'USGPM','3 USGPM/ton nominal',616.34075,0.00145,'OK_NOMINAL','BA-01','PDF 1','Potencia instalada publicada; número de ventiladores no extraído.';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','FXT','Cruzado','Forzado',703.37057,109.01986,5.59275,80023.40847,35,29.44444,25.55556,5.55556,3.88889,NaN,2540,3683,2235.2,NaN,1306.34603,3642.34673,NaN,7.5,NaN,203.2,160,'ton torre',480,'USGPM','3 USGPM/ton nominal',704.38942,0.00145,'OK_NOMINAL','BA-01','PDF 1','Potencia instalada publicada; número de ventiladores no extraído.';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','FXT','Cruzado','Forzado',769.31156,119.24047,7.457,87499.05597,35,29.44444,25.55556,5.55556,3.88889,NaN,2540,3683,2235.2,NaN,1324.48972,3660.49043,NaN,10,NaN,203.2,175,'ton torre',525,'USGPM','3 USGPM/ton nominal',770.42593,0.00145,'OK_NOMINAL','BA-01','PDF 1','Potencia instalada publicada; número de ventiladores no extraído.';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','FXT','Cruzado','Forzado',844.04468,130.82383,11.1855,100071.73586,35,29.44444,25.55556,5.55556,3.88889,NaN,2540,3683,2235.2,NaN,1347.16934,3683.17004,NaN,15,NaN,203.2,192,'ton torre',576,'USGPM','3 USGPM/ton nominal',845.26731,0.00145,'OK_NOMINAL','BA-01','PDF 1','Potencia instalada publicada; número de ventiladores no extraído.';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','FXT','Cruzado','Forzado',866.02501,134.2307,5.59275,86989.35273,35,29.44444,25.55556,5.55556,3.88889,NaN,3352.8,3683,2235.2,NaN,1596.64514,4254.69643,NaN,7.5,NaN,203.2,197,'ton torre',591,'USGPM','3 USGPM/ton nominal',867.27948,0.00145,'OK_NOMINAL','BA-01','PDF 1','Potencia instalada publicada; número de ventiladores no extraído.';
    'BAC_FXT-0712C-K','BAC','FXT-0712C-K','FXT','Cruzado','Forzado',949.55027,147.17681,7.457,95824.20887,35,29.44444,25.55556,5.55556,3.88889,NaN,3352.8,3683,2235.2,NaN,1614.78884,4272.84013,NaN,10,NaN,203.2,216,'ton torre',648,'USGPM','3 USGPM/ton nominal',950.92572,0.00145,'OK_NOMINAL','BA-01','PDF 1','CTI parcial: últimas 4 referencias identificadas, las demás omitidas por pérdida de alineación.';
    'BAC_FXT-0712C-L','BAC','FXT-0712C-L','FXT','Cruzado','Forzado',1055.05585,163.52979,11.1855,110945.40495,35,29.44444,25.55556,5.55556,3.88889,NaN,3352.8,3683,2235.2,NaN,1637.46846,4295.51974,NaN,15,NaN,203.2,240,'ton torre',720,'USGPM','3 USGPM/ton nominal',1056.58414,0.00145,'OK_NOMINAL','BA-01','PDF 1','CTI parcial: últimas 4 referencias identificadas, las demás omitidas por pérdida de alineación.';
    'BAC_FXT-0712C-M','BAC','FXT-0712C-M','FXT','Cruzado','Forzado',1129.78898,175.11315,14.914,118930.75569,35,29.44444,25.55556,5.55556,3.88889,NaN,3352.8,3683,2235.2,NaN,1646.5403,4304.59159,NaN,20,NaN,203.2,257,'ton torre',771,'USGPM','3 USGPM/ton nominal',1131.42551,0.00145,'OK_NOMINAL','BA-01','PDF 1','CTI parcial: últimas 4 referencias identificadas, las demás omitidas por pérdida de alineación.';
};
M=cell2table(mc,'VariableNames',{'ID_modelo','Marca','Modelo','Serie','Flujo_aire_agua','Tiro','Q_nom_kW','Caudal_nom_m3h','Pot_motor_kW','Caudal_aire_m3h','T_entrada_C','T_salida_C','T_bh_C','Rango_C','Aprox_C','Altitud_m','Altura_mm','Largo_mm','Ancho_mm','Diametro_mm','Peso_envio_vacio_kg','Peso_oper_kg','N_ventiladores','HP_total','Diam_vent_mm','Conexion_mm','Capacidad_original','Unidad_capacidad','Caudal_original','Unidad_caudal','Base_caudal','Q_balance_kW','Desvio_balance','Estado_nominal','Fuente_ID','Pagina','Observacion'});
pc={
    'FRIOTEK_FTB-N-05','FRIOTEK','FTB-N-05','NOM',27,37,32,5,5,NaN,3.9,22.6785,'OK_NOMINAL','NOMINAL_CATALOGO',65,'L/min','FR-01','Tabla web';
    'FRIOTEK_FTB-N-10','FRIOTEK','FTB-N-10','NOM',27,37,32,5,5,NaN,7.8,45.357,'OK_NOMINAL','NOMINAL_CATALOGO',130,'L/min','FR-01','Tabla web';
    'FRIOTEK_FTB-N-15','FRIOTEK','FTB-N-15','NOM',27,37,32,5,5,NaN,11.7,68.0355,'OK_NOMINAL','NOMINAL_CATALOGO',195,'L/min','FR-01','Tabla web';
    'FRIOTEK_FTB-N-20','FRIOTEK','FTB-N-20','NOM',27,37,32,5,5,NaN,15.6,90.714,'OK_NOMINAL','NOMINAL_CATALOGO',260,'L/min','FR-01','Tabla web';
    'FRIOTEK_FTB-N-25','FRIOTEK','FTB-N-25','NOM',27,37,32,5,5,NaN,19.5,113.3925,'OK_NOMINAL','NOMINAL_CATALOGO',325,'L/min','FR-01','Tabla web';
    'FRIOTEK_FTB-N-30','FRIOTEK','FTB-N-30','NOM',27,37,32,5,5,NaN,23.4,136.071,'OK_NOMINAL','NOMINAL_CATALOGO',390,'L/min','FR-01','Tabla web';
    'FRIOTEK_FTB-N-40','FRIOTEK','FTB-N-40','NOM',27,37,32,5,5,NaN,31.2,181.428,'OK_NOMINAL','NOMINAL_CATALOGO',520,'L/min','FR-01','Tabla web';
    'FRIOTEK_FTB-N-50','FRIOTEK','FTB-N-50','NOM',27,37,32,5,5,NaN,39,226.785,'OK_NOMINAL','NOMINAL_CATALOGO',650,'L/min','FR-01','Tabla web';
    'FRIOTEK_FTB-N-60','FRIOTEK','FTB-N-60','NOM',27,37,32,5,5,NaN,46.8,272.142,'OK_NOMINAL','NOMINAL_CATALOGO',780,'L/min','FR-01','Tabla web';
    'FRIOTEK_FTB-N-70','FRIOTEK','FTB-N-70','NOM',27,37,32,5,5,NaN,54.6,317.499,'OK_NOMINAL','NOMINAL_CATALOGO',910,'L/min','FR-01','Tabla web';
    'FRIOTEK_FTB-N-80','FRIOTEK','FTB-N-80','NOM',27,37,32,5,5,NaN,62.4,362.856,'OK_NOMINAL','NOMINAL_CATALOGO',1040,'L/min','FR-01','Tabla web';
    'FRIOTEK_FTB-N-100','FRIOTEK','FTB-N-100','NOM',27,37,32,5,5,NaN,78,453.57,'OK_NOMINAL','NOMINAL_CATALOGO',1300,'L/min','FR-01','Tabla web';
    'FRIOTEK_FTM-M1-050','FRIOTEK','FTM-M1-050','NOM',27,37,32,5,5,NaN,39,226.785,'OK_NOMINAL','NOMINAL_CATALOGO',650,'L/min','FR-02','Tabla modular estándar';
    'FRIOTEK_FTM-M1-100','FRIOTEK','FTM-M1-100','NOM',27,37,32,5,5,NaN,78,453.57,'OK_NOMINAL','NOMINAL_CATALOGO',1300,'L/min','FR-02','Tabla modular estándar';
    'FRIOTEK_FTM-M2-100','FRIOTEK','FTM-M2-100','NOM',27,37,32,5,5,NaN,156,907.14,'OK_NOMINAL','NOMINAL_CATALOGO',2600,'L/min','FR-02','Tabla modular estándar';
    'FRIOTEK_FTM-M3-100','FRIOTEK','FTM-M3-100','NOM',27,37,32,5,5,NaN,234,1360.71,'OK_NOMINAL','NOMINAL_CATALOGO',3900,'L/min','FR-02','Tabla modular estándar';
    'FRIOTEK_FTM-M4-100','FRIOTEK','FTM-M4-100','NOM',27,37,32,5,5,NaN,312,1814.28,'OK_NOMINAL','NOMINAL_CATALOGO',5200,'L/min','FR-02','Tabla modular estándar';
    'FRIOTEK_FTM-H1-050','FRIOTEK','FTM-H1-050','NOM',27,60,35,25,8,NaN,24,697.8,'OK_NOMINAL','NOMINAL_CATALOGO',400,'L/min','FR-02','Tabla alta temperatura';
    'FRIOTEK_FTM-H1-100','FRIOTEK','FTM-H1-100','NOM',27,60,35,25,8,NaN,47.4,1378.155,'OK_NOMINAL','NOMINAL_CATALOGO',790,'L/min','FR-02','Tabla alta temperatura';
    'FRIOTEK_FTM-H2-100','FRIOTEK','FTM-H2-100','NOM',27,60,35,25,8,NaN,84,2442.3,'REVISAR_BALANCE','NOMINAL_CATALOGO',1400,'L/min','FR-02','Tabla alta temperatura';
    'FRIOTEK_FTM-H3-100','FRIOTEK','FTM-H3-100','NOM',27,60,35,25,8,NaN,126,3663.45,'REVISAR_BALANCE','NOMINAL_CATALOGO',2100,'L/min','FR-02','Tabla alta temperatura';
    'FRIOTEK_FTM-H4-100','FRIOTEK','FTM-H4-100','NOM',27,60,35,25,8,NaN,168,4884.6,'REVISAR_BALANCE','NOMINAL_CATALOGO',2800,'L/min','FR-02','Tabla alta temperatura';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','1',10,19.44444,13.88889,5.55556,3.88889,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','2',10,21.11111,15.55556,5.55556,5.55556,NaN,14.08173,90.98363,'TABULADO','CTI',62,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','3',10,22.22222,16.66667,5.55556,6.66667,NaN,17.4886,112.9958,'TABULADO','CTI',77,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','4',10,22.22222,13.88889,8.33333,3.88889,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','5',10,25,16.66667,8.33333,6.66667,NaN,12.71898,123.26815,'TABULADO','CTI',56,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','6',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,10.22061,66.03651,'TABULADO','CTI',45,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','7',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,15.89873,102.72346,'TABULADO','CTI',70,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','8',12.77778,25,19.44444,5.55556,6.66667,NaN,19.3056,124.73563,'TABULADO','CTI',85,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','9',12.77778,25,16.66667,8.33333,3.88889,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','10',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,14.30886,138.67667,'TABULADO','CTI',63,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','11',15.55556,25,19.44444,5.55556,3.88889,NaN,12.03761,77.77633,'TABULADO','CTI',53,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','12',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,18.16998,117.39824,'TABULADO','CTI',80,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','13',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,21.57685,139.41041,'TABULADO','CTI',95,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','14',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','15',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,16.35298,158.48762,'TABULADO','CTI',72,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','16',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,14.53598,93.91859,'TABULADO','CTI',64,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','17',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,20.89547,135.00797,'TABULADO','CTI',92,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','18',18.33333,30.55556,25,5.55556,6.66667,NaN,25.21084,162.89005,'TABULADO','CTI',111,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','19',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,10.67486,103.4572,'TABULADO','CTI',47,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','20',18.33333,33.33333,25,8.33333,6.66667,NaN,19.07848,184.90222,'TABULADO','CTI',84,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','21',21.11111,30.55556,25,5.55556,3.88889,NaN,17.03435,110.06085,'TABULADO','CTI',75,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','22',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,24.07522,155.55266,'TABULADO','CTI',106,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','23',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,28.84484,186.3697,'TABULADO','CTI',127,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','24',21.11111,33.33333,25,8.33333,3.88889,NaN,12.94611,125.46937,'TABULADO','CTI',57,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','25',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,22.0311,213.51804,'TABULADO','CTI',97,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','26',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,19.98697,129.13806,'TABULADO','CTI',88,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','27',23.88889,35,29.44444,5.55556,5.55556,NaN,27.70921,179.03231,'TABULADO','CTI',122,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','28',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,32.70596,211.31683,'TABULADO','CTI',144,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','29',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,15.44448,149.68275,'TABULADO','CTI',68,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','30',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,25.43797,246.5363,'TABULADO','CTI',112,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','31',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,23.39384,151.15023,'TABULADO','CTI',103,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','32',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,31.79746,205.44692,'TABULADO','CTI',140,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','33',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,37.02133,239.19891,'TABULADO','CTI',163,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','34',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,18.3971,178.29857,'TABULADO','CTI',81,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','35',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,29.07196,281.75577,'TABULADO','CTI',128,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','36',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,27.02784,174.62988,'TABULADO','CTI',119,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','37',29.44444,40.55556,35,5.55556,5.55556,NaN,36.11283,233.329,'TABULADO','CTI',159,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','38',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,41.79095,270.01595,'TABULADO','CTI',184,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','39',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,21.1226,204.71318,'TABULADO','CTI',93,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','40',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,32.70596,316.97524,'TABULADO','CTI',144,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','41',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,31.11608,201.04448,'TABULADO','CTI',137,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','42',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,41.10957,265.61351,'TABULADO','CTI',181,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','43',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,46.33344,299.36551,'TABULADO','CTI',204,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','44',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,24.98372,242.13386,'TABULADO','CTI',110,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','45',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,37.24845,360.99958,'TABULADO','CTI',164,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','46',21,32,27,5,6,NaN,27.70921,161.12908,'TABULADO','CTI',122,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','47',25.55556,35,29.44444,5.55556,3.88889,NaN,22.25822,143.81284,'TABULADO','CTI',98,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','48',27,37,32,5,5,NaN,31.79746,184.90222,'TABULADO','CTI',140,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2E4','EVAPCO','AT 14-2E4','49',28,37,32,5,4,NaN,27.48209,159.80835,'TABULADO','CTI',121,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','1',10,19.44444,13.88889,5.55556,3.88889,NaN,11.35624,73.3739,'TABULADO','CTI',50,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','2',10,21.11111,15.55556,5.55556,5.55556,NaN,17.26148,111.52833,'TABULADO','CTI',76,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','3',10,22.22222,16.66667,5.55556,6.66667,NaN,21.1226,136.47545,'TABULADO','CTI',93,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','4',10,22.22222,13.88889,8.33333,3.88889,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','5',10,25,16.66667,8.33333,6.66667,NaN,15.89873,154.08519,'TABULADO','CTI',70,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','6',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,13.17323,85.11372,'TABULADO','CTI',58,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','7',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,19.53272,126.20311,'TABULADO','CTI',86,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','8',12.77778,25,19.44444,5.55556,6.66667,NaN,23.16672,149.68275,'TABULADO','CTI',102,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','9',12.77778,25,16.66667,8.33333,3.88889,NaN,9.76636,94.65233,'TABULADO','CTI',43,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','10',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,17.71573,171.69492,'TABULADO','CTI',78,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','11',15.55556,25,19.44444,5.55556,3.88889,NaN,15.21736,98.32102,'TABULADO','CTI',67,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','12',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,21.80397,140.87788,'TABULADO','CTI',96,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','13',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,25.89222,167.29249,'TABULADO','CTI',114,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','14',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,11.35624,110.06085,'TABULADO','CTI',50,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','15',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,19.75985,191.50587,'TABULADO','CTI',87,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','16',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,17.94285,115.93076,'TABULADO','CTI',79,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','17',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,24.98372,161.42258,'TABULADO','CTI',110,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','18',18.33333,30.55556,25,5.55556,6.66667,NaN,29.75334,192.23961,'TABULADO','CTI',131,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','19',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,13.85461,134.27423,'TABULADO','CTI',61,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','20',18.33333,33.33333,25,8.33333,6.66667,NaN,22.9396,222.32291,'TABULADO','CTI',101,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','21',21.11111,30.55556,25,5.55556,3.88889,NaN,20.66835,133.5405,'TABULADO','CTI',91,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','22',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,28.39059,183.43475,'TABULADO','CTI',125,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','23',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,33.84158,218.65422,'TABULADO','CTI',149,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','24',21.11111,33.33333,25,8.33333,3.88889,NaN,16.12585,156.2864,'TABULADO','CTI',71,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','25',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,26.34647,255.34117,'TABULADO','CTI',116,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','26',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,23.84809,154.08519,'TABULADO','CTI',105,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','27',23.88889,35,29.44444,5.55556,5.55556,NaN,32.70596,211.31683,'TABULADO','CTI',144,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','28',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,38.15695,246.5363,'TABULADO','CTI',168,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','29',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,18.85135,182.70101,'TABULADO','CTI',83,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','30',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,29.98046,290.56064,'TABULADO','CTI',132,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','31',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,27.93634,180.49979,'TABULADO','CTI',123,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','32',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,37.02133,239.19891,'TABULADO','CTI',163,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','33',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,42.69944,275.88586,'TABULADO','CTI',188,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','34',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,22.0311,213.51804,'TABULADO','CTI',97,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','35',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,34.06871,330.18254,'TABULADO','CTI',150,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','36',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,31.79746,205.44692,'TABULADO','CTI',140,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','37',29.44444,40.55556,35,5.55556,5.55556,NaN,41.79095,270.01595,'TABULADO','CTI',184,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','38',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,47.92331,309.63785,'TABULADO','CTI',211,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','39',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,25.21084,244.33508,'TABULADO','CTI',111,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','40',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,38.15695,369.80445,'TABULADO','CTI',168,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','41',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,36.33995,234.79647,'TABULADO','CTI',160,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','42',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,47.01481,303.76794,'TABULADO','CTI',207,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','43',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','44',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,29.52621,286.1582,'TABULADO','CTI',130,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','45',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,42.92657,416.03,'TABULADO','CTI',189,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','46',21,32,27,5,6,NaN,32.70596,190.18514,'TABULADO','CTI',144,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','47',25.55556,35,29.44444,5.55556,3.88889,NaN,26.34647,170.22744,'TABULADO','CTI',116,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','48',27,37,32,5,5,NaN,37.02133,215.27902,'TABULADO','CTI',163,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F4','EVAPCO','AT 14-2F4','49',28,37,32,5,4,NaN,32.25171,187.54368,'TABULADO','CTI',142,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','1',10,19.44444,13.88889,5.55556,3.88889,NaN,11.81048,76.30885,'TABULADO','CTI',52,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','2',10,21.11111,15.55556,5.55556,5.55556,NaN,16.80723,108.59337,'TABULADO','CTI',74,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','3',10,22.22222,16.66667,5.55556,6.66667,NaN,20.44122,132.07302,'TABULADO','CTI',90,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','4',10,22.22222,13.88889,8.33333,3.88889,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','5',10,25,16.66667,8.33333,6.66667,NaN,15.6716,151.88397,'TABULADO','CTI',69,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','6',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,13.17323,85.11372,'TABULADO','CTI',58,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','7',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,18.85135,121.80067,'TABULADO','CTI',83,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','8',12.77778,25,19.44444,5.55556,6.66667,NaN,22.48535,145.28032,'TABULADO','CTI',99,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','9',12.77778,25,16.66667,8.33333,3.88889,NaN,10.44774,101.25598,'TABULADO','CTI',46,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','10',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,17.26148,167.29249,'TABULADO','CTI',76,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','11',15.55556,25,19.44444,5.55556,3.88889,NaN,14.99023,96.85355,'TABULADO','CTI',66,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','12',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,21.1226,136.47545,'TABULADO','CTI',93,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','13',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,24.75659,159.9551,'TABULADO','CTI',109,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','14',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,11.81048,114.46328,'TABULADO','CTI',52,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','15',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,19.3056,187.10344,'TABULADO','CTI',85,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','16',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,17.4886,112.9958,'TABULADO','CTI',77,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','17',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,23.84809,154.08519,'TABULADO','CTI',105,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','18',18.33333,30.55556,25,5.55556,6.66667,NaN,28.16346,181.96727,'TABULADO','CTI',124,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','19',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,13.85461,134.27423,'TABULADO','CTI',61,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','20',18.33333,33.33333,25,8.33333,6.66667,NaN,22.0311,213.51804,'TABULADO','CTI',97,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','21',21.11111,30.55556,25,5.55556,3.88889,NaN,19.98697,129.13806,'TABULADO','CTI',88,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','22',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,27.02784,174.62988,'TABULADO','CTI',119,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','23',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,31.79746,205.44692,'TABULADO','CTI',140,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','24',21.11111,33.33333,25,8.33333,3.88889,NaN,15.89873,154.08519,'TABULADO','CTI',70,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','25',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,25.21084,244.33508,'TABULADO','CTI',111,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','26',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,22.9396,148.21527,'TABULADO','CTI',101,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','27',23.88889,35,29.44444,5.55556,5.55556,NaN,30.88896,199.577,'TABULADO','CTI',136,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','28',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,35.65858,230.39404,'TABULADO','CTI',157,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','29',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,18.3971,178.29857,'TABULADO','CTI',81,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','30',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,28.61771,277.35334,'TABULADO','CTI',126,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','31',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,26.57359,171.69492,'TABULADO','CTI',117,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','32',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,34.75008,224.52413,'TABULADO','CTI',153,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','33',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,39.74682,256.80864,'TABULADO','CTI',175,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','34',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,21.34972,206.91439,'TABULADO','CTI',94,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','35',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,32.25171,312.57281,'TABULADO','CTI',142,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','36',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,29.98046,193.70709,'TABULADO','CTI',132,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','37',29.44444,40.55556,35,5.55556,5.55556,NaN,39.06545,252.40621,'TABULADO','CTI',172,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','38',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,44.74357,289.09316,'TABULADO','CTI',197,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','39',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,24.07522,233.329,'TABULADO','CTI',106,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','40',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,35.65858,345.59106,'TABULADO','CTI',157,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','41',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,34.06871,220.1217,'TABULADO','CTI',150,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','42',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,44.06219,284.69073,'TABULADO','CTI',194,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','43',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,49.51319,319.9102,'TABULADO','CTI',218,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','44',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,28.16346,272.9509,'TABULADO','CTI',124,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','45',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,40.20107,389.6154,'TABULADO','CTI',177,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','46',21,32,27,5,6,NaN,30.66184,178.29857,'TABULADO','CTI',135,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','47',25.55556,35,29.44444,5.55556,3.88889,NaN,25.21084,162.89005,'TABULADO','CTI',111,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','48',27,37,32,5,5,NaN,34.75008,202.07172,'TABULADO','CTI',153,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3E4','EVAPCO','AT 14-3E4','49',28,37,32,5,4,NaN,30.43471,176.97784,'TABULADO','CTI',134,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','1',10,19.44444,13.88889,5.55556,3.88889,NaN,14.30886,92.45111,'TABULADO','CTI',63,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','2',10,21.11111,15.55556,5.55556,5.55556,NaN,20.2141,130.60554,'TABULADO','CTI',89,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','3',10,22.22222,16.66667,5.55556,6.66667,NaN,24.07522,155.55266,'TABULADO','CTI',106,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','4',10,22.22222,13.88889,8.33333,3.88889,NaN,11.35624,110.06085,'TABULADO','CTI',50,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','5',10,25,16.66667,8.33333,6.66667,NaN,18.85135,182.70101,'TABULADO','CTI',83,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','6',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,16.12585,104.19094,'TABULADO','CTI',71,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','7',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,22.48535,145.28032,'TABULADO','CTI',99,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','8',12.77778,25,19.44444,5.55556,6.66667,NaN,26.34647,170.22744,'TABULADO','CTI',116,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','9',12.77778,25,16.66667,8.33333,3.88889,NaN,12.71898,123.26815,'TABULADO','CTI',56,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','10',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,20.66835,200.31074,'TABULADO','CTI',91,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','11',15.55556,25,19.44444,5.55556,3.88889,NaN,17.94285,115.93076,'TABULADO','CTI',79,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','12',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,24.75659,159.9551,'TABULADO','CTI',109,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','13',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,28.84484,186.3697,'TABULADO','CTI',127,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','14',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,14.30886,138.67667,'TABULADO','CTI',63,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','15',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,22.9396,222.32291,'TABULADO','CTI',101,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','16',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,20.89547,135.00797,'TABULADO','CTI',92,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','17',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,27.93634,180.49979,'TABULADO','CTI',123,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','18',18.33333,30.55556,25,5.55556,6.66667,NaN,32.70596,211.31683,'TABULADO','CTI',144,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','19',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,16.5801,160.68884,'TABULADO','CTI',73,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','20',18.33333,33.33333,25,8.33333,6.66667,NaN,25.89222,250.93873,'TABULADO','CTI',114,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','21',21.11111,30.55556,25,5.55556,3.88889,NaN,23.62097,152.61771,'TABULADO','CTI',104,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','22',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,31.57033,203.97944,'TABULADO','CTI',139,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','23',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,36.56708,236.26395,'TABULADO','CTI',161,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','24',21.11111,33.33333,25,8.33333,3.88889,NaN,19.07848,184.90222,'TABULADO','CTI',84,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','25',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,29.29909,283.95699,'TABULADO','CTI',129,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','26',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,27.02784,174.62988,'TABULADO','CTI',119,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','27',23.88889,35,29.44444,5.55556,5.55556,NaN,35.65858,230.39404,'TABULADO','CTI',157,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','28',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,40.88245,264.14603,'TABULADO','CTI',180,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','29',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,21.80397,211.31683,'TABULADO','CTI',96,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','30',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,33.16021,321.37768,'TABULADO','CTI',146,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','31',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,30.88896,199.577,'TABULADO','CTI',136,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','32',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,39.74682,256.80864,'TABULADO','CTI',175,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','33',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,45.65207,294.96307,'TABULADO','CTI',201,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','34',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,25.21084,244.33508,'TABULADO','CTI',111,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','35',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,37.02133,358.79836,'TABULADO','CTI',163,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','36',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,34.75008,224.52413,'TABULADO','CTI',153,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','37',29.44444,40.55556,35,5.55556,5.55556,NaN,44.74357,289.09316,'TABULADO','CTI',197,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','38',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','39',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,28.16346,272.9509,'TABULADO','CTI',124,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','40',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,40.88245,396.21905,'TABULADO','CTI',180,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','41',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,39.29257,253.87369,'TABULADO','CTI',173,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','42',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,50.42168,325.78011,'TABULADO','CTI',222,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','43',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','44',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,32.70596,316.97524,'TABULADO','CTI',144,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','45',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,46.10632,446.84704,'TABULADO','CTI',203,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','46',21,32,27,5,6,NaN,35.65858,207.35464,'TABULADO','CTI',157,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','47',25.55556,35,29.44444,5.55556,3.88889,NaN,29.52621,190.77214,'TABULADO','CTI',130,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','48',27,37,32,5,5,NaN,39.97395,232.44851,'TABULADO','CTI',176,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F4','EVAPCO','AT 14-3F4','49',28,37,32,5,4,NaN,35.20433,204.71318,'TABULADO','CTI',155,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','1',10,19.44444,13.88889,5.55556,3.88889,NaN,16.35298,105.65841,'TABULADO','CTI',72,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','2',10,21.11111,15.55556,5.55556,5.55556,NaN,25.21084,162.89005,'TABULADO','CTI',111,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','3',10,22.22222,16.66667,5.55556,6.66667,NaN,30.66184,198.10953,'TABULADO','CTI',135,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','4',10,22.22222,13.88889,8.33333,3.88889,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','5',10,25,16.66667,8.33333,6.66667,NaN,22.9396,222.32291,'TABULADO','CTI',101,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','6',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,19.07848,123.26815,'TABULADO','CTI',84,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','7',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,28.16346,181.96727,'TABULADO','CTI',124,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','8',12.77778,25,19.44444,5.55556,6.66667,NaN,34.06871,220.1217,'TABULADO','CTI',150,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','9',12.77778,25,16.66667,8.33333,3.88889,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','10',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,25.66509,248.73752,'TABULADO','CTI',113,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','11',15.55556,25,19.44444,5.55556,3.88889,NaN,22.0311,142.34536,'TABULADO','CTI',97,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','12',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,31.79746,205.44692,'TABULADO','CTI',140,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','13',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,37.7027,243.60134,'TABULADO','CTI',166,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','14',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,16.35298,158.48762,'TABULADO','CTI',72,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','15',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,28.84484,279.55455,'TABULADO','CTI',127,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','16',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,25.89222,167.29249,'TABULADO','CTI',114,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','17',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,36.33995,234.79647,'TABULADO','CTI',160,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','18',18.33333,30.55556,25,5.55556,6.66667,NaN,43.60794,281.75577,'TABULADO','CTI',192,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','19',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,19.98697,193.70709,'TABULADO','CTI',88,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','20',18.33333,33.33333,25,8.33333,6.66667,NaN,33.38733,323.57889,'TABULADO','CTI',147,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','21',21.11111,30.55556,25,5.55556,3.88889,NaN,30.20759,195.17457,'TABULADO','CTI',133,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','22',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,41.56382,268.54847,'TABULADO','CTI',183,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','23',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,49.51319,319.9102,'TABULADO','CTI',218,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','24',21.11111,33.33333,25,8.33333,3.88889,NaN,23.39384,226.72535,'TABULADO','CTI',103,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','25',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,38.38408,372.00566,'TABULADO','CTI',169,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','26',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,34.9772,225.99161,'TABULADO','CTI',154,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','27',23.88889,35,29.44444,5.55556,5.55556,NaN,47.92331,309.63785,'TABULADO','CTI',211,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','28',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,56.0998,362.46706,'TABULADO','CTI',247,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','29',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,27.48209,266.34725,'TABULADO','CTI',121,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','30',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,44.06219,427.03609,'TABULADO','CTI',194,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','31',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,40.65532,262.67856,'TABULADO','CTI',179,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','32',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,54.2828,350.72723,'TABULADO','CTI',239,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','33',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,62.91354,406.4914,'TABULADO','CTI',277,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','34',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,32.25171,312.57281,'TABULADO','CTI',142,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','35',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,50.19456,486.46895,'TABULADO','CTI',221,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','36',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,46.56056,300.83298,'TABULADO','CTI',205,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','37',29.44444,40.55556,35,5.55556,5.55556,NaN,61.5508,397.68653,'TABULADO','CTI',271,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','38',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,70.63578,456.38565,'TABULADO','CTI',311,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','39',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,36.7942,356.59715,'TABULADO','CTI',162,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','40',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,55.87268,541.49937,'TABULADO','CTI',246,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','41',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,53.37431,344.85732,'TABULADO','CTI',235,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','42',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,69.50016,449.04826,'TABULADO','CTI',306,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','43',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','44',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,43.38082,420.43244,'TABULADO','CTI',191,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','45',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,63.36779,614.13953,'TABULADO','CTI',279,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','46',21,32,27,5,6,NaN,47.92331,278.67407,'TABULADO','CTI',211,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','47',25.55556,35,29.44444,5.55556,3.88889,NaN,38.6112,249.47125,'TABULADO','CTI',170,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','48',27,37,32,5,5,NaN,54.50993,316.97524,'TABULADO','CTI',240,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2F6','EVAPCO','AT 14-2F6','49',28,37,32,5,4,NaN,47.46906,276.03261,'TABULADO','CTI',209,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','1',10,19.44444,13.88889,5.55556,3.88889,NaN,21.1226,136.47545,'TABULADO','CTI',93,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','2',10,21.11111,15.55556,5.55556,5.55556,NaN,30.66184,198.10953,'TABULADO','CTI',135,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','3',10,22.22222,16.66667,5.55556,6.66667,NaN,37.02133,239.19891,'TABULADO','CTI',163,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','4',10,22.22222,13.88889,8.33333,3.88889,NaN,15.6716,151.88397,'TABULADO','CTI',69,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','5',10,25,16.66667,8.33333,6.66667,NaN,28.39059,275.15212,'TABULADO','CTI',125,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','6',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,24.07522,155.55266,'TABULADO','CTI',106,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','7',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,34.29583,221.58917,'TABULADO','CTI',151,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','8',12.77778,25,19.44444,5.55556,6.66667,NaN,40.65532,262.67856,'TABULADO','CTI',179,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','9',12.77778,25,16.66667,8.33333,3.88889,NaN,18.3971,178.29857,'TABULADO','CTI',81,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','10',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,31.34321,303.76794,'TABULADO','CTI',138,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','11',15.55556,25,19.44444,5.55556,3.88889,NaN,27.25496,176.09736,'TABULADO','CTI',120,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','12',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,38.15695,246.5363,'TABULADO','CTI',168,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','13',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,44.74357,289.09316,'TABULADO','CTI',197,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','14',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,21.1226,204.71318,'TABULADO','CTI',93,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','15',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,34.9772,338.98741,'TABULADO','CTI',154,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','16',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,31.57033,203.97944,'TABULADO','CTI',139,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','17',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,43.38082,280.28829,'TABULADO','CTI',191,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','18',18.33333,30.55556,25,5.55556,6.66667,NaN,51.55731,333.1175,'TABULADO','CTI',227,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','19',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,24.98372,242.13386,'TABULADO','CTI',110,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','20',18.33333,33.33333,25,8.33333,6.66667,NaN,39.97395,387.41418,'TABULADO','CTI',176,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','21',21.11111,30.55556,25,5.55556,3.88889,NaN,36.33995,234.79647,'TABULADO','CTI',160,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','22',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,49.28606,318.44272,'TABULADO','CTI',217,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','23',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,57.9168,374.20688,'TABULADO','CTI',255,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','24',21.11111,33.33333,25,8.33333,3.88889,NaN,28.84484,279.55455,'TABULADO','CTI',127,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','25',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,45.65207,442.44461,'TABULADO','CTI',201,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','26',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,41.79095,270.01595,'TABULADO','CTI',184,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','27',23.88889,35,29.44444,5.55556,5.55556,NaN,56.0998,362.46706,'TABULADO','CTI',247,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','28',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,64.95767,419.6987,'TABULADO','CTI',286,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','29',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,33.38733,323.57889,'TABULADO','CTI',147,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','30',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,52.01156,504.07868,'TABULADO','CTI',229,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','31',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,48.37756,312.57281,'TABULADO','CTI',213,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','32',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,63.14067,407.95888,'TABULADO','CTI',278,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','33',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,72.45278,468.12547,'TABULADO','CTI',319,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','34',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,38.83832,376.4081,'TABULADO','CTI',171,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','35',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,58.59817,567.91397,'TABULADO','CTI',258,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','36',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,54.73705,353.66219,'TABULADO','CTI',241,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','37',29.44444,40.55556,35,5.55556,5.55556,NaN,71.09003,459.3206,'TABULADO','CTI',313,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','38',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','39',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,43.83507,424.83487,'TABULADO','CTI',193,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','40',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,64.95767,629.54805,'TABULADO','CTI',286,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','41',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,62.23217,402.08896,'TABULADO','CTI',274,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','42',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','43',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','44',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,51.10306,495.27381,'TABULADO','CTI',225,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','45',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,73.13416,708.79186,'TABULADO','CTI',322,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','46',21,32,27,5,6,NaN,56.0998,326.22035,'TABULADO','CTI',247,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','47',25.55556,35,29.44444,5.55556,3.88889,NaN,45.87919,296.43055,'TABULADO','CTI',202,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','48',27,37,32,5,5,NaN,63.36779,368.48372,'TABULADO','CTI',279,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-2G6','EVAPCO','AT 14-2G6','49',28,37,32,5,4,NaN,55.64555,323.57889,'TABULADO','CTI',245,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','1',10,19.44444,13.88889,5.55556,3.88889,NaN,20.89547,135.00797,'TABULADO','CTI',92,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','2',10,21.11111,15.55556,5.55556,5.55556,NaN,29.52621,190.77214,'TABULADO','CTI',130,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','3',10,22.22222,16.66667,5.55556,6.66667,NaN,35.43145,228.92656,'TABULADO','CTI',156,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','4',10,22.22222,13.88889,8.33333,3.88889,NaN,16.35298,158.48762,'TABULADO','CTI',72,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','5',10,25,16.66667,8.33333,6.66667,NaN,27.48209,266.34725,'TABULADO','CTI',121,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','6',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,23.39384,151.15023,'TABULADO','CTI',103,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','7',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,32.70596,211.31683,'TABULADO','CTI',144,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','8',12.77778,25,19.44444,5.55556,6.66667,NaN,38.6112,249.47125,'TABULADO','CTI',170,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','9',12.77778,25,16.66667,8.33333,3.88889,NaN,18.62423,180.49979,'TABULADO','CTI',82,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','10',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,30.20759,292.76185,'TABULADO','CTI',133,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','11',15.55556,25,19.44444,5.55556,3.88889,NaN,26.34647,170.22744,'TABULADO','CTI',116,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','12',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,36.33995,234.79647,'TABULADO','CTI',160,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','13',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,42.2452,272.9509,'TABULADO','CTI',186,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','14',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,20.89547,202.51196,'TABULADO','CTI',92,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','15',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,33.38733,323.57889,'TABULADO','CTI',147,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','16',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,30.43471,196.64205,'TABULADO','CTI',134,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','17',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,40.88245,264.14603,'TABULADO','CTI',180,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','18',18.33333,30.55556,25,5.55556,6.66667,NaN,48.15044,311.10533,'TABULADO','CTI',212,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','19',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,24.30234,235.53021,'TABULADO','CTI',107,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','20',18.33333,33.33333,25,8.33333,6.66667,NaN,37.92983,367.60323,'TABULADO','CTI',167,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','21',21.11111,30.55556,25,5.55556,3.88889,NaN,34.75008,224.52413,'TABULADO','CTI',153,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','22',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,46.33344,299.36551,'TABULADO','CTI',204,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','23',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,54.05568,349.25976,'TABULADO','CTI',238,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','24',21.11111,33.33333,25,8.33333,3.88889,NaN,27.70921,268.54847,'TABULADO','CTI',122,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','25',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,43.15369,418.23122,'TABULADO','CTI',190,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','26',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,39.5197,255.34117,'TABULADO','CTI',174,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','27',23.88889,35,29.44444,5.55556,5.55556,NaN,52.23868,337.51993,'TABULADO','CTI',230,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','28',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,60.41517,390.34914,'TABULADO','CTI',266,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','29',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,32.02458,310.37159,'TABULADO','CTI',141,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','30',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,48.60469,471.06043,'TABULADO','CTI',214,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','31',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,45.42494,293.49559,'TABULADO','CTI',200,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','32',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,58.59817,378.60932,'TABULADO','CTI',258,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','33',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,67.22891,434.37348,'TABULADO','CTI',296,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','34',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,36.7942,356.59715,'TABULADO','CTI',162,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','35',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,54.50993,528.29207,'TABULADO','CTI',240,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','36',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,51.10306,330.18254,'TABULADO','CTI',225,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','37',29.44444,40.55556,35,5.55556,5.55556,NaN,65.86617,425.56861,'TABULADO','CTI',290,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','38',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,75.4054,487.20269,'TABULADO','CTI',332,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','39',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,41.56382,402.8227,'TABULADO','CTI',183,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','40',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,60.41517,585.52371,'TABULADO','CTI',266,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','41',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,57.9168,374.20688,'TABULADO','CTI',255,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','42',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,74.26978,479.8653,'TABULADO','CTI',327,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','43',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','44',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,47.92331,464.45678,'TABULADO','CTI',211,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','45',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,67.91029,658.16387,'TABULADO','CTI',299,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','46',21,32,27,5,6,NaN,52.23868,303.76794,'TABULADO','CTI',230,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','47',25.55556,35,29.44444,5.55556,3.88889,NaN,43.38082,280.28829,'TABULADO','CTI',191,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','48',27,37,32,5,5,NaN,58.8253,342.06911,'TABULADO','CTI',259,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3F6','EVAPCO','AT 14-3F6','49',28,37,32,5,4,NaN,52.01156,302.44721,'TABULADO','CTI',229,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','1',10,19.44444,13.88889,5.55556,3.88889,NaN,25.43797,164.35753,'TABULADO','CTI',112,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','2',10,21.11111,15.55556,5.55556,5.55556,NaN,35.20433,227.45909,'TABULADO','CTI',155,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','3',10,22.22222,16.66667,5.55556,6.66667,NaN,41.56382,268.54847,'TABULADO','CTI',183,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','4',10,22.22222,13.88889,8.33333,3.88889,NaN,20.2141,195.90831,'TABULADO','CTI',89,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','5',10,25,16.66667,8.33333,6.66667,NaN,32.70596,316.97524,'TABULADO','CTI',144,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','6',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,28.16346,181.96727,'TABULADO','CTI',124,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','7',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,38.83832,250.93873,'TABULADO','CTI',171,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','8',12.77778,25,19.44444,5.55556,6.66667,NaN,45.19782,292.02812,'TABULADO','CTI',199,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','9',12.77778,25,16.66667,8.33333,3.88889,NaN,22.71247,220.1217,'TABULADO','CTI',100,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','10',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,35.8857,347.79228,'TABULADO','CTI',158,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','11',15.55556,25,19.44444,5.55556,3.88889,NaN,31.57033,203.97944,'TABULADO','CTI',139,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','12',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,42.69944,275.88586,'TABULADO','CTI',188,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','13',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,49.28606,318.44272,'TABULADO','CTI',217,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','14',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,25.43797,246.5363,'TABULADO','CTI',112,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','15',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,39.5197,383.01175,'TABULADO','CTI',174,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','16',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,36.11283,233.329,'TABULADO','CTI',159,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','17',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,47.92331,309.63785,'TABULADO','CTI',211,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','18',18.33333,30.55556,25,5.55556,6.66667,NaN,55.64555,359.5321,'TABULADO','CTI',245,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','19',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,29.29909,283.95699,'TABULADO','CTI',129,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','20',18.33333,33.33333,25,8.33333,6.66667,NaN,44.51644,431.43852,'TABULADO','CTI',196,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','21',21.11111,30.55556,25,5.55556,3.88889,NaN,40.88245,264.14603,'TABULADO','CTI',180,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','22',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,53.60143,346.3248,'TABULADO','CTI',236,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','23',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,62.23217,402.08896,'TABULADO','CTI',274,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','24',21.11111,33.33333,25,8.33333,3.88889,NaN,33.38733,323.57889,'TABULADO','CTI',147,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','25',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,50.19456,486.46895,'TABULADO','CTI',221,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','26',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,46.33344,299.36551,'TABULADO','CTI',204,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','27',23.88889,35,29.44444,5.55556,5.55556,NaN,60.41517,390.34914,'TABULADO','CTI',266,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','28',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,69.27304,447.58078,'TABULADO','CTI',305,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','29',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,37.92983,367.60323,'TABULADO','CTI',167,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','30',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,56.32693,545.9018,'TABULADO','CTI',248,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','31',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,52.69293,340.45489,'TABULADO','CTI',232,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','32',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,67.45604,435.84096,'TABULADO','CTI',297,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','33',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,77.2224,498.94251,'TABULADO','CTI',340,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','34',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,43.15369,418.23122,'TABULADO','CTI',190,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','35',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,62.91354,609.7371,'TABULADO','CTI',277,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','36',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,58.8253,380.07679,'TABULADO','CTI',259,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','37',29.44444,40.55556,35,5.55556,5.55556,NaN,75.63253,488.67016,'TABULADO','CTI',333,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','38',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','39',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,48.37756,468.85921,'TABULADO','CTI',213,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','40',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,69.27304,671.37117,'TABULADO','CTI',305,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','41',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,66.32041,428.50357,'TABULADO','CTI',292,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','42',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','43',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','44',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,55.41843,537.09694,'TABULADO','CTI',244,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','45',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','46',21,32,27,5,6,NaN,60.41517,351.31423,'TABULADO','CTI',266,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','47',25.55556,35,29.44444,5.55556,3.88889,NaN,50.42168,325.78011,'TABULADO','CTI',222,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','48',27,37,32,5,5,NaN,67.68316,393.57759,'TABULADO','CTI',298,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_14-3G6','EVAPCO','AT 14-3G6','49',28,37,32,5,4,NaN,59.96092,348.67277,'TABULADO','CTI',264,'USGPM','EV-02','PDF 1';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','1',10,19.44444,13.88889,5.55556,3.88889,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','2',10,21.11111,15.55556,5.55556,5.55556,NaN,35.8857,231.86152,'TABULADO','CTI',158,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','3',10,22.22222,16.66667,5.55556,6.66667,NaN,46.56056,300.83298,'TABULADO','CTI',205,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','4',10,22.22222,13.88889,8.33333,3.88889,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','5',10,25,16.66667,8.33333,6.66667,NaN,32.25171,312.57281,'TABULADO','CTI',142,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','6',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','7',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,42.01807,271.48342,'TABULADO','CTI',185,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','8',12.77778,25,19.44444,5.55556,6.66667,NaN,52.46581,338.98741,'TABULADO','CTI',231,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','9',12.77778,25,16.66667,8.33333,3.88889,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','10',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,37.02133,358.79836,'TABULADO','CTI',163,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','11',15.55556,25,19.44444,5.55556,3.88889,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','12',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,48.37756,312.57281,'TABULADO','CTI',213,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','13',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,59.05242,381.54427,'TABULADO','CTI',260,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','14',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','15',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,43.38082,420.43244,'TABULADO','CTI',191,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','16',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,37.47558,242.13386,'TABULADO','CTI',165,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','17',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,56.55405,365.40201,'TABULADO','CTI',249,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','18',18.33333,30.55556,25,5.55556,6.66667,NaN,69.50016,449.04826,'TABULADO','CTI',306,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','19',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','20',18.33333,33.33333,25,8.33333,6.66667,NaN,51.33018,497.47503,'TABULADO','CTI',226,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','21',21.11111,30.55556,25,5.55556,3.88889,NaN,45.42494,293.49559,'TABULADO','CTI',200,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','22',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,66.32041,428.50357,'TABULADO','CTI',292,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','23',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,80.17502,518.01972,'TABULADO','CTI',353,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','24',21.11111,33.33333,25,8.33333,3.88889,NaN,32.93308,319.17646,'TABULADO','CTI',145,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','25',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,60.41517,585.52371,'TABULADO','CTI',266,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','26',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,54.2828,350.72723,'TABULADO','CTI',239,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','27',23.88889,35,29.44444,5.55556,5.55556,NaN,77.2224,498.94251,'TABULADO','CTI',340,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','28',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,92.21263,595.79606,'TABULADO','CTI',406,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','29',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,40.4282,391.81662,'TABULADO','CTI',178,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','30',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,70.40866,682.37726,'TABULADO','CTI',310,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','31',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,64.50342,416.76374,'TABULADO','CTI',284,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','32',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,89.03289,575.25136,'TABULADO','CTI',392,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','33',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,104.93161,677.97482,'TABULADO','CTI',462,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','34',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,49.05894,475.46286,'TABULADO','CTI',216,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','35',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,81.31065,788.03567,'TABULADO','CTI',358,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','36',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,74.95115,484.26773,'TABULADO','CTI',330,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','37',29.44444,40.55556,35,5.55556,5.55556,NaN,102.43324,661.83256,'TABULADO','CTI',451,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','38',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,119.69472,773.36089,'TABULADO','CTI',527,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','39',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,57.46255,556.90789,'TABULADO','CTI',253,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','40',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,91.98551,891.49287,'TABULADO','CTI',405,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','41',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,87.44301,564.97902,'TABULADO','CTI',385,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','42',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,117.6506,760.15359,'TABULADO','CTI',518,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','43',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,134.00358,865.812,'TABULADO','CTI',590,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','44',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,69.27304,671.37117,'TABULADO','CTI',305,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','45',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,106.06724,1027.96832,'TABULADO','CTI',467,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','46',21,32,27,5,6,NaN,77.2224,449.04826,'TABULADO','CTI',340,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','47',25.55556,35,29.44444,5.55556,3.88889,NaN,60.86942,393.2841,'TABULADO','CTI',268,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','48',27,37,32,5,5,NaN,89.26001,519.04696,'TABULADO','CTI',393,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2F6','EVAPCO','AT 19-2F6','49',28,37,32,5,4,NaN,76.54103,445.08607,'TABULADO','CTI',337,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','1',10,19.44444,13.88889,5.55556,3.88889,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','2',10,21.11111,15.55556,5.55556,5.55556,NaN,48.37756,312.57281,'TABULADO','CTI',213,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','3',10,22.22222,16.66667,5.55556,6.66667,NaN,59.96092,387.41418,'TABULADO','CTI',264,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','4',10,22.22222,13.88889,8.33333,3.88889,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','5',10,25,16.66667,8.33333,6.66667,NaN,44.06219,427.03609,'TABULADO','CTI',194,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','6',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,35.43145,228.92656,'TABULADO','CTI',156,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','7',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,54.96418,355.12967,'TABULADO','CTI',242,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','8',12.77778,25,19.44444,5.55556,6.66667,NaN,66.54754,429.97104,'TABULADO','CTI',293,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','9',12.77778,25,16.66667,8.33333,3.88889,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','10',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,49.74031,482.06651,'TABULADO','CTI',219,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','11',15.55556,25,19.44444,5.55556,3.88889,NaN,41.79095,270.01595,'TABULADO','CTI',184,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','12',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,62.23217,402.08896,'TABULADO','CTI',274,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','13',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,74.26978,479.8653,'TABULADO','CTI',327,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','14',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','15',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,56.0998,543.70059,'TABULADO','CTI',247,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','16',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,49.96744,322.84515,'TABULADO','CTI',220,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','17',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,71.54428,462.25556,'TABULADO','CTI',315,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','18',18.33333,30.55556,25,5.55556,6.66667,NaN,86.30739,557.64163,'TABULADO','CTI',380,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','19',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,37.02133,358.79836,'TABULADO','CTI',163,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','20',18.33333,33.33333,25,8.33333,6.66667,NaN,65.41192,633.95048,'TABULADO','CTI',288,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','21',21.11111,30.55556,25,5.55556,3.88889,NaN,58.59817,378.60932,'TABULADO','CTI',258,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','22',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,82.44627,532.6945,'TABULADO','CTI',363,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','23',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,98.57212,636.88544,'TABULADO','CTI',434,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','24',21.11111,33.33333,25,8.33333,3.88889,NaN,44.97069,435.84096,'TABULADO','CTI',198,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','25',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,75.85965,735.20646,'TABULADO','CTI',334,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','26',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,68.59166,443.17835,'TABULADO','CTI',302,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','27',23.88889,35,29.44444,5.55556,5.55556,NaN,95.16525,614.87327,'TABULADO','CTI',419,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','28',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,112.19961,724.93412,'TABULADO','CTI',494,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','29',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,53.37431,517.28598,'TABULADO','CTI',235,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','30',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,87.21589,845.26731,'TABULADO','CTI',384,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','31',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,80.40215,519.4872,'TABULADO','CTI',354,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','32',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,108.56561,701.45447,'TABULADO','CTI',478,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','33',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,126.50846,817.38523,'TABULADO','CTI',557,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','34',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,63.14067,611.93831,'TABULADO','CTI',278,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','35',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,99.93487,968.53546,'TABULADO','CTI',440,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','36',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,92.21263,595.79606,'TABULADO','CTI',406,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','37',29.44444,40.55556,35,5.55556,5.55556,NaN,123.78297,799.77549,'TABULADO','CTI',545,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','38',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,142.63432,921.57616,'TABULADO','CTI',628,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','39',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,72.45278,702.18821,'TABULADO','CTI',319,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','40',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,112.19961,1087.40117,'TABULADO','CTI',494,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','41',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,106.74861,689.71465,'TABULADO','CTI',470,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','42',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,140.36307,906.90138,'TABULADO','CTI',618,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','43',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,158.53305,1024.29962,'TABULADO','CTI',698,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','44',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,85.85314,832.06001,'TABULADO','CTI',378,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','45',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,127.64409,1237.08393,'TABULADO','CTI',562,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','46',21,32,27,5,6,NaN,95.16525,553.38594,'TABULADO','CTI',419,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','47',25.55556,35,29.44444,5.55556,3.88889,NaN,76.3139,493.0726,'TABULADO','CTI',336,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','48',27,37,32,5,5,NaN,109.01986,633.95048,'TABULADO','CTI',480,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2G6','EVAPCO','AT 19-2G6','49',28,37,32,5,4,NaN,94.25675,548.10302,'TABULADO','CTI',415,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','1',10,19.44444,13.88889,5.55556,3.88889,NaN,35.20433,227.45909,'TABULADO','CTI',155,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','2',10,21.11111,15.55556,5.55556,5.55556,NaN,54.50993,352.19471,'TABULADO','CTI',240,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','3',10,22.22222,16.66667,5.55556,6.66667,NaN,66.54754,429.97104,'TABULADO','CTI',293,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','4',10,22.22222,13.88889,8.33333,3.88889,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','5',10,25,16.66667,8.33333,6.66667,NaN,49.74031,482.06651,'TABULADO','CTI',219,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','6',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,40.88245,264.14603,'TABULADO','CTI',180,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','7',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,61.09655,394.75157,'TABULADO','CTI',269,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','8',12.77778,25,19.44444,5.55556,6.66667,NaN,73.58841,475.46286,'TABULADO','CTI',324,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','9',12.77778,25,16.66667,8.33333,3.88889,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','10',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,55.64555,539.29815,'TABULADO','CTI',245,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','11',15.55556,25,19.44444,5.55556,3.88889,NaN,47.24194,305.23542,'TABULADO','CTI',208,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','12',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,68.81879,444.64582,'TABULADO','CTI',303,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','13',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,81.76489,528.29207,'TABULADO','CTI',360,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','14',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,35.20433,341.18863,'TABULADO','CTI',155,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','15',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,62.45929,605.33466,'TABULADO','CTI',275,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','16',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,56.0998,362.46706,'TABULADO','CTI',247,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','17',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,78.81227,509.21485,'TABULADO','CTI',347,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','18',18.33333,30.55556,25,5.55556,6.66667,NaN,94.711,611.93831,'TABULADO','CTI',417,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','19',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,42.92657,416.03,'TABULADO','CTI',189,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','20',18.33333,33.33333,25,8.33333,6.66667,NaN,72.22566,699.98699,'TABULADO','CTI',318,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','21',21.11111,30.55556,25,5.55556,3.88889,NaN,65.18479,421.16618,'TABULADO','CTI',287,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','22',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,90.39563,584.05623,'TABULADO','CTI',398,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','23',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,107.65711,695.58456,'TABULADO','CTI',474,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','24',21.11111,33.33333,25,8.33333,3.88889,NaN,50.64881,490.87138,'TABULADO','CTI',223,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','25',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,83.35477,807.84662,'TABULADO','CTI',367,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','26',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,75.85965,490.13764,'TABULADO','CTI',334,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','27',23.88889,35,29.44444,5.55556,5.55556,NaN,104.02312,672.10491,'TABULADO','CTI',458,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','28',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,121.96597,788.03567,'TABULADO','CTI',537,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','29',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,59.50667,576.71884,'TABULADO','CTI',262,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','30',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,95.6195,926.71234,'TABULADO','CTI',421,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','31',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,88.35151,570.84893,'TABULADO','CTI',389,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','32',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,118.10485,763.08854,'TABULADO','CTI',520,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','33',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,136.72907,883.42174,'TABULADO','CTI',602,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','34',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,69.72729,675.7736,'TABULADO','CTI',307,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','35',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,109.01986,1056.58414,'TABULADO','CTI',480,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','36',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,101.07049,653.0277,'TABULADO','CTI',445,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','37',29.44444,40.55556,35,5.55556,5.55556,NaN,133.77645,864.34452,'TABULADO','CTI',589,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','38',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,153.76343,993.48258,'TABULADO','CTI',677,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','39',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,79.9479,774.82837,'TABULADO','CTI',352,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','40',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,121.73884,1179.85229,'TABULADO','CTI',536,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','41',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,116.28785,751.34872,'TABULADO','CTI',512,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','42',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,151.49218,978.8078,'TABULADO','CTI',667,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','43',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,170.57065,1102.07595,'TABULADO','CTI',751,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','44',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,94.02963,911.30382,'TABULADO','CTI',414,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','45',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,138.09182,1338.33991,'TABULADO','CTI',608,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','46',21,32,27,5,6,NaN,103.79599,603.57369,'TABULADO','CTI',457,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','47',25.55556,35,29.44444,5.55556,3.88889,NaN,83.80902,541.49937,'TABULADO','CTI',369,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','48',27,37,32,5,5,NaN,118.5591,689.42115,'TABULADO','CTI',522,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-2H6','EVAPCO','AT 19-2H6','49',28,37,32,5,4,NaN,103.11462,599.6115,'TABULADO','CTI',454,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','1',10,19.44444,13.88889,5.55556,3.88889,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','2',10,21.11111,15.55556,5.55556,5.55556,NaN,44.97069,290.56064,'TABULADO','CTI',198,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','3',10,22.22222,16.66667,5.55556,6.66667,NaN,54.73705,353.66219,'TABULADO','CTI',241,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','4',10,22.22222,13.88889,8.33333,3.88889,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','5',10,25,16.66667,8.33333,6.66667,NaN,41.3367,400.62149,'TABULADO','CTI',182,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','6',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,34.52296,223.05665,'TABULADO','CTI',152,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','7',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,50.19456,324.31263,'TABULADO','CTI',221,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','8',12.77778,25,19.44444,5.55556,6.66667,NaN,60.41517,390.34914,'TABULADO','CTI',266,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','9',12.77778,25,16.66667,8.33333,3.88889,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','10',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,45.87919,444.64582,'TABULADO','CTI',202,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','11',15.55556,25,19.44444,5.55556,3.88889,NaN,39.29257,253.87369,'TABULADO','CTI',173,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','12',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,56.55405,365.40201,'TABULADO','CTI',249,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','13',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,67.22891,434.37348,'TABULADO','CTI',296,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','14',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','15',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,51.55731,499.67625,'TABULADO','CTI',227,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','16',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,46.33344,299.36551,'TABULADO','CTI',204,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','17',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,64.95767,419.6987,'TABULADO','CTI',286,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','18',18.33333,30.55556,25,5.55556,6.66667,NaN,77.90377,503.34494,'TABULADO','CTI',343,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','19',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,35.8857,347.79228,'TABULADO','CTI',158,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','20',18.33333,33.33333,25,8.33333,6.66667,NaN,59.27955,574.51762,'TABULADO','CTI',261,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','21',21.11111,30.55556,25,5.55556,3.88889,NaN,53.60143,346.3248,'TABULADO','CTI',236,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','22',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,74.4969,481.33277,'TABULADO','CTI',328,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','23',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,88.57864,572.31641,'TABULADO','CTI',390,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','24',21.11111,33.33333,25,8.33333,3.88889,NaN,42.01807,407.22514,'TABULADO','CTI',185,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','25',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,68.59166,664.76752,'TABULADO','CTI',302,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','26',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,62.23217,402.08896,'TABULADO','CTI',274,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','27',23.88889,35,29.44444,5.55556,5.55556,NaN,85.62601,553.23919,'TABULADO','CTI',377,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','28',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,100.38912,648.62526,'TABULADO','CTI',442,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','29',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,49.05894,475.46286,'TABULADO','CTI',216,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','30',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,78.81227,763.82228,'TABULADO','CTI',347,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','31',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,72.90703,471.06043,'TABULADO','CTI',321,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','32',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,97.20937,628.08057,'TABULADO','CTI',428,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','33',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,112.88098,729.33655,'TABULADO','CTI',497,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','34',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,57.23543,554.70667,'TABULADO','CTI',252,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','35',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,89.71426,869.4807,'TABULADO','CTI',395,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','36',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,83.12764,537.09694,'TABULADO','CTI',366,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','37',29.44444,40.55556,35,5.55556,5.55556,NaN,110.38261,713.19429,'TABULADO','CTI',486,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','38',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,126.96271,820.32018,'TABULADO','CTI',559,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','39',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,65.63904,636.1517,'TABULADO','CTI',289,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','40',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,100.162,970.73668,'TABULADO','CTI',441,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','41',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,95.6195,617.80822,'TABULADO','CTI',421,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','42',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,124.91859,807.11288,'TABULADO','CTI',550,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','43',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,141.04444,911.30382,'TABULADO','CTI',621,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','44',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,77.67665,752.8162,'TABULADO','CTI',342,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','45',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,113.78948,1102.80969,'TABULADO','CTI',501,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','46',21,32,27,5,6,NaN,85.62601,497.91527,'TABULADO','CTI',377,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','47',25.55556,35,29.44444,5.55556,3.88889,NaN,69.04591,446.1133,'TABULADO','CTI',304,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','48',27,37,32,5,5,NaN,97.66362,567.91397,'TABULADO','CTI',430,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3F6','EVAPCO','AT 19-3F6','49',28,37,32,5,4,NaN,84.94464,493.95308,'TABULADO','CTI',374,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','1',10,19.44444,13.88889,5.55556,3.88889,NaN,39.5197,255.34117,'TABULADO','CTI',174,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','2',10,21.11111,15.55556,5.55556,5.55556,NaN,56.55405,365.40201,'TABULADO','CTI',249,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','3',10,22.22222,16.66667,5.55556,6.66667,NaN,68.36454,441.71087,'TABULADO','CTI',301,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','4',10,22.22222,13.88889,8.33333,3.88889,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','5',10,25,16.66667,8.33333,6.66667,NaN,52.46581,508.48112,'TABULADO','CTI',231,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','6',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,44.51644,287.62568,'TABULADO','CTI',196,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','7',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,63.14067,407.95888,'TABULADO','CTI',278,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','8',12.77778,25,19.44444,5.55556,6.66667,NaN,75.17828,485.73521,'TABULADO','CTI',331,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','9',12.77778,25,16.66667,8.33333,3.88889,NaN,34.75008,336.78619,'TABULADO','CTI',153,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','10',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,57.9168,561.31032,'TABULADO','CTI',255,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','11',15.55556,25,19.44444,5.55556,3.88889,NaN,50.19456,324.31263,'TABULADO','CTI',221,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','12',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,70.40866,454.91817,'TABULADO','CTI',310,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','13',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,82.67339,534.16198,'TABULADO','CTI',364,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','14',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,39.5197,383.01175,'TABULADO','CTI',174,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','15',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,64.50342,625.14561,'TABULADO','CTI',284,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','16',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,58.37105,377.14184,'TABULADO','CTI',257,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','17',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,79.9479,516.55224,'TABULADO','CTI',352,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','18',18.33333,30.55556,25,5.55556,6.66667,NaN,94.711,611.93831,'TABULADO','CTI',417,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','19',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,46.10632,446.84704,'TABULADO','CTI',203,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','20',18.33333,33.33333,25,8.33333,6.66667,NaN,73.81553,715.39551,'TABULADO','CTI',325,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','21',21.11111,30.55556,25,5.55556,3.88889,NaN,67.00179,432.906,'TABULADO','CTI',295,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','22',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,90.84988,586.99119,'TABULADO','CTI',400,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','23',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,106.74861,689.71465,'TABULADO','CTI',470,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','24',21.11111,33.33333,25,8.33333,3.88889,NaN,53.37431,517.28598,'TABULADO','CTI',235,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','25',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,84.26327,816.65149,'TABULADO','CTI',371,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','26',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,76.99528,497.47503,'TABULADO','CTI',339,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','27',23.88889,35,29.44444,5.55556,5.55556,NaN,103.34174,667.70248,'TABULADO','CTI',455,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','28',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,119.92185,774.82837,'TABULADO','CTI',528,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','29',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,61.5508,596.52979,'TABULADO','CTI',271,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','30',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,95.6195,926.71234,'TABULADO','CTI',421,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','31',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,89.03289,575.25136,'TABULADO','CTI',392,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','32',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,116.28785,751.34872,'TABULADO','CTI',512,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','33',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,133.77645,864.34452,'TABULADO','CTI',589,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','34',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,71.31716,691.18212,'TABULADO','CTI',314,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','35',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,107.88424,1045.57805,'TABULADO','CTI',475,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','36',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,100.61625,650.09274,'TABULADO','CTI',443,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','37',29.44444,40.55556,35,5.55556,5.55556,NaN,131.05096,846.73479,'TABULADO','CTI',577,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','38',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,150.12943,970.00294,'TABULADO','CTI',661,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','39',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,81.08352,785.83445,'TABULADO','CTI',357,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','40',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,119.69472,1160.04133,'TABULADO','CTI',527,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','41',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,114.47085,739.6089,'TABULADO','CTI',504,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','42',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,147.63106,953.86068,'TABULADO','CTI',650,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','43',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,166.25529,1074.19387,'TABULADO','CTI',732,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','44',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,94.25675,913.50504,'TABULADO','CTI',415,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','45',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,134.91208,1307.52287,'TABULADO','CTI',594,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','46',21,32,27,5,6,NaN,103.34174,600.93223,'TABULADO','CTI',455,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','47',25.55556,35,29.44444,5.55556,3.88889,NaN,84.71752,547.36928,'TABULADO','CTI',373,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','48',27,37,32,5,5,NaN,116.7421,678.85531,'TABULADO','CTI',514,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3G6','EVAPCO','AT 19-3G6','49',28,37,32,5,4,NaN,102.43324,595.64931,'TABULADO','CTI',451,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','1',10,19.44444,13.88889,5.55556,3.88889,NaN,45.42494,293.49559,'TABULADO','CTI',200,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','2',10,21.11111,15.55556,5.55556,5.55556,NaN,64.04917,413.82879,'TABULADO','CTI',282,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','3',10,22.22222,16.66667,5.55556,6.66667,NaN,76.76815,496.00755,'TABULADO','CTI',338,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','4',10,22.22222,13.88889,8.33333,3.88889,NaN,35.20433,341.18863,'TABULADO','CTI',155,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','5',10,25,16.66667,8.33333,6.66667,NaN,59.27955,574.51762,'TABULADO','CTI',261,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','6',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,50.64881,327.24759,'TABULADO','CTI',223,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','7',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,70.86291,457.85313,'TABULADO','CTI',312,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','8',12.77778,25,19.44444,5.55556,6.66667,NaN,83.80902,541.49937,'TABULADO','CTI',369,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','9',12.77778,25,16.66667,8.33333,3.88889,NaN,39.97395,387.41418,'TABULADO','CTI',176,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','10',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,65.41192,633.95048,'TABULADO','CTI',288,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','11',15.55556,25,19.44444,5.55556,3.88889,NaN,57.0083,368.33697,'TABULADO','CTI',251,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','12',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,79.0394,510.68233,'TABULADO','CTI',348,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','13',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,91.98551,594.32858,'TABULADO','CTI',405,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','14',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,45.42494,440.24339,'TABULADO','CTI',200,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','15',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,72.45278,702.18821,'TABULADO','CTI',319,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','16',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,65.86617,425.56861,'TABULADO','CTI',290,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','17',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,89.03289,575.25136,'TABULADO','CTI',392,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','18',18.33333,30.55556,25,5.55556,6.66667,NaN,104.70449,676.50734,'TABULADO','CTI',461,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','19',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,52.46581,508.48112,'TABULADO','CTI',231,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','20',18.33333,33.33333,25,8.33333,6.66667,NaN,82.44627,799.04175,'TABULADO','CTI',363,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','21',21.11111,30.55556,25,5.55556,3.88889,NaN,75.17828,485.73521,'TABULADO','CTI',331,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','22',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,100.61625,650.09274,'TABULADO','CTI',443,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','23',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,117.6506,760.15359,'TABULADO','CTI',518,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','24',21.11111,33.33333,25,8.33333,3.88889,NaN,60.18805,583.32249,'TABULADO','CTI',265,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','25',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,93.57538,906.90138,'TABULADO','CTI',412,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','26',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,86.08026,556.17415,'TABULADO','CTI',379,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','27',23.88889,35,29.44444,5.55556,5.55556,NaN,114.0166,736.67394,'TABULADO','CTI',502,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','28',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,131.50521,849.66974,'TABULADO','CTI',579,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','29',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,69.27304,671.37117,'TABULADO','CTI',305,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','30',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,105.84011,1025.7671,'TABULADO','CTI',466,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','31',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,98.57212,636.88544,'TABULADO','CTI',434,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','32',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,127.87121,826.1901,'TABULADO','CTI',563,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','33',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,146.49544,946.52329,'TABULADO','CTI',645,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','34',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,79.9479,774.82837,'TABULADO','CTI',352,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','35',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,118.78622,1151.23647,'TABULADO','CTI',523,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','36',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,111.06398,717.59673,'TABULADO','CTI',489,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','37',29.44444,40.55556,35,5.55556,5.55556,NaN,143.54281,927.44608,'TABULADO','CTI',632,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','38',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,164.21116,1060.98657,'TABULADO','CTI',723,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','39',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,90.16851,873.88313,'TABULADO','CTI',397,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','40',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,131.50521,1274.50462,'TABULADO','CTI',579,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','41',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,125.82709,812.98279,'TABULADO','CTI',554,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','42',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,161.71279,1044.84431,'TABULADO','CTI',712,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','43',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','44',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,104.25024,1010.35858,'TABULADO','CTI',459,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','45',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,147.85818,1432.99224,'TABULADO','CTI',651,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','46',21,32,27,5,6,NaN,113.78948,661.68582,'TABULADO','CTI',501,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','47',25.55556,35,29.44444,5.55556,3.88889,NaN,94.02963,607.53588,'TABULADO','CTI',414,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','48',27,37,32,5,5,NaN,128.32546,746.21255,'TABULADO','CTI',565,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3H6','EVAPCO','AT 19-3H6','49',28,37,32,5,4,NaN,113.1081,657.72363,'TABULADO','CTI',498,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','1',10,19.44444,13.88889,5.55556,3.88889,NaN,50.64881,327.24759,'TABULADO','CTI',223,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','2',10,21.11111,15.55556,5.55556,5.55556,NaN,70.63578,456.38565,'TABULADO','CTI',311,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','3',10,22.22222,16.66667,5.55556,6.66667,NaN,84.26327,544.43433,'TABULADO','CTI',371,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','4',10,22.22222,13.88889,8.33333,3.88889,NaN,39.74682,385.21297,'TABULADO','CTI',175,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','5',10,25,16.66667,8.33333,6.66667,NaN,65.63904,636.1517,'TABULADO','CTI',289,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','6',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,56.32693,363.93454,'TABULADO','CTI',248,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','7',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,78.1309,504.81242,'TABULADO','CTI',344,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','8',12.77778,25,19.44444,5.55556,6.66667,NaN,91.53126,591.39362,'TABULADO','CTI',403,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','9',12.77778,25,16.66667,8.33333,3.88889,NaN,44.97069,435.84096,'TABULADO','CTI',198,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','10',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,72.22566,699.98699,'TABULADO','CTI',318,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','11',15.55556,25,19.44444,5.55556,3.88889,NaN,63.14067,407.95888,'TABULADO','CTI',278,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','12',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,86.53451,559.10911,'TABULADO','CTI',381,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','13',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,100.162,647.15778,'TABULADO','CTI',441,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','14',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,50.64881,490.87138,'TABULADO','CTI',223,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','15',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,79.72077,772.62715,'TABULADO','CTI',351,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','16',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,72.67991,469.59295,'TABULADO','CTI',320,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','17',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,97.20937,628.08057,'TABULADO','CTI',428,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','18',18.33333,30.55556,25,5.55556,6.66667,NaN,113.78948,735.20646,'TABULADO','CTI',501,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','19',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,58.14393,563.51154,'TABULADO','CTI',256,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','20',18.33333,33.33333,25,8.33333,6.66667,NaN,90.16851,873.88313,'TABULADO','CTI',397,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','21',21.11111,30.55556,25,5.55556,3.88889,NaN,82.67339,534.16198,'TABULADO','CTI',364,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','22',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,109.47411,707.32438,'TABULADO','CTI',482,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','23',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,127.18984,821.78766,'TABULADO','CTI',560,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','24',21.11111,33.33333,25,8.33333,3.88889,NaN,66.77466,647.15778,'TABULADO','CTI',294,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','25',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,101.97899,988.34641,'TABULADO','CTI',449,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','26',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,93.8025,606.0684,'TABULADO','CTI',413,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','27',23.88889,35,29.44444,5.55556,5.55556,NaN,123.32872,796.84054,'TABULADO','CTI',543,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','28',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,142.18007,918.64121,'TABULADO','CTI',626,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','29',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,76.54103,741.81011,'TABULADO','CTI',337,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','30',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,114.9251,1113.81578,'TABULADO','CTI',506,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','31',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,107.42999,694.11708,'TABULADO','CTI',473,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','32',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,138.09182,892.2266,'TABULADO','CTI',608,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','33',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,158.30592,1022.83214,'TABULADO','CTI',697,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','34',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,87.67014,849.66974,'TABULADO','CTI',386,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','35',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,128.77971,1248.09001,'TABULADO','CTI',567,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','36',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,120.37609,777.76332,'TABULADO','CTI',530,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','37',29.44444,40.55556,35,5.55556,5.55556,NaN,155.12617,1002.28745,'TABULADO','CTI',683,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','38',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','39',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,98.345,953.12694,'TABULADO','CTI',433,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','40',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,141.95294,1375.7606,'TABULADO','CTI',625,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','41',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,136.0477,879.0193,'TABULADO','CTI',599,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','42',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','43',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','44',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,113.33523,1098.40726,'TABULADO','CTI',499,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','45',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,159.44154,1545.2543,'TABULADO','CTI',702,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','46',21,32,27,5,6,NaN,123.32872,717.15648,'TABULADO','CTI',543,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','47',25.55556,35,29.44444,5.55556,3.88889,NaN,102.43324,661.83256,'TABULADO','CTI',451,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','48',27,37,32,5,5,NaN,138.54607,805.6454,'TABULADO','CTI',610,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-3I6','EVAPCO','AT 19-3I6','49',28,37,32,5,4,NaN,122.64734,713.19429,'TABULADO','CTI',540,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','1',10,19.44444,13.88889,5.55556,3.88889,NaN,38.15695,246.5363,'TABULADO','CTI',168,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','2',10,21.11111,15.55556,5.55556,5.55556,NaN,52.01156,336.05245,'TABULADO','CTI',229,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','3',10,22.22222,16.66667,5.55556,6.66667,NaN,61.09655,394.75157,'TABULADO','CTI',269,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','4',10,22.22222,13.88889,8.33333,3.88889,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','5',10,25,16.66667,8.33333,6.66667,NaN,48.60469,471.06043,'TABULADO','CTI',214,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','6',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,42.2452,272.9509,'TABULADO','CTI',186,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','7',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,57.0083,368.33697,'TABULADO','CTI',251,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','8',12.77778,25,19.44444,5.55556,6.66667,NaN,66.32041,428.50357,'TABULADO','CTI',292,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','9',12.77778,25,16.66667,8.33333,3.88889,NaN,34.06871,330.18254,'TABULADO','CTI',150,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','10',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,53.14718,515.08477,'TABULADO','CTI',234,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','11',15.55556,25,19.44444,5.55556,3.88889,NaN,46.78769,302.30046,'TABULADO','CTI',206,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','12',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,62.91354,406.4914,'TABULADO','CTI',277,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','13',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,72.67991,469.59295,'TABULADO','CTI',320,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','14',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,38.15695,369.80445,'TABULADO','CTI',168,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','15',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,58.14393,563.51154,'TABULADO','CTI',256,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','16',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,53.37431,344.85732,'TABULADO','CTI',235,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','17',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,70.40866,454.91817,'TABULADO','CTI',310,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','18',18.33333,30.55556,25,5.55556,6.66667,NaN,82.44627,532.6945,'TABULADO','CTI',363,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','19',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,43.60794,422.63365,'TABULADO','CTI',192,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','20',18.33333,33.33333,25,8.33333,6.66667,NaN,65.41192,633.95048,'TABULADO','CTI',288,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','21',21.11111,30.55556,25,5.55556,3.88889,NaN,59.96092,387.41418,'TABULADO','CTI',264,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','22',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,79.26652,512.14981,'TABULADO','CTI',349,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','23',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,92.21263,595.79606,'TABULADO','CTI',406,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','24',21.11111,33.33333,25,8.33333,3.88889,NaN,49.28606,477.66408,'TABULADO','CTI',217,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','25',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,74.04265,717.59673,'TABULADO','CTI',326,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','26',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,68.13741,440.24339,'TABULADO','CTI',300,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','27',23.88889,35,29.44444,5.55556,5.55556,NaN,89.48713,578.18632,'TABULADO','CTI',394,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','28',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,103.34174,667.70248,'TABULADO','CTI',455,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','29',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,55.87268,541.49937,'TABULADO','CTI',246,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','30',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,83.35477,807.84662,'TABULADO','CTI',367,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','31',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,77.67665,501.87747,'TABULADO','CTI',342,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','32',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,100.38912,648.62526,'TABULADO','CTI',442,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','33',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,115.15223,744.01133,'TABULADO','CTI',507,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','34',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,63.59492,616.34075,'TABULADO','CTI',280,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','35',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,93.34825,904.70017,'TABULADO','CTI',411,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','36',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,87.44301,564.97902,'TABULADO','CTI',385,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','37',29.44444,40.55556,35,5.55556,5.55556,NaN,112.88098,729.33655,'TABULADO','CTI',497,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','38',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,129.23396,834.99496,'TABULADO','CTI',569,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','39',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,71.31716,691.18212,'TABULADO','CTI',314,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','40',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,103.11462,999.3525,'TABULADO','CTI',454,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','41',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,98.79925,638.35292,'TABULADO','CTI',435,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','42',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,127.18984,821.78766,'TABULADO','CTI',560,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','43',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,143.31569,925.9786,'TABULADO','CTI',631,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','44',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,82.21914,796.84054,'TABULADO','CTI',362,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','45',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,116.06073,1124.82186,'TABULADO','CTI',511,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','46',21,32,27,5,6,NaN,89.48713,520.36769,'TABULADO','CTI',394,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','47',25.55556,35,29.44444,5.55556,3.88889,NaN,74.26978,479.8653,'TABULADO','CTI',327,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','48',27,37,32,5,5,NaN,100.61625,585.08347,'TABULADO','CTI',443,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6','EVAPCO','AT 19-4F6','49',28,37,32,5,4,NaN,88.80576,516.4055,'TABULADO','CTI',391,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','1',10,19.44444,13.88889,5.55556,3.88889,NaN,47.01481,303.76794,'TABULADO','CTI',207,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','2',10,21.11111,15.55556,5.55556,5.55556,NaN,62.91354,406.4914,'TABULADO','CTI',277,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','3',10,22.22222,16.66667,5.55556,6.66667,NaN,73.58841,475.46286,'TABULADO','CTI',324,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','4',10,22.22222,13.88889,8.33333,3.88889,NaN,38.15695,369.80445,'TABULADO','CTI',168,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','5',10,25,16.66667,8.33333,6.66667,NaN,59.05242,572.31641,'TABULADO','CTI',260,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','6',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,51.55731,333.1175,'TABULADO','CTI',227,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','7',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,68.81879,444.64582,'TABULADO','CTI',303,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','8',12.77778,25,19.44444,5.55556,6.66667,NaN,79.72077,515.08477,'TABULADO','CTI',351,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','9',12.77778,25,16.66667,8.33333,3.88889,NaN,42.47232,411.62757,'TABULADO','CTI',187,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','10',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,64.27629,622.9444,'TABULADO','CTI',283,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','11',15.55556,25,19.44444,5.55556,3.88889,NaN,57.0083,368.33697,'TABULADO','CTI',251,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','12',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,75.63253,488.67016,'TABULADO','CTI',333,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','13',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,86.98876,562.04406,'TABULADO','CTI',383,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','14',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,47.01481,455.65191,'TABULADO','CTI',207,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','15',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,69.95441,677.97482,'TABULADO','CTI',308,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','16',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,64.50342,416.76374,'TABULADO','CTI',284,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','17',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,84.49039,545.9018,'TABULADO','CTI',372,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','18',18.33333,30.55556,25,5.55556,6.66667,NaN,98.11787,633.95048,'TABULADO','CTI',432,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','19',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,53.14718,515.08477,'TABULADO','CTI',234,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','20',18.33333,33.33333,25,8.33333,6.66667,NaN,78.58515,761.62107,'TABULADO','CTI',346,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','21',21.11111,30.55556,25,5.55556,3.88889,NaN,72.45278,468.12547,'TABULADO','CTI',319,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','22',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,94.48388,610.47083,'TABULADO','CTI',416,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','23',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,109.24698,705.8569,'TABULADO','CTI',481,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','24',21.11111,33.33333,25,8.33333,3.88889,NaN,59.7338,578.92006,'TABULADO','CTI',263,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','25',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,88.35151,856.27339,'TABULADO','CTI',389,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','26',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,81.53777,526.82459,'TABULADO','CTI',359,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','27',23.88889,35,29.44444,5.55556,5.55556,NaN,106.06724,685.31221,'TABULADO','CTI',467,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','28',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,122.19309,789.50315,'TABULADO','CTI',538,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','29',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,67.45604,653.76143,'TABULADO','CTI',297,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','30',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,98.79925,957.52937,'TABULADO','CTI',435,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','31',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,92.66688,598.73101,'TABULADO','CTI',408,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','32',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,118.5591,766.0235,'TABULADO','CTI',522,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','33',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,136.0477,879.0193,'TABULADO','CTI',599,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','34',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,76.54103,741.81011,'TABULADO','CTI',337,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','35',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,110.60973,1071.99266,'TABULADO','CTI',487,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','36',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,103.56887,669.16995,'TABULADO','CTI',456,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','37',29.44444,40.55556,35,5.55556,5.55556,NaN,133.3222,861.40957,'TABULADO','CTI',587,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','38',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,152.40068,984.67772,'TABULADO','CTI',671,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','39',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,85.39889,827.65757,'TABULADO','CTI',376,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','40',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,121.96597,1182.0535,'TABULADO','CTI',537,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','41',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,116.96922,755.75115,'TABULADO','CTI',515,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','42',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,150.12943,970.00294,'TABULADO','CTI',661,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','43',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,168.98078,1091.80361,'TABULADO','CTI',744,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','44',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,97.66362,946.52329,'TABULADO','CTI',430,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','45',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,137.18332,1329.53504,'TABULADO','CTI',604,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','46',21,32,27,5,6,NaN,106.06724,616.78099,'TABULADO','CTI',467,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','47',25.55556,35,29.44444,5.55556,3.88889,NaN,88.80576,573.78389,'TABULADO','CTI',391,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','48',27,37,32,5,5,NaN,119.01335,692.06261,'TABULADO','CTI',524,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6','EVAPCO','AT 19-4G6','49',28,37,32,5,4,NaN,105.38586,612.8188,'TABULADO','CTI',464,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','1',10,19.44444,13.88889,5.55556,3.88889,NaN,52.46581,338.98741,'TABULADO','CTI',231,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','2',10,21.11111,15.55556,5.55556,5.55556,NaN,69.72729,450.51574,'TABULADO','CTI',307,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','3',10,22.22222,16.66667,5.55556,6.66667,NaN,81.31065,525.35711,'TABULADO','CTI',358,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','4',10,22.22222,13.88889,8.33333,3.88889,NaN,42.92657,416.03,'TABULADO','CTI',189,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','5',10,25,16.66667,8.33333,6.66667,NaN,65.41192,633.95048,'TABULADO','CTI',288,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','6',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,57.23543,369.80445,'TABULADO','CTI',252,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','7',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,76.08678,491.60512,'TABULADO','CTI',335,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','8',12.77778,25,19.44444,5.55556,6.66667,NaN,87.89726,567.91397,'TABULADO','CTI',387,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','9',12.77778,25,16.66667,8.33333,3.88889,NaN,47.46906,460.05434,'TABULADO','CTI',209,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','10',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,70.86291,686.77969,'TABULADO','CTI',312,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','11',15.55556,25,19.44444,5.55556,3.88889,NaN,63.36779,409.42635,'TABULADO','CTI',279,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','12',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,83.35477,538.56441,'TABULADO','CTI',367,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','13',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,95.39238,616.34075,'TABULADO','CTI',420,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','14',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,52.46581,508.48112,'TABULADO','CTI',231,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','15',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,77.44953,750.61498,'TABULADO','CTI',341,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','16',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,71.31716,460.78808,'TABULADO','CTI',314,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','17',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,92.66688,598.73101,'TABULADO','CTI',408,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','18',18.33333,30.55556,25,5.55556,6.66667,NaN,107.42999,694.11708,'TABULADO','CTI',473,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','19',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,59.05242,572.31641,'TABULADO','CTI',260,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','20',18.33333,33.33333,25,8.33333,6.66667,NaN,86.76164,840.86488,'TABULADO','CTI',382,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','21',21.11111,30.55556,25,5.55556,3.88889,NaN,79.9479,516.55224,'TABULADO','CTI',352,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','22',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,103.56887,669.16995,'TABULADO','CTI',456,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','23',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,119.92185,774.82837,'TABULADO','CTI',528,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','24',21.11111,33.33333,25,8.33333,3.88889,NaN,66.32041,642.75535,'TABULADO','CTI',292,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','25',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,96.98225,939.91964,'TABULADO','CTI',427,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','26',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,89.94138,581.12128,'TABULADO','CTI',396,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','27',23.88889,35,29.44444,5.55556,5.55556,NaN,116.28785,751.34872,'TABULADO','CTI',512,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','28',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,133.77645,864.34452,'TABULADO','CTI',589,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','29',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,74.4969,721.99916,'TABULADO','CTI',328,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','30',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,108.56561,1052.1817,'TABULADO','CTI',478,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','31',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,101.75187,657.43013,'TABULADO','CTI',448,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','32',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,129.91533,839.3974,'TABULADO','CTI',572,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','33',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,148.99381,962.66555,'TABULADO','CTI',656,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','34',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,84.26327,816.65149,'TABULADO','CTI',371,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','35',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,121.05747,1173.24864,'TABULADO','CTI',533,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','36',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,113.56235,733.73898,'TABULADO','CTI',500,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','37',29.44444,40.55556,35,5.55556,5.55556,NaN,146.04119,943.58833,'TABULADO','CTI',643,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','38',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,166.93666,1078.59631,'TABULADO','CTI',735,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','39',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,93.8025,909.1026,'TABULADO','CTI',413,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','40',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,133.77645,1296.51678,'TABULADO','CTI',589,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','41',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,128.09833,827.65757,'TABULADO','CTI',564,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','42',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,164.43829,1062.45405,'TABULADO','CTI',724,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','43',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','44',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,106.97574,1036.77318,'TABULADO','CTI',471,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','45',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,150.12943,1455.00441,'TABULADO','CTI',661,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','46',21,32,27,5,6,NaN,116.28785,676.21385,'TABULADO','CTI',512,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','47',25.55556,35,29.44444,5.55556,3.88889,NaN,97.4365,629.54805,'TABULADO','CTI',429,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','48',27,37,32,5,5,NaN,130.36958,758.09912,'TABULADO','CTI',574,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6','EVAPCO','AT 19-4H6','49',28,37,32,5,4,NaN,115.60648,672.25166,'TABULADO','CTI',509,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','1',10,19.44444,13.88889,5.55556,3.88889,NaN,58.14393,375.67436,'TABULADO','CTI',256,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','2',10,21.11111,15.55556,5.55556,5.55556,NaN,76.99528,497.47503,'TABULADO','CTI',339,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','3',10,22.22222,16.66667,5.55556,6.66667,NaN,89.48713,578.18632,'TABULADO','CTI',394,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','4',10,22.22222,13.88889,8.33333,3.88889,NaN,47.92331,464.45678,'TABULADO','CTI',211,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','5',10,25,16.66667,8.33333,6.66667,NaN,72.45278,702.18821,'TABULADO','CTI',319,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','6',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,63.59492,410.89383,'TABULADO','CTI',280,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','7',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,84.03614,542.96685,'TABULADO','CTI',370,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','8',12.77778,25,19.44444,5.55556,6.66667,NaN,96.528,623.67814,'TABULADO','CTI',425,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','9',12.77778,25,16.66667,8.33333,3.88889,NaN,52.92006,512.88355,'TABULADO','CTI',233,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','10',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,78.35802,759.41985,'TABULADO','CTI',345,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','11',15.55556,25,19.44444,5.55556,3.88889,NaN,69.95441,451.98321,'TABULADO','CTI',308,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','12',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,91.75838,592.8611,'TABULADO','CTI',404,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','13',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,104.70449,676.50734,'TABULADO','CTI',461,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','14',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,58.14393,563.51154,'TABULADO','CTI',256,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','15',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,85.39889,827.65757,'TABULADO','CTI',376,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','16',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,78.81227,509.21485,'TABULADO','CTI',347,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','17',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,101.75187,657.43013,'TABULADO','CTI',448,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','18',18.33333,30.55556,25,5.55556,6.66667,NaN,117.87772,761.62107,'TABULADO','CTI',519,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','19',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,65.41192,633.95048,'TABULADO','CTI',288,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','20',18.33333,33.33333,25,8.33333,6.66667,NaN,95.16525,922.3099,'TABULADO','CTI',419,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','21',21.11111,30.55556,25,5.55556,3.88889,NaN,88.12439,569.38145,'TABULADO','CTI',388,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','22',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,113.56235,733.73898,'TABULADO','CTI',500,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','23',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,131.27808,848.20227,'TABULADO','CTI',578,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','24',21.11111,33.33333,25,8.33333,3.88889,NaN,73.36128,710.99308,'TABULADO','CTI',323,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','25',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,106.52149,1032.37075,'TABULADO','CTI',469,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','26',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,98.57212,636.88544,'TABULADO','CTI',434,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','27',23.88889,35,29.44444,5.55556,5.55556,NaN,127.41696,823.25514,'TABULADO','CTI',561,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','28',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,146.49544,946.52329,'TABULADO','CTI',645,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','29',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,82.21914,796.84054,'TABULADO','CTI',362,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','30',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,118.78622,1151.23647,'TABULADO','CTI',523,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','31',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,111.51823,720.53168,'TABULADO','CTI',491,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','32',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,142.40719,920.10869,'TABULADO','CTI',627,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','33',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,163.07554,1053.64918,'TABULADO','CTI',718,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','34',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,92.66688,898.09652,'TABULADO','CTI',408,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','35',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,132.64083,1285.5107,'TABULADO','CTI',584,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','36',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,124.46434,804.17793,'TABULADO','CTI',548,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','37',29.44444,40.55556,35,5.55556,5.55556,NaN,159.66867,1031.63701,'TABULADO','CTI',703,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','38',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','39',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,102.88749,997.15128,'TABULADO','CTI',453,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','40',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,146.49544,1419.78493,'TABULADO','CTI',645,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','41',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,140.36307,906.90138,'TABULADO','CTI',618,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','42',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','43',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','44',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,117.42347,1138.02916,'TABULADO','CTI',517,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','45',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,164.43829,1593.68107,'TABULADO','CTI',724,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','46',21,32,27,5,6,NaN,127.41696,740.92963,'TABULADO','CTI',561,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','47',25.55556,35,29.44444,5.55556,3.88889,NaN,106.97574,691.18212,'TABULADO','CTI',471,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','48',27,37,32,5,5,NaN,142.86144,830.73928,'TABULADO','CTI',629,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6','EVAPCO','AT 19-4I6','49',28,37,32,5,4,NaN,126.50846,735.64671,'TABULADO','CTI',557,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','1',10,19.44444,13.88889,5.55556,3.88889,NaN,64.27629,415.29627,'TABULADO','CTI',283,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','2',10,21.11111,15.55556,5.55556,5.55556,NaN,84.71752,547.36928,'TABULADO','CTI',373,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','3',10,22.22222,16.66667,5.55556,6.66667,NaN,97.89075,632.483,'TABULADO','CTI',431,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','4',10,22.22222,13.88889,8.33333,3.88889,NaN,53.14718,515.08477,'TABULADO','CTI',234,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','5',10,25,16.66667,8.33333,6.66667,NaN,79.49365,770.42593,'TABULADO','CTI',350,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','6',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,70.18153,453.45069,'TABULADO','CTI',309,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','7',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,91.98551,594.32858,'TABULADO','CTI',405,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','8',12.77778,25,19.44444,5.55556,6.66667,NaN,105.38586,680.90978,'TABULADO','CTI',464,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','9',12.77778,25,16.66667,8.33333,3.88889,NaN,58.37105,565.71276,'TABULADO','CTI',257,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','10',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,86.08026,834.26122,'TABULADO','CTI',379,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','11',15.55556,25,19.44444,5.55556,3.88889,NaN,76.99528,497.47503,'TABULADO','CTI',339,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','12',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,100.38912,648.62526,'TABULADO','CTI',442,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','13',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,114.24373,738.14142,'TABULADO','CTI',503,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','14',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,64.27629,622.9444,'TABULADO','CTI',283,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','15',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,93.34825,904.70017,'TABULADO','CTI',411,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','16',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,86.53451,559.10911,'TABULADO','CTI',381,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','17',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,111.06398,717.59673,'TABULADO','CTI',489,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','18',18.33333,30.55556,25,5.55556,6.66667,NaN,128.55258,830.59253,'TABULADO','CTI',566,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','19',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,71.99853,697.78577,'TABULADO','CTI',317,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','20',18.33333,33.33333,25,8.33333,6.66667,NaN,104.02312,1008.15736,'TABULADO','CTI',458,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','21',21.11111,30.55556,25,5.55556,3.88889,NaN,96.30088,622.21066,'TABULADO','CTI',424,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','22',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,124.01009,801.24297,'TABULADO','CTI',546,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','23',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,143.08857,924.51112,'TABULADO','CTI',630,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','24',21.11111,33.33333,25,8.33333,3.88889,NaN,80.62927,781.43202,'TABULADO','CTI',355,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','25',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,116.28785,1127.02308,'TABULADO','CTI',512,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','26',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,107.65711,695.58456,'TABULADO','CTI',474,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','27',23.88889,35,29.44444,5.55556,5.55556,NaN,139.00032,898.09652,'TABULADO','CTI',612,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','28',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,159.89579,1033.10449,'TABULADO','CTI',704,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','29',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,90.16851,873.88313,'TABULADO','CTI',397,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','30',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,129.68821,1256.89488,'TABULADO','CTI',571,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','31',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,121.73884,786.56819,'TABULADO','CTI',536,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','32',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,155.12617,1002.28745,'TABULADO','CTI',683,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','33',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','34',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,101.29762,981.74276,'TABULADO','CTI',446,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','35',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,144.67844,1402.1752,'TABULADO','CTI',637,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','36',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,135.82057,877.55183,'TABULADO','CTI',598,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','37',29.44444,40.55556,35,5.55556,5.55556,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','38',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','39',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,112.42673,1089.60239,'TABULADO','CTI',495,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','40',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,159.66867,1547.45552,'TABULADO','CTI',703,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','41',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,153.08205,989.08015,'TABULADO','CTI',674,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','42',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','43',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','44',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,128.09833,1241.48636,'TABULADO','CTI',564,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','45',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','46',21,32,27,5,6,NaN,139.00032,808.28686,'TABULADO','CTI',612,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','47',25.55556,35,29.44444,5.55556,3.88889,NaN,116.7421,754.28368,'TABULADO','CTI',514,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','48',27,37,32,5,5,NaN,155.80755,906.0209,'TABULADO','CTI',686,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6','EVAPCO','AT 19-4J6','49',28,37,32,5,4,NaN,138.09182,803.00394,'TABULADO','CTI',608,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','1',10,19.44444,13.88889,5.55556,3.88889,NaN,38.83832,250.93873,'TABULADO','CTI',171,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','2',10,21.11111,15.55556,5.55556,5.55556,NaN,52.92006,341.92237,'TABULADO','CTI',233,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','3',10,22.22222,16.66667,5.55556,6.66667,NaN,62.23217,402.08896,'TABULADO','CTI',274,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','4',10,22.22222,13.88889,8.33333,3.88889,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','5',10,25,16.66667,8.33333,6.66667,NaN,49.28606,477.66408,'TABULADO','CTI',217,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','6',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,42.92657,277.35334,'TABULADO','CTI',189,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','7',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,57.9168,374.20688,'TABULADO','CTI',255,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','8',12.77778,25,19.44444,5.55556,6.66667,NaN,67.45604,435.84096,'TABULADO','CTI',297,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','9',12.77778,25,16.66667,8.33333,3.88889,NaN,34.75008,336.78619,'TABULADO','CTI',153,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','10',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,54.05568,523.88963,'TABULADO','CTI',238,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','11',15.55556,25,19.44444,5.55556,3.88889,NaN,47.69619,308.17037,'TABULADO','CTI',210,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','12',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,64.04917,413.82879,'TABULADO','CTI',282,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','13',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,73.81553,476.93034,'TABULADO','CTI',325,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','14',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,38.83832,376.4081,'TABULADO','CTI',171,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','15',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,59.05242,572.31641,'TABULADO','CTI',260,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','16',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,54.2828,350.72723,'TABULADO','CTI',239,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','17',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,71.54428,462.25556,'TABULADO','CTI',315,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','18',18.33333,30.55556,25,5.55556,6.66667,NaN,83.80902,541.49937,'TABULADO','CTI',369,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','19',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,44.28932,429.23731,'TABULADO','CTI',195,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','20',18.33333,33.33333,25,8.33333,6.66667,NaN,66.54754,644.95657,'TABULADO','CTI',293,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','21',21.11111,30.55556,25,5.55556,3.88889,NaN,61.09655,394.75157,'TABULADO','CTI',269,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','22',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,80.62927,520.95468,'TABULADO','CTI',355,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','23',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,93.8025,606.0684,'TABULADO','CTI',413,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','24',21.11111,33.33333,25,8.33333,3.88889,NaN,49.96744,484.26773,'TABULADO','CTI',220,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','25',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,75.17828,728.60281,'TABULADO','CTI',331,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','26',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,69.04591,446.1133,'TABULADO','CTI',304,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','27',23.88889,35,29.44444,5.55556,5.55556,NaN,90.84988,586.99119,'TABULADO','CTI',400,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','28',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,104.93161,677.97482,'TABULADO','CTI',462,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','29',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,56.78118,550.30424,'TABULADO','CTI',250,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','30',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,84.49039,818.85271,'TABULADO','CTI',372,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','31',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,79.0394,510.68233,'TABULADO','CTI',348,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','32',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,101.75187,657.43013,'TABULADO','CTI',448,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','33',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,116.96922,755.75115,'TABULADO','CTI',515,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','34',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,64.73054,627.34683,'TABULADO','CTI',285,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','35',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,94.711,917.90747,'TABULADO','CTI',417,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','36',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,88.57864,572.31641,'TABULADO','CTI',390,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','37',29.44444,40.55556,35,5.55556,5.55556,NaN,114.47085,739.6089,'TABULADO','CTI',504,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','38',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,131.05096,846.73479,'TABULADO','CTI',577,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','39',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,72.45278,702.18821,'TABULADO','CTI',319,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','40',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,104.70449,1014.76102,'TABULADO','CTI',461,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','41',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,100.38912,648.62526,'TABULADO','CTI',442,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','42',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,129.00683,833.52749,'TABULADO','CTI',568,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','43',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,145.35981,939.1859,'TABULADO','CTI',640,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','44',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,83.35477,807.84662,'TABULADO','CTI',367,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','45',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,117.87772,1142.4316,'TABULADO','CTI',519,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','46',21,32,27,5,6,NaN,90.84988,528.29207,'TABULADO','CTI',400,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','47',25.55556,35,29.44444,5.55556,3.88889,NaN,75.4054,487.20269,'TABULADO','CTI',332,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','48',27,37,32,5,5,NaN,102.20612,594.32858,'TABULADO','CTI',450,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4F6T','EVAPCO','AT 19-4F6T','49',28,37,32,5,4,NaN,90.16851,524.32988,'TABULADO','CTI',397,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','1',10,19.44444,13.88889,5.55556,3.88889,NaN,47.92331,309.63785,'TABULADO','CTI',211,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','2',10,21.11111,15.55556,5.55556,5.55556,NaN,64.04917,413.82879,'TABULADO','CTI',282,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','3',10,22.22222,16.66667,5.55556,6.66667,NaN,74.72403,482.80025,'TABULADO','CTI',329,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','4',10,22.22222,13.88889,8.33333,3.88889,NaN,38.83832,376.4081,'TABULADO','CTI',171,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','5',10,25,16.66667,8.33333,6.66667,NaN,59.96092,581.12128,'TABULADO','CTI',264,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','6',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,52.46581,338.98741,'TABULADO','CTI',231,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','7',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,69.95441,451.98321,'TABULADO','CTI',308,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','8',12.77778,25,19.44444,5.55556,6.66667,NaN,80.8564,522.42216,'TABULADO','CTI',356,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','9',12.77778,25,16.66667,8.33333,3.88889,NaN,43.15369,418.23122,'TABULADO','CTI',190,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','10',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,65.18479,631.74927,'TABULADO','CTI',287,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','11',15.55556,25,19.44444,5.55556,3.88889,NaN,57.9168,374.20688,'TABULADO','CTI',255,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','12',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,76.76815,496.00755,'TABULADO','CTI',338,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','13',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,88.12439,569.38145,'TABULADO','CTI',388,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','14',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,47.92331,464.45678,'TABULADO','CTI',211,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','15',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,71.09003,688.98091,'TABULADO','CTI',313,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','16',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,65.63904,424.10113,'TABULADO','CTI',289,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','17',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,85.62601,553.23919,'TABULADO','CTI',377,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','18',18.33333,30.55556,25,5.55556,6.66667,NaN,99.48062,642.75535,'TABULADO','CTI',438,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','19',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,54.05568,523.88963,'TABULADO','CTI',238,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','20',18.33333,33.33333,25,8.33333,6.66667,NaN,79.9479,774.82837,'TABULADO','CTI',352,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','21',21.11111,30.55556,25,5.55556,3.88889,NaN,73.58841,475.46286,'TABULADO','CTI',324,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','22',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,95.84663,619.2757,'TABULADO','CTI',422,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','23',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,110.83686,716.12925,'TABULADO','CTI',488,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','24',21.11111,33.33333,25,8.33333,3.88889,NaN,60.6423,587.72493,'TABULADO','CTI',267,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','25',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,89.71426,869.4807,'TABULADO','CTI',395,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','26',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,82.90052,535.62946,'TABULADO','CTI',365,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','27',23.88889,35,29.44444,5.55556,5.55556,NaN,107.65711,695.58456,'TABULADO','CTI',474,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','28',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,124.01009,801.24297,'TABULADO','CTI',546,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','29',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,68.59166,664.76752,'TABULADO','CTI',302,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','30',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,100.38912,972.93789,'TABULADO','CTI',442,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','31',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,94.02963,607.53588,'TABULADO','CTI',414,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','32',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,120.37609,777.76332,'TABULADO','CTI',530,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','33',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,138.09182,892.2266,'TABULADO','CTI',608,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','34',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,77.67665,752.8162,'TABULADO','CTI',342,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','35',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,112.19961,1087.40117,'TABULADO','CTI',494,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','36',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,105.15874,679.4423,'TABULADO','CTI',463,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','37',29.44444,40.55556,35,5.55556,5.55556,NaN,135.1392,873.14939,'TABULADO','CTI',595,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','38',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,154.67193,999.3525,'TABULADO','CTI',681,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','39',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,86.76164,840.86488,'TABULADO','CTI',382,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','40',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,123.78297,1199.66324,'TABULADO','CTI',545,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','41',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,118.5591,766.0235,'TABULADO','CTI',522,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','42',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,152.40068,984.67772,'TABULADO','CTI',671,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','43',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','44',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,99.02637,959.73059,'TABULADO','CTI',436,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','45',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,139.22745,1349.34599,'TABULADO','CTI',613,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','46',21,32,27,5,6,NaN,107.65711,626.0261,'TABULADO','CTI',474,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','47',25.55556,35,29.44444,5.55556,3.88889,NaN,90.16851,582.58875,'TABULADO','CTI',397,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','48',27,37,32,5,5,NaN,120.83034,702.62845,'TABULADO','CTI',532,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4G6T','EVAPCO','AT 19-4G6T','49',28,37,32,5,4,NaN,106.97574,622.06391,'TABULADO','CTI',471,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','1',10,19.44444,13.88889,5.55556,3.88889,NaN,53.37431,344.85732,'TABULADO','CTI',235,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','2',10,21.11111,15.55556,5.55556,5.55556,NaN,70.86291,457.85313,'TABULADO','CTI',312,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','3',10,22.22222,16.66667,5.55556,6.66667,NaN,82.67339,534.16198,'TABULADO','CTI',364,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','4',10,22.22222,13.88889,8.33333,3.88889,NaN,43.60794,422.63365,'TABULADO','CTI',192,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','5',10,25,16.66667,8.33333,6.66667,NaN,66.54754,644.95657,'TABULADO','CTI',293,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','6',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,58.37105,377.14184,'TABULADO','CTI',257,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','7',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,77.2224,498.94251,'TABULADO','CTI',340,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','8',12.77778,25,19.44444,5.55556,6.66667,NaN,89.26001,576.71884,'TABULADO','CTI',393,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','9',12.77778,25,16.66667,8.33333,3.88889,NaN,48.15044,466.65799,'TABULADO','CTI',212,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','10',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,71.99853,697.78577,'TABULADO','CTI',317,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','11',15.55556,25,19.44444,5.55556,3.88889,NaN,64.27629,415.29627,'TABULADO','CTI',283,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','12',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,84.71752,547.36928,'TABULADO','CTI',373,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','13',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,96.98225,626.61309,'TABULADO','CTI',427,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','14',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,53.37431,517.28598,'TABULADO','CTI',235,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','15',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,78.58515,761.62107,'TABULADO','CTI',346,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','16',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,72.45278,468.12547,'TABULADO','CTI',319,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','17',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,94.02963,607.53588,'TABULADO','CTI',414,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','18',18.33333,30.55556,25,5.55556,6.66667,NaN,109.01986,704.38942,'TABULADO','CTI',480,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','19',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,59.96092,581.12128,'TABULADO','CTI',264,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','20',18.33333,33.33333,25,8.33333,6.66667,NaN,88.12439,854.07218,'TABULADO','CTI',388,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','21',21.11111,30.55556,25,5.55556,3.88889,NaN,81.08352,523.88963,'TABULADO','CTI',357,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','22',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,105.15874,679.4423,'TABULADO','CTI',463,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','23',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,121.51172,785.10071,'TABULADO','CTI',535,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','24',21.11111,33.33333,25,8.33333,3.88889,NaN,67.22891,651.56022,'TABULADO','CTI',296,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','25',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,98.57212,955.32816,'TABULADO','CTI',434,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','26',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,91.07701,588.45867,'TABULADO','CTI',401,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','27',23.88889,35,29.44444,5.55556,5.55556,NaN,118.10485,763.08854,'TABULADO','CTI',520,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','28',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,135.82057,877.55183,'TABULADO','CTI',598,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','29',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,75.85965,735.20646,'TABULADO','CTI',334,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','30',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,110.15548,1067.59022,'TABULADO','CTI',485,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','31',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,103.11462,666.235,'TABULADO','CTI',454,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','32',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,131.95945,852.6047,'TABULADO','CTI',581,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','33',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,151.03793,975.87285,'TABULADO','CTI',665,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','34',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,85.62601,829.85879,'TABULADO','CTI',377,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','35',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,122.87447,1190.85837,'TABULADO','CTI',541,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','36',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,115.15223,744.01133,'TABULADO','CTI',507,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','37',29.44444,40.55556,35,5.55556,5.55556,NaN,148.08531,956.79564,'TABULADO','CTI',652,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','38',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,169.43503,1094.73856,'TABULADO','CTI',746,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','39',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,95.16525,922.3099,'TABULADO','CTI',419,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','40',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,135.59345,1314.12652,'TABULADO','CTI',597,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','41',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,129.91533,839.3974,'TABULADO','CTI',572,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','42',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,166.70953,1077.12883,'TABULADO','CTI',734,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','43',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','44',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,108.56561,1052.1817,'TABULADO','CTI',478,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','45',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,152.40068,1477.01658,'TABULADO','CTI',671,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','46',21,32,27,5,6,NaN,117.87772,685.45896,'TABULADO','CTI',519,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','47',25.55556,35,29.44444,5.55556,3.88889,NaN,98.79925,638.35292,'TABULADO','CTI',435,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','48',27,37,32,5,5,NaN,132.4137,769.98569,'TABULADO','CTI',583,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4H6T','EVAPCO','AT 19-4H6T','49',28,37,32,5,4,NaN,117.19635,681.49677,'TABULADO','CTI',516,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','1',10,19.44444,13.88889,5.55556,3.88889,NaN,59.27955,383.01175,'TABULADO','CTI',261,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','2',10,21.11111,15.55556,5.55556,5.55556,NaN,78.1309,504.81242,'TABULADO','CTI',344,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','3',10,22.22222,16.66667,5.55556,6.66667,NaN,90.84988,586.99119,'TABULADO','CTI',400,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','4',10,22.22222,13.88889,8.33333,3.88889,NaN,48.60469,471.06043,'TABULADO','CTI',214,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','5',10,25,16.66667,8.33333,6.66667,NaN,73.58841,713.19429,'TABULADO','CTI',324,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','6',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,64.73054,418.23122,'TABULADO','CTI',285,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','7',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,85.17177,550.30424,'TABULADO','CTI',375,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','8',12.77778,25,19.44444,5.55556,6.66667,NaN,97.89075,632.483,'TABULADO','CTI',431,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','9',12.77778,25,16.66667,8.33333,3.88889,NaN,53.82856,521.68842,'TABULADO','CTI',237,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','10',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,79.72077,772.62715,'TABULADO','CTI',351,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','11',15.55556,25,19.44444,5.55556,3.88889,NaN,71.09003,459.3206,'TABULADO','CTI',313,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','12',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,93.12113,601.66597,'TABULADO','CTI',410,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','13',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,106.29436,686.77969,'TABULADO','CTI',468,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','14',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,59.27955,574.51762,'TABULADO','CTI',261,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','15',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,86.76164,840.86488,'TABULADO','CTI',382,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','16',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,80.17502,518.01972,'TABULADO','CTI',353,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','17',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,103.34174,667.70248,'TABULADO','CTI',455,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','18',18.33333,30.55556,25,5.55556,6.66667,NaN,119.4676,771.89341,'TABULADO','CTI',526,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','19',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,66.54754,644.95657,'TABULADO','CTI',293,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','20',18.33333,33.33333,25,8.33333,6.66667,NaN,96.75513,937.71842,'TABULADO','CTI',426,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','21',21.11111,30.55556,25,5.55556,3.88889,NaN,89.48713,578.18632,'TABULADO','CTI',394,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','22',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,115.15223,744.01133,'TABULADO','CTI',507,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','23',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,133.09508,859.94209,'TABULADO','CTI',586,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','24',21.11111,33.33333,25,8.33333,3.88889,NaN,74.4969,721.99916,'TABULADO','CTI',328,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','25',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,108.11136,1047.77927,'TABULADO','CTI',476,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','26',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,100.162,647.15778,'TABULADO','CTI',441,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','27',23.88889,35,29.44444,5.55556,5.55556,NaN,129.23396,834.99496,'TABULADO','CTI',569,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','28',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,148.76668,961.19807,'TABULADO','CTI',655,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','29',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,83.58189,810.04784,'TABULADO','CTI',368,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','30',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,120.60322,1168.8462,'TABULADO','CTI',531,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','31',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,113.1081,730.80403,'TABULADO','CTI',498,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','32',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,144.45131,933.31599,'TABULADO','CTI',636,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','33',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,165.57391,1069.79144,'TABULADO','CTI',729,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','34',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,94.02963,911.30382,'TABULADO','CTI',414,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','35',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,134.68495,1305.32165,'TABULADO','CTI',593,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','36',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,126.28134,815.91775,'TABULADO','CTI',556,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','37',29.44444,40.55556,35,5.55556,5.55556,NaN,162.16704,1047.77927,'TABULADO','CTI',714,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','38',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','39',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,104.47737,1012.5598,'TABULADO','CTI',460,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','40',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,148.53956,1439.59589,'TABULADO','CTI',654,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','41',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,142.40719,920.10869,'TABULADO','CTI',627,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','42',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','43',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','44',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,119.01335,1153.43768,'TABULADO','CTI',524,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','45',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,166.70953,1615.69324,'TABULADO','CTI',734,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','46',21,32,27,5,6,NaN,129.23396,751.49547,'TABULADO','CTI',569,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','47',25.55556,35,29.44444,5.55556,3.88889,NaN,108.56561,701.45447,'TABULADO','CTI',478,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','48',27,37,32,5,5,NaN,144.90556,842.62585,'TABULADO','CTI',638,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4I6T','EVAPCO','AT 19-4I6T','49',28,37,32,5,4,NaN,128.32546,746.21255,'TABULADO','CTI',565,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','1',10,19.44444,13.88889,5.55556,3.88889,NaN,65.41192,422.63365,'TABULADO','CTI',288,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','2',10,21.11111,15.55556,5.55556,5.55556,NaN,85.85314,554.70667,'TABULADO','CTI',378,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','3',10,22.22222,16.66667,5.55556,6.66667,NaN,99.2535,641.28787,'TABULADO','CTI',437,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','4',10,22.22222,13.88889,8.33333,3.88889,NaN,54.05568,523.88963,'TABULADO','CTI',238,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','5',10,25,16.66667,8.33333,6.66667,NaN,80.8564,783.63324,'TABULADO','CTI',356,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','6',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,71.31716,460.78808,'TABULADO','CTI',314,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','7',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,93.34825,603.13344,'TABULADO','CTI',411,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','8',12.77778,25,19.44444,5.55556,6.66667,NaN,106.97574,691.18212,'TABULADO','CTI',471,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','9',12.77778,25,16.66667,8.33333,3.88889,NaN,59.50667,576.71884,'TABULADO','CTI',262,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','10',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,87.44301,847.46853,'TABULADO','CTI',385,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','11',15.55556,25,19.44444,5.55556,3.88889,NaN,78.35802,506.2799,'TABULADO','CTI',345,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','12',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,101.75187,657.43013,'TABULADO','CTI',448,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','13',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,116.06073,749.88124,'TABULADO','CTI',511,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','14',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,65.41192,633.95048,'TABULADO','CTI',288,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','15',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,94.93813,920.10869,'TABULADO','CTI',418,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','16',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,87.89726,567.91397,'TABULADO','CTI',387,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','17',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,112.88098,729.33655,'TABULADO','CTI',497,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','18',18.33333,30.55556,25,5.55556,6.66667,NaN,130.36958,842.33235,'TABULADO','CTI',574,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','19',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,73.36128,710.99308,'TABULADO','CTI',323,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','20',18.33333,33.33333,25,8.33333,6.66667,NaN,105.61299,1023.56588,'TABULADO','CTI',465,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','21',21.11111,30.55556,25,5.55556,3.88889,NaN,97.66362,631.01553,'TABULADO','CTI',430,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','22',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,125.82709,812.98279,'TABULADO','CTI',554,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','23',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,145.35981,939.1859,'TABULADO','CTI',640,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','24',21.11111,33.33333,25,8.33333,3.88889,NaN,81.76489,792.4381,'TABULADO','CTI',360,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','25',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,117.87772,1142.4316,'TABULADO','CTI',519,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','26',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,109.24698,705.8569,'TABULADO','CTI',481,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','27',23.88889,35,29.44444,5.55556,5.55556,NaN,141.04444,911.30382,'TABULADO','CTI',621,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','28',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,162.16704,1047.77927,'TABULADO','CTI',714,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','29',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,91.53126,887.09043,'TABULADO','CTI',403,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','30',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,131.50521,1274.50462,'TABULADO','CTI',579,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','31',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,123.32872,796.84054,'TABULADO','CTI',543,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','32',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,157.39742,1016.96223,'TABULADO','CTI',693,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','33',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','34',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,102.88749,997.15128,'TABULADO','CTI',453,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','35',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,146.72256,1421.98615,'TABULADO','CTI',646,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','36',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,137.63757,889.29165,'TABULADO','CTI',606,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','37',29.44444,40.55556,35,5.55556,5.55556,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','38',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','39',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,114.0166,1105.01091,'TABULADO','CTI',502,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','40',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,161.93992,1569.46769,'TABULADO','CTI',713,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','41',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,155.12617,1002.28745,'TABULADO','CTI',683,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','42',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','43',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','44',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,129.91533,1259.0961,'TABULADO','CTI',572,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','45',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','46',21,32,27,5,6,NaN,141.04444,820.17344,'TABULADO','CTI',621,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','47',25.55556,35,29.44444,5.55556,3.88889,NaN,118.33197,764.55602,'TABULADO','CTI',521,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','48',27,37,32,5,5,NaN,158.0788,919.2282,'TABULADO','CTI',696,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-4J6T','EVAPCO','AT 19-4J6T','49',28,37,32,5,4,NaN,140.13594,814.89052,'TABULADO','CTI',617,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','1',10,19.44444,13.88889,5.55556,3.88889,NaN,40.20107,259.7436,'TABULADO','CTI',177,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','2',10,21.11111,15.55556,5.55556,5.55556,NaN,54.50993,352.19471,'TABULADO','CTI',240,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','3',10,22.22222,16.66667,5.55556,6.66667,NaN,64.04917,413.82879,'TABULADO','CTI',282,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','4',10,22.22222,13.88889,8.33333,3.88889,NaN,32.25171,312.57281,'TABULADO','CTI',142,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','5',10,25,16.66667,8.33333,6.66667,NaN,50.87593,493.0726,'TABULADO','CTI',224,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','6',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,44.28932,286.1582,'TABULADO','CTI',195,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','7',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,59.7338,385.94671,'TABULADO','CTI',263,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','8',12.77778,25,19.44444,5.55556,6.66667,NaN,69.50016,449.04826,'TABULADO','CTI',306,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','9',12.77778,25,16.66667,8.33333,3.88889,NaN,35.8857,347.79228,'TABULADO','CTI',158,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','10',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,55.41843,537.09694,'TABULADO','CTI',244,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','11',15.55556,25,19.44444,5.55556,3.88889,NaN,49.05894,316.97524,'TABULADO','CTI',216,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','12',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,65.86617,425.56861,'TABULADO','CTI',290,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','13',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,75.85965,490.13764,'TABULADO','CTI',334,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','14',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,40.20107,389.6154,'TABULADO','CTI',177,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','15',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,60.86942,589.92614,'TABULADO','CTI',268,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','16',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,55.87268,360.99958,'TABULADO','CTI',246,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','17',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,73.58841,475.46286,'TABULADO','CTI',324,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','18',18.33333,30.55556,25,5.55556,6.66667,NaN,86.08026,556.17415,'TABULADO','CTI',379,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','19',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,45.65207,442.44461,'TABULADO','CTI',201,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','20',18.33333,33.33333,25,8.33333,6.66667,NaN,68.36454,662.5663,'TABULADO','CTI',301,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','21',21.11111,30.55556,25,5.55556,3.88889,NaN,62.91354,406.4914,'TABULADO','CTI',277,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','22',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,82.67339,534.16198,'TABULADO','CTI',364,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','23',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,96.07375,620.74318,'TABULADO','CTI',423,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','24',21.11111,33.33333,25,8.33333,3.88889,NaN,51.55731,499.67625,'TABULADO','CTI',227,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','25',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,77.2224,748.41376,'TABULADO','CTI',340,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','26',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,71.09003,459.3206,'TABULADO','CTI',313,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','27',23.88889,35,29.44444,5.55556,5.55556,NaN,93.34825,603.13344,'TABULADO','CTI',411,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','28',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,107.65711,695.58456,'TABULADO','CTI',474,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','29',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,58.37105,565.71276,'TABULADO','CTI',257,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','30',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,86.76164,840.86488,'TABULADO','CTI',382,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','31',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,81.08352,523.88963,'TABULADO','CTI',357,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','32',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,104.47737,675.03987,'TABULADO','CTI',460,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','33',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,119.69472,773.36089,'TABULADO','CTI',527,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','34',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,66.54754,644.95657,'TABULADO','CTI',293,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','35',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,97.20937,942.12086,'TABULADO','CTI',428,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','36',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,91.07701,588.45867,'TABULADO','CTI',401,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','37',29.44444,40.55556,35,5.55556,5.55556,NaN,117.19635,757.21863,'TABULADO','CTI',516,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','38',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,133.3222,861.40957,'TABULADO','CTI',587,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','39',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,74.4969,721.99916,'TABULADO','CTI',328,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','40',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,107.42999,1041.17562,'TABULADO','CTI',473,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','41',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,102.88749,664.76752,'TABULADO','CTI',453,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','42',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,131.50521,849.66974,'TABULADO','CTI',579,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','43',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,146.04119,943.58833,'TABULADO','CTI',643,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','44',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,85.62601,829.85879,'TABULADO','CTI',377,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','45',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,120.60322,1168.8462,'TABULADO','CTI',531,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','46',21,32,27,5,6,NaN,93.34825,542.8201,'TABULADO','CTI',411,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','47',25.55556,35,29.44444,5.55556,3.88889,NaN,77.44953,500.40999,'TABULADO','CTI',341,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','48',27,37,32,5,5,NaN,104.93161,610.17734,'TABULADO','CTI',462,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5F6T','EVAPCO','AT 19-5F6T','49',28,37,32,5,4,NaN,92.66688,538.85791,'TABULADO','CTI',408,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','1',10,19.44444,13.88889,5.55556,3.88889,NaN,49.28606,318.44272,'TABULADO','CTI',217,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','2',10,21.11111,15.55556,5.55556,5.55556,NaN,65.86617,425.56861,'TABULADO','CTI',290,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','3',10,22.22222,16.66667,5.55556,6.66667,NaN,76.99528,497.47503,'TABULADO','CTI',339,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','4',10,22.22222,13.88889,8.33333,3.88889,NaN,40.20107,389.6154,'TABULADO','CTI',177,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','5',10,25,16.66667,8.33333,6.66667,NaN,61.77792,598.73101,'TABULADO','CTI',272,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','6',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,54.05568,349.25976,'TABULADO','CTI',238,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','7',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,71.77141,463.72304,'TABULADO','CTI',316,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','8',12.77778,25,19.44444,5.55556,6.66667,NaN,83.12764,537.09694,'TABULADO','CTI',366,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','9',12.77778,25,16.66667,8.33333,3.88889,NaN,44.51644,431.43852,'TABULADO','CTI',196,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','10',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,67.00179,649.359,'TABULADO','CTI',295,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','11',15.55556,25,19.44444,5.55556,3.88889,NaN,59.7338,385.94671,'TABULADO','CTI',263,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','12',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,79.0394,510.68233,'TABULADO','CTI',348,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','13',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,90.62276,585.52371,'TABULADO','CTI',399,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','14',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,49.28606,477.66408,'TABULADO','CTI',217,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','15',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,73.13416,708.79186,'TABULADO','CTI',322,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','16',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,67.45604,435.84096,'TABULADO','CTI',297,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','17',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,87.89726,567.91397,'TABULADO','CTI',387,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','18',18.33333,30.55556,25,5.55556,6.66667,NaN,101.97899,658.89761,'TABULADO','CTI',449,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','19',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,55.64555,539.29815,'TABULADO','CTI',245,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','20',18.33333,33.33333,25,8.33333,6.66667,NaN,81.99202,794.63932,'TABULADO','CTI',361,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','21',21.11111,30.55556,25,5.55556,3.88889,NaN,75.63253,488.67016,'TABULADO','CTI',333,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','22',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,98.345,635.41796,'TABULADO','CTI',433,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','23',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,113.78948,735.20646,'TABULADO','CTI',501,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','24',21.11111,33.33333,25,8.33333,3.88889,NaN,62.45929,605.33466,'TABULADO','CTI',275,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','25',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,91.98551,891.49287,'TABULADO','CTI',405,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','26',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,85.17177,550.30424,'TABULADO','CTI',375,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','27',23.88889,35,29.44444,5.55556,5.55556,NaN,110.38261,713.19429,'TABULADO','CTI',486,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','28',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,126.73559,818.85271,'TABULADO','CTI',558,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','29',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,70.40866,682.37726,'TABULADO','CTI',310,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','30',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,102.88749,997.15128,'TABULADO','CTI',453,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','31',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,96.528,623.67814,'TABULADO','CTI',425,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','32',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,123.10159,795.37306,'TABULADO','CTI',542,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','33',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,139.68169,902.49895,'TABULADO','CTI',615,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','34',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,79.72077,772.62715,'TABULADO','CTI',351,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','35',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,114.9251,1113.81578,'TABULADO','CTI',506,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','36',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,107.88424,697.05203,'TABULADO','CTI',475,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','37',29.44444,40.55556,35,5.55556,5.55556,NaN,137.18332,886.35669,'TABULADO','CTI',604,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','38',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,153.99055,994.95006,'TABULADO','CTI',678,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','39',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,89.03289,862.87705,'TABULADO','CTI',392,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','40',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,126.50846,1226.07784,'TABULADO','CTI',557,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','41',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,121.51172,785.10071,'TABULADO','CTI',535,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','42',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,151.94643,981.74276,'TABULADO','CTI',669,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','43',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,167.61803,1082.99874,'TABULADO','CTI',738,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','44',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,101.52474,983.94398,'TABULADO','CTI',447,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','45',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,140.59019,1362.55329,'TABULADO','CTI',619,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','46',21,32,27,5,6,NaN,110.38261,641.87486,'TABULADO','CTI',486,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','47',25.55556,35,29.44444,5.55556,3.88889,NaN,92.43976,597.26353,'TABULADO','CTI',407,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','48',27,37,32,5,5,NaN,123.55584,718.47721,'TABULADO','CTI',544,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5G6T','EVAPCO','AT 19-5G6T','49',28,37,32,5,4,NaN,109.70123,637.91267,'TABULADO','CTI',483,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','1',10,19.44444,13.88889,5.55556,3.88889,NaN,54.96418,355.12967,'TABULADO','CTI',242,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','2',10,21.11111,15.55556,5.55556,5.55556,NaN,72.90703,471.06043,'TABULADO','CTI',321,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','3',10,22.22222,16.66667,5.55556,6.66667,NaN,84.94464,548.83676,'TABULADO','CTI',374,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','4',10,22.22222,13.88889,8.33333,3.88889,NaN,44.97069,435.84096,'TABULADO','CTI',198,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','5',10,25,16.66667,8.33333,6.66667,NaN,68.36454,662.5663,'TABULADO','CTI',301,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','6',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,59.96092,387.41418,'TABULADO','CTI',264,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','7',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,79.49365,513.61729,'TABULADO','CTI',350,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','8',12.77778,25,19.44444,5.55556,6.66667,NaN,91.53126,591.39362,'TABULADO','CTI',403,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','9',12.77778,25,16.66667,8.33333,3.88889,NaN,49.74031,482.06651,'TABULADO','CTI',219,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','10',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,74.26978,719.79794,'TABULADO','CTI',327,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','11',15.55556,25,19.44444,5.55556,3.88889,NaN,66.09329,427.03609,'TABULADO','CTI',291,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','12',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,86.98876,562.04406,'TABULADO','CTI',383,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','13',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,99.48062,642.75535,'TABULADO','CTI',438,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','14',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,54.96418,532.6945,'TABULADO','CTI',242,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','15',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,80.8564,783.63324,'TABULADO','CTI',356,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','16',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,74.4969,481.33277,'TABULADO','CTI',328,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','17',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,96.528,623.67814,'TABULADO','CTI',425,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','18',18.33333,30.55556,25,5.55556,6.66667,NaN,111.97248,723.46664,'TABULADO','CTI',493,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','19',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,61.77792,598.73101,'TABULADO','CTI',272,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','20',18.33333,33.33333,25,8.33333,6.66667,NaN,90.39563,876.08435,'TABULADO','CTI',398,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','21',21.11111,30.55556,25,5.55556,3.88889,NaN,83.35477,538.56441,'TABULADO','CTI',367,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','22',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,107.88424,697.05203,'TABULADO','CTI',475,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','23',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,124.23721,802.71045,'TABULADO','CTI',547,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','24',21.11111,33.33333,25,8.33333,3.88889,NaN,69.27304,671.37117,'TABULADO','CTI',305,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','25',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,101.07049,979.54154,'TABULADO','CTI',445,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','26',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,93.57538,604.60092,'TABULADO','CTI',412,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','27',23.88889,35,29.44444,5.55556,5.55556,NaN,120.83034,780.69828,'TABULADO','CTI',532,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','28',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,137.63757,889.29165,'TABULADO','CTI',606,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','29',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,77.90377,755.01741,'TABULADO','CTI',343,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','30',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,112.88098,1094.00483,'TABULADO','CTI',497,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','31',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,105.84011,683.84473,'TABULADO','CTI',466,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','32',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,134.00358,865.812,'TABULADO','CTI',590,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','33',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,151.03793,975.87285,'TABULADO','CTI',665,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','34',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,87.89726,851.87096,'TABULADO','CTI',387,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','35',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,125.59996,1217.27297,'TABULADO','CTI',553,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','36',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,118.10485,763.08854,'TABULADO','CTI',520,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','37',29.44444,40.55556,35,5.55556,5.55556,NaN,148.31243,958.26311,'TABULADO','CTI',653,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','38',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,165.80104,1071.25892,'TABULADO','CTI',730,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','39',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,97.66362,946.52329,'TABULADO','CTI',430,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','40',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,137.41045,1331.73626,'TABULADO','CTI',605,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','41',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,132.4137,855.53966,'TABULADO','CTI',583,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','42',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,163.75691,1058.05162,'TABULADO','CTI',721,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','43',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','44',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,111.29111,1078.59631,'TABULADO','CTI',490,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','45',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,152.17355,1474.81536,'TABULADO','CTI',670,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','46',21,32,27,5,6,NaN,120.83034,702.62845,'TABULADO','CTI',532,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','47',25.55556,35,29.44444,5.55556,3.88889,NaN,101.52474,655.96265,'TABULADO','CTI',447,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','48',27,37,32,5,5,NaN,134.45783,781.87226,'TABULADO','CTI',592,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5H6T','EVAPCO','AT 19-5H6T','49',28,37,32,5,4,NaN,119.92185,697.34553,'TABULADO','CTI',528,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','1',10,19.44444,13.88889,5.55556,3.88889,NaN,60.86942,393.2841,'TABULADO','CTI',268,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','2',10,21.11111,15.55556,5.55556,5.55556,NaN,80.40215,519.4872,'TABULADO','CTI',354,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','3',10,22.22222,16.66667,5.55556,6.66667,NaN,93.12113,601.66597,'TABULADO','CTI',410,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','4',10,22.22222,13.88889,8.33333,3.88889,NaN,50.19456,486.46895,'TABULADO','CTI',221,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','5',10,25,16.66667,8.33333,6.66667,NaN,75.63253,733.00525,'TABULADO','CTI',333,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','6',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,66.54754,429.97104,'TABULADO','CTI',293,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','7',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,87.44301,564.97902,'TABULADO','CTI',385,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','8',12.77778,25,19.44444,5.55556,6.66667,NaN,100.38912,648.62526,'TABULADO','CTI',442,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','9',12.77778,25,16.66667,8.33333,3.88889,NaN,55.41843,537.09694,'TABULADO','CTI',244,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','10',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,81.76489,792.4381,'TABULADO','CTI',360,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','11',15.55556,25,19.44444,5.55556,3.88889,NaN,73.13416,472.52791,'TABULADO','CTI',322,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','12',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,95.6195,617.80822,'TABULADO','CTI',421,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','13',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,109.01986,704.38942,'TABULADO','CTI',480,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','14',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,60.86942,589.92614,'TABULADO','CTI',268,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','15',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,89.03289,862.87705,'TABULADO','CTI',392,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','16',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,82.21914,531.22702,'TABULADO','CTI',362,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','17',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,106.06724,685.31221,'TABULADO','CTI',467,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','18',18.33333,30.55556,25,5.55556,6.66667,NaN,122.42022,790.97062,'TABULADO','CTI',539,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','19',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,68.36454,662.5663,'TABULADO','CTI',301,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','20',18.33333,33.33333,25,8.33333,6.66667,NaN,99.2535,961.93181,'TABULADO','CTI',437,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','21',21.11111,30.55556,25,5.55556,3.88889,NaN,91.75838,592.8611,'TABULADO','CTI',404,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','22',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,118.10485,763.08854,'TABULADO','CTI',520,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','23',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,135.36633,874.61687,'TABULADO','CTI',596,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','24',21.11111,33.33333,25,8.33333,3.88889,NaN,76.54103,741.81011,'TABULADO','CTI',337,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','25',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,110.83686,1074.19387,'TABULADO','CTI',488,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','26',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,102.66037,663.30004,'TABULADO','CTI',452,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','27',23.88889,35,29.44444,5.55556,5.55556,NaN,131.73233,851.13722,'TABULADO','CTI',580,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','28',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,148.99381,962.66555,'TABULADO','CTI',656,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','29',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,85.85314,832.06001,'TABULADO','CTI',378,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','30',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,123.32872,1195.26081,'TABULADO','CTI',543,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','31',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,115.8336,748.41376,'TABULADO','CTI',510,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','32',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,145.13269,937.71842,'TABULADO','CTI',639,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','33',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,162.84841,1052.1817,'TABULADO','CTI',717,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','34',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,96.528,935.5172,'TABULADO','CTI',425,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','35',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,136.50195,1322.93139,'TABULADO','CTI',601,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','36',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,128.77971,832.06001,'TABULADO','CTI',567,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','37',29.44444,40.55556,35,5.55556,5.55556,NaN,160.12292,1034.57197,'TABULADO','CTI',705,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','38',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','39',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,107.20286,1038.9744,'TABULADO','CTI',472,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','40',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,148.76668,1441.7971,'TABULADO','CTI',655,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','41',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,143.54281,927.44608,'TABULADO','CTI',632,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','42',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','43',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','44',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,121.73884,1179.85229,'TABULADO','CTI',536,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','45',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,163.98404,1589.27864,'TABULADO','CTI',722,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','46',21,32,27,5,6,NaN,131.73233,766.0235,'TABULADO','CTI',580,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','47',25.55556,35,29.44444,5.55556,3.88889,NaN,111.29111,719.0642,'TABULADO','CTI',490,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','48',27,37,32,5,5,NaN,145.81406,847.90877,'TABULADO','CTI',642,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5I6T','EVAPCO','AT 19-5I6T','49',28,37,32,5,4,NaN,130.82383,760.74058,'TABULADO','CTI',576,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','1',10,19.44444,13.88889,5.55556,3.88889,NaN,67.22891,434.37348,'TABULADO','CTI',296,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','2',10,21.11111,15.55556,5.55556,5.55556,NaN,88.12439,569.38145,'TABULADO','CTI',388,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','3',10,22.22222,16.66667,5.55556,6.66667,NaN,101.97899,658.89761,'TABULADO','CTI',449,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','4',10,22.22222,13.88889,8.33333,3.88889,NaN,55.64555,539.29815,'TABULADO','CTI',245,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','5',10,25,16.66667,8.33333,6.66667,NaN,83.12764,805.6454,'TABULADO','CTI',366,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','6',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,73.13416,472.52791,'TABULADO','CTI',322,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','7',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,95.6195,617.80822,'TABULADO','CTI',421,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','8',12.77778,25,19.44444,5.55556,6.66667,NaN,109.70123,708.79186,'TABULADO','CTI',483,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','9',12.77778,25,16.66667,8.33333,3.88889,NaN,61.09655,592.12736,'TABULADO','CTI',269,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','10',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,89.71426,869.4807,'TABULADO','CTI',395,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','11',15.55556,25,19.44444,5.55556,3.88889,NaN,80.40215,519.4872,'TABULADO','CTI',354,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','12',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,104.47737,675.03987,'TABULADO','CTI',460,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','13',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,118.78622,767.49098,'TABULADO','CTI',523,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','14',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,67.22891,651.56022,'TABULADO','CTI',296,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','15',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,97.4365,944.32207,'TABULADO','CTI',429,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','16',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,90.16851,582.58875,'TABULADO','CTI',397,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','17',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,115.60648,746.94629,'TABULADO','CTI',509,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','18',18.33333,30.55556,25,5.55556,6.66667,NaN,132.86795,858.47461,'TABULADO','CTI',585,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','19',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,75.4054,730.80403,'TABULADO','CTI',332,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','20',18.33333,33.33333,25,8.33333,6.66667,NaN,108.33849,1049.98049,'TABULADO','CTI',477,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','21',21.11111,30.55556,25,5.55556,3.88889,NaN,100.162,647.15778,'TABULADO','CTI',441,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','22',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,128.55258,830.59253,'TABULADO','CTI',566,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','23',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,146.04119,943.58833,'TABULADO','CTI',643,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','24',21.11111,33.33333,25,8.33333,3.88889,NaN,84.03614,814.45027,'TABULADO','CTI',370,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','25',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,120.60322,1168.8462,'TABULADO','CTI',531,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','26',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,112.19961,724.93412,'TABULADO','CTI',494,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','27',23.88889,35,29.44444,5.55556,5.55556,NaN,142.40719,920.10869,'TABULADO','CTI',627,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','28',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,160.12292,1034.57197,'TABULADO','CTI',705,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','29',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,94.02963,911.30382,'TABULADO','CTI',414,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','30',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,133.77645,1296.51678,'TABULADO','CTI',589,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','31',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,126.28134,815.91775,'TABULADO','CTI',556,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','32',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,156.2618,1009.62484,'TABULADO','CTI',688,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','33',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','34',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,105.61299,1023.56588,'TABULADO','CTI',465,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','35',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,147.40393,1428.5898,'TABULADO','CTI',649,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','36',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,139.45457,901.03147,'TABULADO','CTI',614,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','37',29.44444,40.55556,35,5.55556,5.55556,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','38',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','39',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,116.7421,1131.42551,'TABULADO','CTI',514,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','40',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,160.12292,1551.85795,'TABULADO','CTI',705,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','41',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,154.4448,997.88502,'TABULADO','CTI',680,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','42',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','43',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','44',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,132.18658,1281.10827,'TABULADO','CTI',582,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','45',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,NaN,NaN,'NC','CTI',NaN,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','46',21,32,27,5,6,NaN,142.18007,826.77709,'TABULADO','CTI',626,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','47',25.55556,35,29.44444,5.55556,3.88889,NaN,121.28459,783.63324,'TABULADO','CTI',534,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','48',27,37,32,5,5,NaN,156.94317,912.62455,'TABULADO','CTI',691,'USGPM','EV-02','PDF 4';
    'EVAPCO_AT_19-5J6T','EVAPCO','AT 19-5J6T','49',28,37,32,5,4,NaN,141.49869,822.8149,'TABULADO','CTI',623,'USGPM','EV-02','PDF 4';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','1',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,17.94285,115.93076,'TABULADO','CTI',79,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','2',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,24.52947,158.48762,'TABULADO','CTI',108,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','3',12.77778,25,19.44444,5.55556,6.66667,NaN,29.07196,187.83718,'TABULADO','CTI',128,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','4',12.77778,25,16.66667,8.33333,3.88889,NaN,13.62748,132.07302,'TABULADO','CTI',60,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','5',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,21.57685,209.11561,'TABULADO','CTI',95,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','6',15.55556,25,19.44444,5.55556,3.88889,NaN,19.98697,129.13806,'TABULADO','CTI',88,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','7',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,27.48209,177.56483,'TABULADO','CTI',121,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','8',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,32.70596,211.31683,'TABULADO','CTI',144,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','9',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,15.44448,149.68275,'TABULADO','CTI',68,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','10',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,24.30234,235.53021,'TABULADO','CTI',107,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','11',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,22.71247,146.7478,'TABULADO','CTI',100,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','12',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,30.88896,199.577,'TABULADO','CTI',136,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','13',18.33333,30.55556,25,5.55556,6.66667,NaN,36.7942,237.73143,'TABULADO','CTI',162,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','14',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,17.4886,169.49371,'TABULADO','CTI',77,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','15',18.33333,33.33333,25,8.33333,6.66667,NaN,27.48209,266.34725,'TABULADO','CTI',121,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','16',21.11111,30.55556,25,5.55556,3.88889,NaN,25.66509,165.82501,'TABULADO','CTI',113,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','17',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,34.9772,225.99161,'TABULADO','CTI',154,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','18',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,41.56382,268.54847,'TABULADO','CTI',183,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','19',21.11111,33.33333,25,8.33333,3.88889,NaN,19.75985,191.50587,'TABULADO','CTI',87,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','20',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,31.11608,301.56672,'TABULADO','CTI',137,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','21',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,29.07196,187.83718,'TABULADO','CTI',128,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','22',23.88889,35,29.44444,5.55556,5.55556,NaN,39.5197,255.34117,'TABULADO','CTI',174,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','23',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,46.78769,302.30046,'TABULADO','CTI',206,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','24',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,22.48535,217.92048,'TABULADO','CTI',99,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','25',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,35.20433,341.18863,'TABULADO','CTI',155,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','26',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,32.93308,212.78431,'TABULADO','CTI',145,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','27',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,44.74357,289.09316,'TABULADO','CTI',197,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','28',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,52.69293,340.45489,'TABULADO','CTI',232,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','29',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,25.43797,246.5363,'TABULADO','CTI',112,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','30',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,39.97395,387.41418,'TABULADO','CTI',176,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','31',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,37.47558,242.13386,'TABULADO','CTI',165,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','32',29.44444,40.55556,35,5.55556,5.55556,NaN,50.64881,327.24759,'TABULADO','CTI',223,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','33',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,59.50667,384.47923,'TABULADO','CTI',262,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','34',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,29.07196,281.75577,'TABULADO','CTI',128,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','35',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,45.42494,440.24339,'TABULADO','CTI',200,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','36',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,42.69944,275.88586,'TABULADO','CTI',188,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','37',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,57.23543,369.80445,'TABULADO','CTI',252,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','38',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,67.00179,432.906,'TABULADO','CTI',295,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','39',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,33.38733,323.57889,'TABULADO','CTI',147,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','40',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,51.78443,501.87747,'TABULADO','CTI',228,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','41',21,32,27,5,6,NaN,40.4282,235.08997,'TABULADO','CTI',178,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','42',25.55556,35,29.44444,5.55556,3.88889,NaN,31.34321,202.51196,'TABULADO','CTI',138,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','43',27,37,32,5,5,NaN,44.51644,258.86311,'TABULADO','CTI',196,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-E','BAC','FXT-0506A-E','44',28,37,32,5,4,NaN,38.6112,224.52413,'TABULADO','CTI',170,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','1',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,19.53272,126.20311,'TABULADO','CTI',86,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','2',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,26.57359,171.69492,'TABULADO','CTI',117,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','3',12.77778,25,19.44444,5.55556,6.66667,NaN,31.57033,203.97944,'TABULADO','CTI',139,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','4',12.77778,25,16.66667,8.33333,3.88889,NaN,14.99023,145.28032,'TABULADO','CTI',66,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','5',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,23.39384,226.72535,'TABULADO','CTI',103,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','6',15.55556,25,19.44444,5.55556,3.88889,NaN,21.80397,140.87788,'TABULADO','CTI',96,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','7',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,29.98046,193.70709,'TABULADO','CTI',132,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','8',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,35.43145,228.92656,'TABULADO','CTI',156,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','9',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,16.80723,162.89005,'TABULADO','CTI',74,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','10',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,26.34647,255.34117,'TABULADO','CTI',116,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','11',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,24.75659,159.9551,'TABULADO','CTI',109,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','12',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,33.61446,217.18674,'TABULADO','CTI',148,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','13',18.33333,30.55556,25,5.55556,6.66667,NaN,39.97395,258.27612,'TABULADO','CTI',176,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','14',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,18.85135,182.70101,'TABULADO','CTI',83,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','15',18.33333,33.33333,25,8.33333,6.66667,NaN,29.98046,290.56064,'TABULADO','CTI',132,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','16',21.11111,30.55556,25,5.55556,3.88889,NaN,27.93634,180.49979,'TABULADO','CTI',123,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','17',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,37.92983,245.06882,'TABULADO','CTI',167,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','18',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,44.97069,290.56064,'TABULADO','CTI',198,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','19',21.11111,33.33333,25,8.33333,3.88889,NaN,21.34972,206.91439,'TABULADO','CTI',94,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','20',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,33.84158,327.98133,'TABULADO','CTI',149,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','21',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,31.57033,203.97944,'TABULADO','CTI',139,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','22',23.88889,35,29.44444,5.55556,5.55556,NaN,42.92657,277.35334,'TABULADO','CTI',189,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','23',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,50.64881,327.24759,'TABULADO','CTI',223,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','24',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,24.30234,235.53021,'TABULADO','CTI',107,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','25',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,38.38408,372.00566,'TABULADO','CTI',169,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','26',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,35.8857,231.86152,'TABULADO','CTI',158,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','27',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,48.60469,314.04029,'TABULADO','CTI',214,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','28',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,57.23543,369.80445,'TABULADO','CTI',252,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','29',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,27.70921,268.54847,'TABULADO','CTI',122,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','30',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,43.60794,422.63365,'TABULADO','CTI',192,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','31',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,40.65532,262.67856,'TABULADO','CTI',179,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','32',29.44444,40.55556,35,5.55556,5.55556,NaN,54.96418,355.12967,'TABULADO','CTI',242,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','33',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,64.50342,416.76374,'TABULADO','CTI',284,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','34',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,31.57033,305.96916,'TABULADO','CTI',139,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','35',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,49.28606,477.66408,'TABULADO','CTI',217,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','36',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,46.33344,299.36551,'TABULADO','CTI',204,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','37',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,62.23217,402.08896,'TABULADO','CTI',274,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','38',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,72.45278,468.12547,'TABULADO','CTI',319,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','39',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,36.33995,352.19471,'TABULADO','CTI',160,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','40',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,56.0998,543.70059,'TABULADO','CTI',247,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','41',21,32,27,5,6,NaN,43.83507,254.90092,'TABULADO','CTI',193,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','42',25.55556,35,29.44444,5.55556,3.88889,NaN,34.06871,220.1217,'TABULADO','CTI',150,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','43',27,37,32,5,5,NaN,48.37756,281.31553,'TABULADO','CTI',213,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-F','BAC','FXT-0506A-F','44',28,37,32,5,4,NaN,41.79095,243.01435,'TABULADO','CTI',184,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','1',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,22.71247,146.7478,'TABULADO','CTI',100,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','2',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,30.88896,199.577,'TABULADO','CTI',136,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','3',12.77778,25,19.44444,5.55556,6.66667,NaN,36.7942,237.73143,'TABULADO','CTI',162,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','4',12.77778,25,16.66667,8.33333,3.88889,NaN,17.4886,169.49371,'TABULADO','CTI',77,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','5',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,27.25496,264.14603,'TABULADO','CTI',120,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','6',15.55556,25,19.44444,5.55556,3.88889,NaN,25.43797,164.35753,'TABULADO','CTI',112,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','7',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,34.75008,224.52413,'TABULADO','CTI',153,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','8',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,41.10957,265.61351,'TABULADO','CTI',181,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','9',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,19.53272,189.30466,'TABULADO','CTI',86,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','10',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,30.66184,297.16429,'TABULADO','CTI',135,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','11',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,28.61771,184.90222,'TABULADO','CTI',126,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','12',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,39.06545,252.40621,'TABULADO','CTI',172,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','13',18.33333,30.55556,25,5.55556,6.66667,NaN,46.33344,299.36551,'TABULADO','CTI',204,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','14',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,22.0311,213.51804,'TABULADO','CTI',97,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','15',18.33333,33.33333,25,8.33333,6.66667,NaN,34.75008,336.78619,'TABULADO','CTI',153,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','16',21.11111,30.55556,25,5.55556,3.88889,NaN,32.25171,208.38187,'TABULADO','CTI',142,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','17',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,44.06219,284.69073,'TABULADO','CTI',194,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','18',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,52.23868,337.51993,'TABULADO','CTI',230,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','19',21.11111,33.33333,25,8.33333,3.88889,NaN,24.98372,242.13386,'TABULADO','CTI',110,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','20',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,39.29257,380.81053,'TABULADO','CTI',173,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','21',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,36.56708,236.26395,'TABULADO','CTI',161,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','22',23.88889,35,29.44444,5.55556,5.55556,NaN,49.74031,321.37768,'TABULADO','CTI',219,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','23',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,58.8253,380.07679,'TABULADO','CTI',259,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','24',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,28.39059,275.15212,'TABULADO','CTI',125,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','25',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,44.51644,431.43852,'TABULADO','CTI',196,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','26',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,41.56382,268.54847,'TABULADO','CTI',183,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','27',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,56.0998,362.46706,'TABULADO','CTI',247,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','28',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,66.09329,427.03609,'TABULADO','CTI',291,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','29',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,32.25171,312.57281,'TABULADO','CTI',142,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','30',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,50.42168,488.67016,'TABULADO','CTI',222,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','31',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,47.24194,305.23542,'TABULADO','CTI',208,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','32',29.44444,40.55556,35,5.55556,5.55556,NaN,63.59492,410.89383,'TABULADO','CTI',280,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','33',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,74.4969,481.33277,'TABULADO','CTI',328,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','34',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,36.7942,356.59715,'TABULADO','CTI',162,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','35',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,57.23543,554.70667,'TABULADO','CTI',252,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','36',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,53.82856,347.79228,'TABULADO','CTI',237,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','37',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,71.77141,463.72304,'TABULADO','CTI',316,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','38',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,83.80902,541.49937,'TABULADO','CTI',369,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','39',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,42.01807,407.22514,'TABULADO','CTI',185,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','40',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,64.95767,629.54805,'TABULADO','CTI',286,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','41',21,32,27,5,6,NaN,50.87593,295.84356,'TABULADO','CTI',224,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','42',25.55556,35,29.44444,5.55556,3.88889,NaN,39.5197,255.34117,'TABULADO','CTI',174,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','43',27,37,32,5,5,NaN,55.87268,324.89962,'TABULADO','CTI',246,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-G','BAC','FXT-0506A-G','44',28,37,32,5,4,NaN,48.60469,282.63626,'TABULADO','CTI',214,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','1',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,26.80072,173.1624,'TABULADO','CTI',118,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','2',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,36.33995,234.79647,'TABULADO','CTI',160,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','3',12.77778,25,19.44444,5.55556,6.66667,NaN,43.15369,278.82081,'TABULADO','CTI',190,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','4',12.77778,25,16.66667,8.33333,3.88889,NaN,20.66835,200.31074,'TABULADO','CTI',91,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','5',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,32.02458,310.37159,'TABULADO','CTI',141,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','6',15.55556,25,19.44444,5.55556,3.88889,NaN,29.98046,193.70709,'TABULADO','CTI',132,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','7',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,40.65532,262.67856,'TABULADO','CTI',179,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','8',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,48.37756,312.57281,'TABULADO','CTI',213,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','9',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,23.16672,224.52413,'TABULADO','CTI',102,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','10',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,36.11283,349.9935,'TABULADO','CTI',159,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','11',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,33.61446,217.18674,'TABULADO','CTI',148,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','12',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,45.87919,296.43055,'TABULADO','CTI',202,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','13',18.33333,30.55556,25,5.55556,6.66667,NaN,54.2828,350.72723,'TABULADO','CTI',239,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','14',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,25.89222,250.93873,'TABULADO','CTI',114,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','15',18.33333,33.33333,25,8.33333,6.66667,NaN,40.65532,394.01783,'TABULADO','CTI',179,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','16',21.11111,30.55556,25,5.55556,3.88889,NaN,37.92983,245.06882,'TABULADO','CTI',167,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','17',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,51.55731,333.1175,'TABULADO','CTI',227,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','18',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,60.86942,393.2841,'TABULADO','CTI',268,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','19',21.11111,33.33333,25,8.33333,3.88889,NaN,29.29909,283.95699,'TABULADO','CTI',129,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','20',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,46.10632,446.84704,'TABULADO','CTI',203,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','21',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,42.92657,277.35334,'TABULADO','CTI',189,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','22',23.88889,35,29.44444,5.55556,5.55556,NaN,58.14393,375.67436,'TABULADO','CTI',256,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','23',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,68.59166,443.17835,'TABULADO','CTI',302,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','24',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,33.38733,323.57889,'TABULADO','CTI',147,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','25',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,52.01156,504.07868,'TABULADO','CTI',229,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','26',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,48.83181,315.50776,'TABULADO','CTI',215,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','27',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,65.63904,424.10113,'TABULADO','CTI',289,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','28',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,77.2224,498.94251,'TABULADO','CTI',340,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','29',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,37.92983,367.60323,'TABULADO','CTI',167,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','30',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,59.05242,572.31641,'TABULADO','CTI',260,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','31',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,55.1913,356.59715,'TABULADO','CTI',243,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','32',29.44444,40.55556,35,5.55556,5.55556,NaN,74.04265,478.39782,'TABULADO','CTI',326,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','33',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,86.76164,560.57658,'TABULADO','CTI',382,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','34',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,43.15369,418.23122,'TABULADO','CTI',190,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','35',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,66.77466,647.15778,'TABULADO','CTI',294,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','36',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,62.91354,406.4914,'TABULADO','CTI',277,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','37',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,83.80902,541.49937,'TABULADO','CTI',369,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','38',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,97.66362,631.01553,'TABULADO','CTI',430,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','39',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,49.28606,477.66408,'TABULADO','CTI',217,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','40',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,75.85965,735.20646,'TABULADO','CTI',334,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','41',21,32,27,5,6,NaN,59.50667,346.0313,'TABULADO','CTI',262,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','42',25.55556,35,29.44444,5.55556,3.88889,NaN,46.33344,299.36551,'TABULADO','CTI',204,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','43',27,37,32,5,5,NaN,65.41192,380.37029,'TABULADO','CTI',288,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0506A-H','BAC','FXT-0506A-H','44',28,37,32,5,4,NaN,56.78118,330.18254,'TABULADO','CTI',250,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','1',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,26.34647,170.22744,'TABULADO','CTI',116,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','2',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,34.9772,225.99161,'TABULADO','CTI',154,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','3',12.77778,25,19.44444,5.55556,6.66667,NaN,40.88245,264.14603,'TABULADO','CTI',180,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','4',12.77778,25,16.66667,8.33333,3.88889,NaN,20.66835,200.31074,'TABULADO','CTI',91,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','5',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,31.11608,301.56672,'TABULADO','CTI',137,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','6',15.55556,25,19.44444,5.55556,3.88889,NaN,29.29909,189.30466,'TABULADO','CTI',129,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','7',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,38.83832,250.93873,'TABULADO','CTI',171,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','8',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,45.19782,292.02812,'TABULADO','CTI',199,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','9',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,23.16672,224.52413,'TABULADO','CTI',102,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','10',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,34.75008,336.78619,'TABULADO','CTI',153,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','11',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,32.47883,209.84935,'TABULADO','CTI',143,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','12',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,43.15369,278.82081,'TABULADO','CTI',190,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','13',18.33333,30.55556,25,5.55556,6.66667,NaN,50.42168,325.78011,'TABULADO','CTI',222,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','14',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,25.66509,248.73752,'TABULADO','CTI',113,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','15',18.33333,33.33333,25,8.33333,6.66667,NaN,38.83832,376.4081,'TABULADO','CTI',171,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','16',21.11111,30.55556,25,5.55556,3.88889,NaN,36.33995,234.79647,'TABULADO','CTI',160,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','17',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,48.15044,311.10533,'TABULADO','CTI',212,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','18',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,56.0998,362.46706,'TABULADO','CTI',247,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','19',21.11111,33.33333,25,8.33333,3.88889,NaN,28.84484,279.55455,'TABULADO','CTI',127,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','20',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,43.38082,420.43244,'TABULADO','CTI',191,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','21',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,40.65532,262.67856,'TABULADO','CTI',179,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','22',23.88889,35,29.44444,5.55556,5.55556,NaN,53.60143,346.3248,'TABULADO','CTI',236,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','23',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,62.45929,403.55644,'TABULADO','CTI',275,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','24',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,32.25171,312.57281,'TABULADO','CTI',142,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','25',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,48.60469,471.06043,'TABULADO','CTI',214,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','26',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,45.65207,294.96307,'TABULADO','CTI',201,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','27',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,59.96092,387.41418,'TABULADO','CTI',264,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','28',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,69.50016,449.04826,'TABULADO','CTI',306,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','29',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,36.33995,352.19471,'TABULADO','CTI',160,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','30',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,54.2828,526.09085,'TABULADO','CTI',239,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','31',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,51.33018,331.65002,'TABULADO','CTI',226,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','32',29.44444,40.55556,35,5.55556,5.55556,NaN,67.00179,432.906,'TABULADO','CTI',295,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','33',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,77.44953,500.40999,'TABULADO','CTI',341,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','34',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,40.88245,396.21905,'TABULADO','CTI',180,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','35',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,60.86942,589.92614,'TABULADO','CTI',268,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','36',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,57.68968,372.7394,'TABULADO','CTI',254,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','37',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,74.95115,484.26773,'TABULADO','CTI',330,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','38',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,86.08026,556.17415,'TABULADO','CTI',379,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','39',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,46.10632,446.84704,'TABULADO','CTI',203,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','40',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,68.36454,662.5663,'TABULADO','CTI',301,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','41',21,32,27,5,6,NaN,54.73705,318.29597,'TABULADO','CTI',241,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','42',25.55556,35,29.44444,5.55556,3.88889,NaN,43.60794,281.75577,'TABULADO','CTI',192,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','43',27,37,32,5,5,NaN,59.7338,347.35204,'TABULADO','CTI',263,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-F','BAC','FXT-0706B-F','44',28,37,32,5,4,NaN,52.46581,305.08867,'TABULADO','CTI',231,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','1',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,30.43471,196.64205,'TABULADO','CTI',134,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','2',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,40.4282,261.21108,'TABULADO','CTI',178,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','3',12.77778,25,19.44444,5.55556,6.66667,NaN,47.24194,305.23542,'TABULADO','CTI',208,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','4',12.77778,25,16.66667,8.33333,3.88889,NaN,24.07522,233.329,'TABULADO','CTI',106,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','5',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,36.11283,349.9935,'TABULADO','CTI',159,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','6',15.55556,25,19.44444,5.55556,3.88889,NaN,33.84158,218.65422,'TABULADO','CTI',149,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','7',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,44.74357,289.09316,'TABULADO','CTI',197,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','8',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,52.46581,338.98741,'TABULADO','CTI',231,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','9',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,26.57359,257.54238,'TABULADO','CTI',117,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','10',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,40.20107,389.6154,'TABULADO','CTI',177,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','11',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,37.7027,243.60134,'TABULADO','CTI',166,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','12',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,49.96744,322.84515,'TABULADO','CTI',220,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','13',18.33333,30.55556,25,5.55556,6.66667,NaN,58.14393,375.67436,'TABULADO','CTI',256,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','14',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,29.75334,288.35942,'TABULADO','CTI',131,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','15',18.33333,33.33333,25,8.33333,6.66667,NaN,44.74357,433.63974,'TABULADO','CTI',197,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','16',21.11111,30.55556,25,5.55556,3.88889,NaN,42.01807,271.48342,'TABULADO','CTI',185,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','17',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,55.64555,359.5321,'TABULADO','CTI',245,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','18',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,64.73054,418.23122,'TABULADO','CTI',285,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','19',21.11111,33.33333,25,8.33333,3.88889,NaN,33.16021,321.37768,'TABULADO','CTI',146,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','20',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,50.19456,486.46895,'TABULADO','CTI',221,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','21',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,47.01481,303.76794,'TABULADO','CTI',207,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','22',23.88889,35,29.44444,5.55556,5.55556,NaN,62.00505,400.62149,'TABULADO','CTI',273,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','23',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,72.22566,466.65799,'TABULADO','CTI',318,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','24',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,37.24845,360.99958,'TABULADO','CTI',164,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','25',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,56.0998,543.70059,'TABULADO','CTI',247,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','26',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,52.69293,340.45489,'TABULADO','CTI',232,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','27',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,69.27304,447.58078,'TABULADO','CTI',305,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','28',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,80.40215,519.4872,'TABULADO','CTI',354,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','29',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,42.01807,407.22514,'TABULADO','CTI',185,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','30',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,62.91354,609.7371,'TABULADO','CTI',277,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','31',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,59.27955,383.01175,'TABULADO','CTI',261,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','32',29.44444,40.55556,35,5.55556,5.55556,NaN,77.44953,500.40999,'TABULADO','CTI',341,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','33',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,89.48713,578.18632,'TABULADO','CTI',394,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','34',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,47.24194,457.85313,'TABULADO','CTI',208,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','35',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,70.40866,682.37726,'TABULADO','CTI',310,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','36',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,66.54754,429.97104,'TABULADO','CTI',293,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','37',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,86.53451,559.10911,'TABULADO','CTI',381,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','38',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,99.48062,642.75535,'TABULADO','CTI',438,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','39',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,53.37431,517.28598,'TABULADO','CTI',235,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','40',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,79.0394,766.0235,'TABULADO','CTI',348,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','41',21,32,27,5,6,NaN,63.36779,368.48372,'TABULADO','CTI',279,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','42',25.55556,35,29.44444,5.55556,3.88889,NaN,50.42168,325.78011,'TABULADO','CTI',222,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','43',27,37,32,5,5,NaN,69.04591,401.50197,'TABULADO','CTI',304,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-G','BAC','FXT-0706B-G','44',28,37,32,5,4,NaN,60.6423,352.63496,'TABULADO','CTI',267,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','1',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,35.8857,231.86152,'TABULADO','CTI',158,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','2',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,47.46906,306.7029,'TABULADO','CTI',209,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','3',12.77778,25,19.44444,5.55556,6.66667,NaN,55.41843,358.06462,'TABULADO','CTI',244,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','4',12.77778,25,16.66667,8.33333,3.88889,NaN,28.16346,272.9509,'TABULADO','CTI',124,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','5',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,42.47232,411.62757,'TABULADO','CTI',187,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','6',15.55556,25,19.44444,5.55556,3.88889,NaN,39.74682,256.80864,'TABULADO','CTI',175,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','7',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,52.69293,340.45489,'TABULADO','CTI',232,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','8',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,61.5508,397.68653,'TABULADO','CTI',271,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','9',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,31.34321,303.76794,'TABULADO','CTI',138,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','10',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,47.24194,457.85313,'TABULADO','CTI',208,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','11',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,44.28932,286.1582,'TABULADO','CTI',195,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','12',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,58.59817,378.60932,'TABULADO','CTI',258,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','13',18.33333,30.55556,25,5.55556,6.66667,NaN,68.36454,441.71087,'TABULADO','CTI',301,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','14',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,34.9772,338.98741,'TABULADO','CTI',154,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','15',18.33333,33.33333,25,8.33333,6.66667,NaN,52.69293,510.68233,'TABULADO','CTI',232,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','16',21.11111,30.55556,25,5.55556,3.88889,NaN,49.51319,319.9102,'TABULADO','CTI',218,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','17',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,65.41192,422.63365,'TABULADO','CTI',288,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','18',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,76.08678,491.60512,'TABULADO','CTI',335,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','19',21.11111,33.33333,25,8.33333,3.88889,NaN,39.06545,378.60932,'TABULADO','CTI',172,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','20',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,58.8253,570.11519,'TABULADO','CTI',259,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','21',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,55.41843,358.06462,'TABULADO','CTI',244,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','22',23.88889,35,29.44444,5.55556,5.55556,NaN,72.90703,471.06043,'TABULADO','CTI',321,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','23',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,84.94464,548.83676,'TABULADO','CTI',374,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','24',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,43.83507,424.83487,'TABULADO','CTI',193,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','25',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,65.86617,638.35292,'TABULADO','CTI',290,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','26',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,62.00505,400.62149,'TABULADO','CTI',273,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','27',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,81.53777,526.82459,'TABULADO','CTI',359,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','28',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,94.48388,610.47083,'TABULADO','CTI',416,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','29',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,49.28606,477.66408,'TABULADO','CTI',217,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','30',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,73.81553,715.39551,'TABULADO','CTI',325,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','31',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,69.72729,450.51574,'TABULADO','CTI',307,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','32',29.44444,40.55556,35,5.55556,5.55556,NaN,91.07701,588.45867,'TABULADO','CTI',401,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','33',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,105.15874,679.4423,'TABULADO','CTI',463,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','34',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,55.41843,537.09694,'TABULADO','CTI',244,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','35',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,82.90052,803.44419,'TABULADO','CTI',365,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','36',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,78.35802,506.2799,'TABULADO','CTI',345,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','37',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,101.75187,657.43013,'TABULADO','CTI',448,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','38',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,116.96922,755.75115,'TABULADO','CTI',515,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','39',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,62.68642,607.53588,'TABULADO','CTI',276,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','40',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,92.89401,900.29773,'TABULADO','CTI',409,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','41',21,32,27,5,6,NaN,74.4969,433.1995,'TABULADO','CTI',328,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','42',25.55556,35,29.44444,5.55556,3.88889,NaN,59.27955,383.01175,'TABULADO','CTI',261,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','43',27,37,32,5,5,NaN,81.31065,472.8214,'TABULADO','CTI',358,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-H','BAC','FXT-0706B-H','44',28,37,32,5,4,NaN,71.31716,414.70927,'TABULADO','CTI',314,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-J','BAC','FXT-0706B-J','41',21,32,27,5,6,NaN,81.31065,472.8214,'TABULADO','CTI',358,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-J','BAC','FXT-0706B-J','42',25.55556,35,29.44444,5.55556,3.88889,NaN,64.73054,418.23122,'TABULADO','CTI',285,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-J','BAC','FXT-0706B-J','43',27,37,32,5,5,NaN,88.80576,516.4055,'TABULADO','CTI',391,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0706B-J','BAC','FXT-0706B-J','44',28,37,32,5,4,NaN,77.90377,453.01045,'TABULADO','CTI',343,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','1',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,39.06545,252.40621,'TABULADO','CTI',172,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','2',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,52.46581,338.98741,'TABULADO','CTI',231,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','3',12.77778,25,19.44444,5.55556,6.66667,NaN,61.77792,399.15401,'TABULADO','CTI',272,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','4',12.77778,25,16.66667,8.33333,3.88889,NaN,30.66184,297.16429,'TABULADO','CTI',135,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','5',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,46.56056,451.24948,'TABULADO','CTI',205,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','6',15.55556,25,19.44444,5.55556,3.88889,NaN,43.60794,281.75577,'TABULADO','CTI',192,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','7',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,58.59817,378.60932,'TABULADO','CTI',258,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','8',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,68.81879,444.64582,'TABULADO','CTI',303,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','9',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,34.06871,330.18254,'TABULADO','CTI',150,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','10',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,52.23868,506.2799,'TABULADO','CTI',230,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','11',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,48.83181,315.50776,'TABULADO','CTI',215,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','12',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,65.41192,422.63365,'TABULADO','CTI',288,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','13',18.33333,30.55556,25,5.55556,6.66667,NaN,76.76815,496.00755,'TABULADO','CTI',338,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','14',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,38.15695,369.80445,'TABULADO','CTI',168,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','15',18.33333,33.33333,25,8.33333,6.66667,NaN,58.37105,565.71276,'TABULADO','CTI',257,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','16',21.11111,30.55556,25,5.55556,3.88889,NaN,54.73705,353.66219,'TABULADO','CTI',241,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','17',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,73.13416,472.52791,'TABULADO','CTI',322,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','18',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,85.85314,554.70667,'TABULADO','CTI',378,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','19',21.11111,33.33333,25,8.33333,3.88889,NaN,42.92657,416.03,'TABULADO','CTI',189,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','20',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,65.63904,636.1517,'TABULADO','CTI',289,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','21',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,61.5508,397.68653,'TABULADO','CTI',271,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','22',23.88889,35,29.44444,5.55556,5.55556,NaN,81.99202,529.75955,'TABULADO','CTI',361,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','23',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,95.84663,619.2757,'TABULADO','CTI',422,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','24',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,48.37756,468.85921,'TABULADO','CTI',213,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','25',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,73.81553,715.39551,'TABULADO','CTI',325,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','26',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,69.27304,447.58078,'TABULADO','CTI',305,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','27',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,91.98551,594.32858,'TABULADO','CTI',405,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','28',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,107.42999,694.11708,'TABULADO','CTI',473,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','29',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,54.50993,528.29207,'TABULADO','CTI',240,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','30',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,83.12764,805.6454,'TABULADO','CTI',366,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','31',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,78.1309,504.81242,'TABULADO','CTI',344,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','32',29.44444,40.55556,35,5.55556,5.55556,NaN,103.34174,667.70248,'TABULADO','CTI',455,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','33',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,119.92185,774.82837,'TABULADO','CTI',528,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','34',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,61.77792,598.73101,'TABULADO','CTI',272,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','35',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,93.57538,906.90138,'TABULADO','CTI',412,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','36',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,88.35151,570.84893,'TABULADO','CTI',389,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','37',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,116.06073,749.88124,'TABULADO','CTI',511,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','38',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,134.00358,865.812,'TABULADO','CTI',590,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','39',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,69.95441,677.97482,'TABULADO','CTI',308,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','40',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,105.38586,1021.36467,'TABULADO','CTI',464,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','41',21,32,27,5,6,NaN,83.80902,487.34943,'TABULADO','CTI',369,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','42',25.55556,35,29.44444,5.55556,3.88889,NaN,66.09329,427.03609,'TABULADO','CTI',291,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','43',27,37,32,5,5,NaN,91.75838,533.57499,'TABULADO','CTI',404,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-G','BAC','FXT-0709B-G','44',28,37,32,5,4,NaN,80.17502,466.21775,'TABULADO','CTI',353,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','1',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,46.78769,302.30046,'TABULADO','CTI',206,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','2',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,62.45929,403.55644,'TABULADO','CTI',275,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','3',12.77778,25,19.44444,5.55556,6.66667,NaN,73.13416,472.52791,'TABULADO','CTI',322,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','4',12.77778,25,16.66667,8.33333,3.88889,NaN,36.56708,354.39593,'TABULADO','CTI',161,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','5',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,55.64555,539.29815,'TABULADO','CTI',245,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','6',15.55556,25,19.44444,5.55556,3.88889,NaN,52.01156,336.05245,'TABULADO','CTI',229,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','7',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,69.50016,449.04826,'TABULADO','CTI',306,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','8',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,81.53777,526.82459,'TABULADO','CTI',359,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','9',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,40.65532,394.01783,'TABULADO','CTI',179,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','10',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,62.00505,600.93223,'TABULADO','CTI',273,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','11',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,58.14393,375.67436,'TABULADO','CTI',256,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','12',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,77.44953,500.40999,'TABULADO','CTI',341,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','13',18.33333,30.55556,25,5.55556,6.66667,NaN,90.84988,586.99119,'TABULADO','CTI',400,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','14',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,45.65207,442.44461,'TABULADO','CTI',201,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','15',18.33333,33.33333,25,8.33333,6.66667,NaN,69.50016,673.57239,'TABULADO','CTI',306,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','16',21.11111,30.55556,25,5.55556,3.88889,NaN,65.18479,421.16618,'TABULADO','CTI',287,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','17',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,86.76164,560.57658,'TABULADO','CTI',382,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','18',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,101.29762,654.49517,'TABULADO','CTI',446,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','19',21.11111,33.33333,25,8.33333,3.88889,NaN,51.10306,495.27381,'TABULADO','CTI',225,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','20',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,77.90377,755.01741,'TABULADO','CTI',343,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','21',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,73.13416,472.52791,'TABULADO','CTI',322,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','22',23.88889,35,29.44444,5.55556,5.55556,NaN,96.98225,626.61309,'TABULADO','CTI',427,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','23',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,113.1081,730.80403,'TABULADO','CTI',498,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','24',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,57.46255,556.90789,'TABULADO','CTI',253,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','25',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,87.44301,847.46853,'TABULADO','CTI',385,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','26',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,82.21914,531.22702,'TABULADO','CTI',362,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','27',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,108.79273,702.92195,'TABULADO','CTI',479,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','28',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,126.50846,817.38523,'TABULADO','CTI',557,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','29',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,64.73054,627.34683,'TABULADO','CTI',285,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','30',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,98.11787,950.92572,'TABULADO','CTI',432,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','31',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,92.43976,597.26353,'TABULADO','CTI',407,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','32',29.44444,40.55556,35,5.55556,5.55556,NaN,121.73884,786.56819,'TABULADO','CTI',536,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','33',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,141.04444,911.30382,'TABULADO','CTI',621,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','34',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,73.36128,710.99308,'TABULADO','CTI',323,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','35',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,110.38261,1069.79144,'TABULADO','CTI',486,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','36',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,104.25024,673.57239,'TABULADO','CTI',459,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','37',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,136.50195,881.95426,'TABULADO','CTI',601,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','38',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,157.62455,1018.42971,'TABULADO','CTI',694,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','39',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,82.90052,803.44419,'TABULADO','CTI',365,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','40',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,124.23721,1204.06567,'TABULADO','CTI',547,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','41',21,32,27,5,6,NaN,99.02637,575.83835,'TABULADO','CTI',436,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','42',25.55556,35,29.44444,5.55556,3.88889,NaN,78.35802,506.2799,'TABULADO','CTI',345,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','43',27,37,32,5,5,NaN,108.33849,629.98829,'TABULADO','CTI',477,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-H','BAC','FXT-0709B-H','44',28,37,32,5,4,NaN,94.711,550.74448,'TABULADO','CTI',417,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','1',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,53.14718,343.38984,'TABULADO','CTI',234,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','2',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,70.86291,457.85313,'TABULADO','CTI',312,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','3',12.77778,25,19.44444,5.55556,6.66667,NaN,82.90052,535.62946,'TABULADO','CTI',365,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','4',12.77778,25,16.66667,8.33333,3.88889,NaN,41.79095,405.02392,'TABULADO','CTI',184,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','5',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,63.14067,611.93831,'TABULADO','CTI',278,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','6',15.55556,25,19.44444,5.55556,3.88889,NaN,59.05242,381.54427,'TABULADO','CTI',260,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','7',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,78.58515,507.74738,'TABULADO','CTI',346,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','8',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,91.98551,594.32858,'TABULADO','CTI',405,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','9',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,46.33344,449.04826,'TABULADO','CTI',204,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','10',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,70.40866,682.37726,'TABULADO','CTI',310,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','11',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,65.86617,425.56861,'TABULADO','CTI',290,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','12',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,87.67014,566.4465,'TABULADO','CTI',386,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','13',18.33333,30.55556,25,5.55556,6.66667,NaN,102.43324,661.83256,'TABULADO','CTI',451,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','14',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,51.78443,501.87747,'TABULADO','CTI',228,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','15',18.33333,33.33333,25,8.33333,6.66667,NaN,78.58515,761.62107,'TABULADO','CTI',346,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','16',21.11111,30.55556,25,5.55556,3.88889,NaN,73.81553,476.93034,'TABULADO','CTI',325,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','17',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,97.89075,632.483,'TABULADO','CTI',431,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','18',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,114.24373,738.14142,'TABULADO','CTI',503,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','19',21.11111,33.33333,25,8.33333,3.88889,NaN,58.14393,563.51154,'TABULADO','CTI',256,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','20',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,87.89726,851.87096,'TABULADO','CTI',387,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','21',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,82.67339,534.16198,'TABULADO','CTI',364,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','22',23.88889,35,29.44444,5.55556,5.55556,NaN,109.47411,707.32438,'TABULADO','CTI',482,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','23',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,127.41696,823.25514,'TABULADO','CTI',561,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','24',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,65.18479,631.74927,'TABULADO','CTI',287,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','25',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,98.57212,955.32816,'TABULADO','CTI',434,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','26',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,92.89401,600.19849,'TABULADO','CTI',409,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','27',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,122.42022,790.97062,'TABULADO','CTI',539,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','28',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,142.18007,918.64121,'TABULADO','CTI',626,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','29',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,73.36128,710.99308,'TABULADO','CTI',323,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','30',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,110.60973,1071.99266,'TABULADO','CTI',487,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','31',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,104.25024,673.57239,'TABULADO','CTI',459,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','32',29.44444,40.55556,35,5.55556,5.55556,NaN,136.9562,884.88921,'TABULADO','CTI',603,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','33',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,158.53305,1024.29962,'TABULADO','CTI',698,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','34',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,82.90052,803.44419,'TABULADO','CTI',365,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','35',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,124.23721,1204.06567,'TABULADO','CTI',547,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','36',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,117.42347,758.68611,'TABULADO','CTI',517,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','37',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,153.30918,990.54763,'TABULADO','CTI',675,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','38',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,176.70302,1141.69786,'TABULADO','CTI',778,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','39',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,93.8025,909.1026,'TABULADO','CTI',413,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','40',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,139.68169,1353.74843,'TABULADO','CTI',615,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','41',21,32,27,5,6,NaN,111.51823,648.47851,'TABULADO','CTI',491,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','42',25.55556,35,29.44444,5.55556,3.88889,NaN,88.57864,572.31641,'TABULADO','CTI',390,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','43',27,37,32,5,5,NaN,121.96597,709.2321,'TABULADO','CTI',537,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-J','BAC','FXT-0709B-J','44',28,37,32,5,4,NaN,106.97574,622.06391,'TABULADO','CTI',471,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','1',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,55.87268,360.99958,'TABULADO','CTI',246,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','2',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,74.26978,479.8653,'TABULADO','CTI',327,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','3',12.77778,25,19.44444,5.55556,6.66667,NaN,86.76164,560.57658,'TABULADO','CTI',382,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','4',12.77778,25,16.66667,8.33333,3.88889,NaN,44.06219,427.03609,'TABULADO','CTI',194,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','5',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,66.32041,642.75535,'TABULADO','CTI',292,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','6',15.55556,25,19.44444,5.55556,3.88889,NaN,62.00505,400.62149,'TABULADO','CTI',273,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','7',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,82.44627,532.6945,'TABULADO','CTI',363,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','8',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,96.30088,622.21066,'TABULADO','CTI',424,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','9',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,48.83181,473.26164,'TABULADO','CTI',215,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','10',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,73.81553,715.39551,'TABULADO','CTI',325,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','11',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,69.27304,447.58078,'TABULADO','CTI',305,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','12',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,91.75838,592.8611,'TABULADO','CTI',404,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','13',18.33333,30.55556,25,5.55556,6.66667,NaN,106.97574,691.18212,'TABULADO','CTI',471,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','14',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,54.50993,528.29207,'TABULADO','CTI',240,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','15',18.33333,33.33333,25,8.33333,6.66667,NaN,82.21914,796.84054,'TABULADO','CTI',362,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','16',21.11111,30.55556,25,5.55556,3.88889,NaN,77.2224,498.94251,'TABULADO','CTI',340,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','17',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,102.20612,660.36509,'TABULADO','CTI',450,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','18',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,119.24047,770.42593,'TABULADO','CTI',525,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','19',21.11111,33.33333,25,8.33333,3.88889,NaN,61.09655,592.12736,'TABULADO','CTI',269,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','20',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,91.98551,891.49287,'TABULADO','CTI',405,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','21',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,86.53451,559.10911,'TABULADO','CTI',381,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','22',23.88889,35,29.44444,5.55556,5.55556,NaN,114.24373,738.14142,'TABULADO','CTI',503,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','23',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,132.86795,858.47461,'TABULADO','CTI',585,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','24',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,68.36454,662.5663,'TABULADO','CTI',301,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','25',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,103.11462,999.3525,'TABULADO','CTI',454,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','26',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,96.98225,626.61309,'TABULADO','CTI',427,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','27',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,127.64409,824.72262,'TABULADO','CTI',562,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','28',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,148.08531,956.79564,'TABULADO','CTI',652,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','29',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,76.99528,746.21255,'TABULADO','CTI',339,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','30',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,115.60648,1120.41943,'TABULADO','CTI',509,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','31',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,109.01986,704.38942,'TABULADO','CTI',480,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','32',29.44444,40.55556,35,5.55556,5.55556,NaN,142.63432,921.57616,'TABULADO','CTI',628,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','33',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,164.89254,1065.389,'TABULADO','CTI',726,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','34',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,86.76164,840.86488,'TABULADO','CTI',382,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','35',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,129.68821,1256.89488,'TABULADO','CTI',571,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','36',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,122.64734,792.4381,'TABULADO','CTI',540,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','37',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,159.44154,1030.16953,'TABULADO','CTI',702,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','38',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,183.51676,1185.7222,'TABULADO','CTI',808,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','39',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,97.89075,948.72451,'TABULADO','CTI',431,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','40',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,145.58694,1410.98007,'TABULADO','CTI',641,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','41',21,32,27,5,6,NaN,116.51497,677.53458,'TABULADO','CTI',513,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','42',25.55556,35,29.44444,5.55556,3.88889,NaN,92.66688,598.73101,'TABULADO','CTI',408,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','43',27,37,32,5,5,NaN,127.18984,739.6089,'TABULADO','CTI',560,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0709B-K','BAC','FXT-0709B-K','44',28,37,32,5,4,NaN,111.74536,649.79924,'TABULADO','CTI',492,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','1',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,57.68968,372.7394,'TABULADO','CTI',254,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','2',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,76.54103,494.54008,'TABULADO','CTI',337,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','3',12.77778,25,19.44444,5.55556,6.66667,NaN,89.26001,576.71884,'TABULADO','CTI',393,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','4',12.77778,25,16.66667,8.33333,3.88889,NaN,45.42494,440.24339,'TABULADO','CTI',200,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','5',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,68.36454,662.5663,'TABULADO','CTI',301,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','6',15.55556,25,19.44444,5.55556,3.88889,NaN,64.04917,413.82879,'TABULADO','CTI',282,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','7',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,84.71752,547.36928,'TABULADO','CTI',373,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','8',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,99.02637,639.82039,'TABULADO','CTI',436,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','9',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,50.42168,488.67016,'TABULADO','CTI',222,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','10',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,75.85965,735.20646,'TABULADO','CTI',334,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','11',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,71.31716,460.78808,'TABULADO','CTI',314,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','12',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,94.48388,610.47083,'TABULADO','CTI',416,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','13',18.33333,30.55556,25,5.55556,6.66667,NaN,110.15548,711.72681,'TABULADO','CTI',485,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','14',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,56.32693,545.9018,'TABULADO','CTI',248,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','15',18.33333,33.33333,25,8.33333,6.66667,NaN,84.71752,821.05392,'TABULADO','CTI',373,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','16',21.11111,30.55556,25,5.55556,3.88889,NaN,79.49365,513.61729,'TABULADO','CTI',350,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','17',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,105.15874,679.4423,'TABULADO','CTI',463,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','18',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,122.64734,792.4381,'TABULADO','CTI',540,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','19',21.11111,33.33333,25,8.33333,3.88889,NaN,62.91354,609.7371,'TABULADO','CTI',277,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','20',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,94.711,917.90747,'TABULADO','CTI',417,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','21',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,89.03289,575.25136,'TABULADO','CTI',392,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','22',23.88889,35,29.44444,5.55556,5.55556,NaN,117.42347,758.68611,'TABULADO','CTI',517,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','23',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,136.50195,881.95426,'TABULADO','CTI',601,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','24',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,70.63578,684.57847,'TABULADO','CTI',311,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','25',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,106.06724,1027.96832,'TABULADO','CTI',467,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','26',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,99.93487,645.69031,'TABULADO','CTI',440,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','27',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,131.27808,848.20227,'TABULADO','CTI',578,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','28',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,151.94643,981.74276,'TABULADO','CTI',669,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','29',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,79.26652,768.22472,'TABULADO','CTI',349,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','30',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,118.78622,1151.23647,'TABULADO','CTI',523,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','31',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,112.19961,724.93412,'TABULADO','CTI',494,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','32',29.44444,40.55556,35,5.55556,5.55556,NaN,146.49544,946.52329,'TABULADO','CTI',645,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','33',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,169.20791,1093.27109,'TABULADO','CTI',745,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','34',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,89.26001,865.07826,'TABULADO','CTI',393,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','35',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,133.3222,1292.11435,'TABULADO','CTI',587,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','36',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,126.05421,814.45027,'TABULADO','CTI',555,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','37',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,163.75691,1058.05162,'TABULADO','CTI',721,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','38',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,188.28638,1216.53924,'TABULADO','CTI',829,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','39',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,100.84337,977.34033,'TABULADO','CTI',444,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','40',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,149.44806,1448.40075,'TABULADO','CTI',658,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','41',21,32,27,5,6,NaN,119.69472,696.0248,'TABULADO','CTI',527,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','42',25.55556,35,29.44444,5.55556,3.88889,NaN,95.39238,616.34075,'TABULADO','CTI',420,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','43',27,37,32,5,5,NaN,130.59671,759.41985,'TABULADO','CTI',575,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-H','BAC','FXT-0712B-H','44',28,37,32,5,4,NaN,114.9251,668.28947,'TABULADO','CTI',506,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','1',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,65.86617,425.56861,'TABULADO','CTI',290,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','2',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,87.44301,564.97902,'TABULADO','CTI',385,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','3',12.77778,25,19.44444,5.55556,6.66667,NaN,101.97899,658.89761,'TABULADO','CTI',449,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','4',12.77778,25,16.66667,8.33333,3.88889,NaN,52.01156,504.07868,'TABULADO','CTI',229,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','5',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,77.90377,755.01741,'TABULADO','CTI',343,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','6',15.55556,25,19.44444,5.55556,3.88889,NaN,73.13416,472.52791,'TABULADO','CTI',322,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','7',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,96.98225,626.61309,'TABULADO','CTI',427,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','8',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,113.1081,730.80403,'TABULADO','CTI',498,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','9',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,57.68968,559.10911,'TABULADO','CTI',254,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','10',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,86.76164,840.86488,'TABULADO','CTI',382,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','11',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,81.53777,526.82459,'TABULADO','CTI',359,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','12',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,107.88424,697.05203,'TABULADO','CTI',475,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','13',18.33333,30.55556,25,5.55556,6.66667,NaN,125.82709,812.98279,'TABULADO','CTI',554,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','14',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,64.27629,622.9444,'TABULADO','CTI',283,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','15',18.33333,33.33333,25,8.33333,6.66667,NaN,96.75513,937.71842,'TABULADO','CTI',426,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','16',21.11111,30.55556,25,5.55556,3.88889,NaN,91.07701,588.45867,'TABULADO','CTI',401,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','17',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,120.37609,777.76332,'TABULADO','CTI',530,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','18',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,140.13594,905.43391,'TABULADO','CTI',617,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','19',21.11111,33.33333,25,8.33333,3.88889,NaN,71.99853,697.78577,'TABULADO','CTI',317,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','20',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,108.33849,1049.98049,'TABULADO','CTI',477,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','21',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,101.75187,657.43013,'TABULADO','CTI',448,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','22',23.88889,35,29.44444,5.55556,5.55556,NaN,134.2307,867.27948,'TABULADO','CTI',591,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','23',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,156.03467,1008.15736,'TABULADO','CTI',687,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','24',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,80.62927,781.43202,'TABULADO','CTI',355,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','25',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,121.28459,1175.44985,'TABULADO','CTI',534,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','26',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,114.24373,738.14142,'TABULADO','CTI',503,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','27',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,149.90231,968.53546,'TABULADO','CTI',660,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','28',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,173.7504,1122.62065,'TABULADO','CTI',765,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','29',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,90.62276,878.28556,'TABULADO','CTI',399,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','30',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,135.82057,1316.32774,'TABULADO','CTI',598,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','31',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,128.09833,827.65757,'TABULADO','CTI',564,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','32',29.44444,40.55556,35,5.55556,5.55556,NaN,167.61803,1082.99874,'TABULADO','CTI',738,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','33',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,193.51025,1250.29123,'TABULADO','CTI',852,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','34',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,102.20612,990.54763,'TABULADO','CTI',450,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','35',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,152.40068,1477.01658,'TABULADO','CTI',671,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','36',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,143.99706,930.38103,'TABULADO','CTI',634,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','37',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,187.15076,1209.20185,'TABULADO','CTI',824,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','38',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,215.31422,1391.16911,'TABULADO','CTI',948,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','39',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,115.37935,1118.21821,'TABULADO','CTI',508,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','40',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,170.79778,1655.31515,'TABULADO','CTI',752,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','41',21,32,27,5,6,NaN,136.9562,796.40029,'TABULADO','CTI',603,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','42',25.55556,35,29.44444,5.55556,3.88889,NaN,109.01986,704.38942,'TABULADO','CTI',480,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','43',27,37,32,5,5,NaN,149.44806,869.04045,'TABULADO','CTI',658,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-J','BAC','FXT-0712B-J','44',28,37,32,5,4,NaN,131.27808,763.38204,'TABULADO','CTI',578,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','1',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,71.99853,465.19052,'TABULADO','CTI',317,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','2',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,95.6195,617.80822,'TABULADO','CTI',421,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','3',12.77778,25,19.44444,5.55556,6.66667,NaN,111.74536,721.99916,'TABULADO','CTI',492,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','4',12.77778,25,16.66667,8.33333,3.88889,NaN,56.78118,550.30424,'TABULADO','CTI',250,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','5',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,85.39889,827.65757,'TABULADO','CTI',376,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','6',15.55556,25,19.44444,5.55556,3.88889,NaN,79.9479,516.55224,'TABULADO','CTI',352,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','7',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,106.06724,685.31221,'TABULADO','CTI',467,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','8',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,123.78297,799.77549,'TABULADO','CTI',545,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','9',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,63.14067,611.93831,'TABULADO','CTI',278,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','10',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,94.93813,920.10869,'TABULADO','CTI',418,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','11',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,89.03289,575.25136,'TABULADO','CTI',392,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','12',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,117.87772,761.62107,'TABULADO','CTI',519,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','13',18.33333,30.55556,25,5.55556,6.66667,NaN,137.63757,889.29165,'TABULADO','CTI',606,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','14',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,70.40866,682.37726,'TABULADO','CTI',310,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','15',18.33333,33.33333,25,8.33333,6.66667,NaN,105.84011,1025.7671,'TABULADO','CTI',466,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','16',21.11111,30.55556,25,5.55556,3.88889,NaN,99.48062,642.75535,'TABULADO','CTI',438,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','17',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,131.50521,849.66974,'TABULADO','CTI',579,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','18',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,153.30918,990.54763,'TABULADO','CTI',675,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','19',21.11111,33.33333,25,8.33333,3.88889,NaN,78.58515,761.62107,'TABULADO','CTI',346,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','20',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,118.33197,1146.83403,'TABULADO','CTI',521,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','21',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,111.29111,719.0642,'TABULADO','CTI',490,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','22',23.88889,35,29.44444,5.55556,5.55556,NaN,146.94969,949.45825,'TABULADO','CTI',647,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','23',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,170.57065,1102.07595,'TABULADO','CTI',751,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','24',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,88.12439,854.07218,'TABULADO','CTI',388,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','25',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,132.64083,1285.5107,'TABULADO','CTI',584,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','26',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,124.91859,807.11288,'TABULADO','CTI',550,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','27',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,163.98404,1059.51909,'TABULADO','CTI',722,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','28',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,190.10338,1228.27906,'TABULADO','CTI',837,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','29',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,99.02637,959.73059,'TABULADO','CTI',436,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','30',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,148.53956,1439.59589,'TABULADO','CTI',654,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','31',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,140.13594,905.43391,'TABULADO','CTI',617,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','32',29.44444,40.55556,35,5.55556,5.55556,NaN,183.28964,1184.25472,'TABULADO','CTI',807,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','33',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,211.4531,1366.22199,'TABULADO','CTI',931,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','34',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,111.74536,1082.99874,'TABULADO','CTI',492,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','35',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,166.48241,1613.49203,'TABULADO','CTI',733,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','36',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,157.62455,1018.42971,'TABULADO','CTI',694,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','37',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,204.86649,1323.66513,'TABULADO','CTI',902,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','38',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,235.52832,1521.77465,'TABULADO','CTI',1037,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','39',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,126.05421,1221.67541,'TABULADO','CTI',555,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','40',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,186.92363,1811.60155,'TABULADO','CTI',823,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','41',21,32,27,5,6,NaN,149.67518,870.36118,'TABULADO','CTI',659,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','42',25.55556,35,29.44444,5.55556,3.88889,NaN,119.24047,770.42593,'TABULADO','CTI',525,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','43',27,37,32,5,5,NaN,163.30266,949.60499,'TABULADO','CTI',719,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-K','BAC','FXT-0712B-K','44',28,37,32,5,4,NaN,143.54281,834.70147,'TABULADO','CTI',632,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','1',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,79.0394,510.68233,'TABULADO','CTI',348,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','2',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,104.93161,677.97482,'TABULADO','CTI',462,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','3',12.77778,25,19.44444,5.55556,6.66667,NaN,122.42022,790.97062,'TABULADO','CTI',539,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','4',12.77778,25,16.66667,8.33333,3.88889,NaN,62.23217,603.13344,'TABULADO','CTI',274,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','5',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,93.57538,906.90138,'TABULADO','CTI',412,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','6',15.55556,25,19.44444,5.55556,3.88889,NaN,87.67014,566.4465,'TABULADO','CTI',386,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','7',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,116.28785,751.34872,'TABULADO','CTI',512,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','8',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,135.82057,877.55183,'TABULADO','CTI',598,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','9',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,69.27304,671.37117,'TABULADO','CTI',305,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','10',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,104.25024,1010.35858,'TABULADO','CTI',459,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','11',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,97.66362,631.01553,'TABULADO','CTI',430,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','12',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,129.46108,836.46244,'TABULADO','CTI',570,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','13',18.33333,30.55556,25,5.55556,6.66667,NaN,151.03793,975.87285,'TABULADO','CTI',665,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','14',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,77.2224,748.41376,'TABULADO','CTI',340,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','15',18.33333,33.33333,25,8.33333,6.66667,NaN,116.28785,1127.02308,'TABULADO','CTI',512,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','16',21.11111,30.55556,25,5.55556,3.88889,NaN,109.24698,705.8569,'TABULADO','CTI',481,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','17',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,144.22419,931.84851,'TABULADO','CTI',635,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','18',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,168.07228,1085.9337,'TABULADO','CTI',740,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','19',21.11111,33.33333,25,8.33333,3.88889,NaN,86.30739,836.46244,'TABULADO','CTI',380,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','20',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,129.91533,1259.0961,'TABULADO','CTI',572,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','21',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,122.19309,789.50315,'TABULADO','CTI',538,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','22',23.88889,35,29.44444,5.55556,5.55556,NaN,161.03142,1040.44188,'TABULADO','CTI',709,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','23',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,187.15076,1209.20185,'TABULADO','CTI',824,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','24',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,96.75513,937.71842,'TABULADO','CTI',426,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','25',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,145.58694,1410.98007,'TABULADO','CTI',641,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','26',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,136.9562,884.88921,'TABULADO','CTI',603,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','27',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,179.88277,1162.24255,'TABULADO','CTI',792,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','28',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,208.50048,1347.14477,'TABULADO','CTI',918,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','29',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,108.79273,1054.38292,'TABULADO','CTI',479,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','30',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,163.07554,1580.47377,'TABULADO','CTI',718,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','31',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,153.76343,993.48258,'TABULADO','CTI',677,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','32',29.44444,40.55556,35,5.55556,5.55556,NaN,201.00537,1298.718,'TABULADO','CTI',885,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','33',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,232.12145,1499.76248,'TABULADO','CTI',1022,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','34',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,122.42022,1186.45594,'TABULADO','CTI',539,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','35',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,182.83539,1771.97965,'TABULADO','CTI',805,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','36',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,172.8419,1116.75073,'TABULADO','CTI',761,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','37',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,224.62634,1451.33571,'TABULADO','CTI',989,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','38',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,258.24079,1668.52245,'TABULADO','CTI',1137,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','39',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,138.31895,1340.54112,'TABULADO','CTI',609,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','40',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,205.09361,1987.69891,'TABULADO','CTI',903,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','41',21,32,27,5,6,NaN,164.21116,954.88791,'TABULADO','CTI',723,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','42',25.55556,35,29.44444,5.55556,3.88889,NaN,130.82383,845.26731,'TABULADO','CTI',576,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','43',27,37,32,5,5,NaN,179.20139,1042.05611,'TABULADO','CTI',789,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712B-L','BAC','FXT-0712B-L','44',28,37,32,5,4,NaN,157.39742,915.26601,'TABULADO','CTI',693,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','1',12.77778,22.22222,16.66667,5.55556,3.88889,NaN,82.67339,534.16198,'TABULADO','CTI',364,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','2',12.77778,23.88889,18.33333,5.55556,5.55556,NaN,108.33849,699.98699,'TABULADO','CTI',477,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','3',12.77778,25,19.44444,5.55556,6.66667,NaN,126.05421,814.45027,'TABULADO','CTI',555,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','4',12.77778,25,16.66667,8.33333,3.88889,NaN,65.63904,636.1517,'TABULADO','CTI',289,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','5',12.77778,27.77778,19.44444,8.33333,6.66667,NaN,97.20937,942.12086,'TABULADO','CTI',428,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','6',15.55556,25,19.44444,5.55556,3.88889,NaN,91.30413,589.92614,'TABULADO','CTI',402,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','7',15.55556,26.66667,21.11111,5.55556,5.55556,NaN,119.92185,774.82837,'TABULADO','CTI',528,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','8',15.55556,27.77778,22.22222,5.55556,6.66667,NaN,139.22745,899.56399,'TABULADO','CTI',613,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','9',15.55556,27.77778,19.44444,8.33333,3.88889,NaN,72.67991,704.38942,'TABULADO','CTI',320,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','10',15.55556,30.55556,22.22222,8.33333,6.66667,NaN,107.65711,1043.37684,'TABULADO','CTI',474,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','11',18.33333,27.77778,22.22222,5.55556,3.88889,NaN,101.29762,654.49517,'TABULADO','CTI',446,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','12',18.33333,29.44444,23.88889,5.55556,5.55556,NaN,132.86795,858.47461,'TABULADO','CTI',585,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','13',18.33333,30.55556,25,5.55556,6.66667,NaN,154.21768,996.41754,'TABULADO','CTI',679,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','14',18.33333,30.55556,22.22222,8.33333,3.88889,NaN,80.62927,781.43202,'TABULADO','CTI',355,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','15',18.33333,33.33333,25,8.33333,6.66667,NaN,119.69472,1160.04133,'TABULADO','CTI',527,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','16',21.11111,30.55556,25,5.55556,3.88889,NaN,112.65385,727.86907,'TABULADO','CTI',496,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','17',21.11111,32.22222,26.66667,5.55556,5.55556,NaN,147.63106,953.86068,'TABULADO','CTI',650,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','18',21.11111,33.33333,27.77778,5.55556,6.66667,NaN,171.0249,1105.01091,'TABULADO','CTI',753,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','19',21.11111,33.33333,25,8.33333,3.88889,NaN,89.94138,871.68191,'TABULADO','CTI',396,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','20',21.11111,36.11111,27.77778,8.33333,6.66667,NaN,133.3222,1292.11435,'TABULADO','CTI',587,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','21',23.88889,33.33333,27.77778,5.55556,3.88889,NaN,125.59996,811.51532,'TABULADO','CTI',553,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','22',23.88889,35,29.44444,5.55556,5.55556,NaN,163.98404,1059.51909,'TABULADO','CTI',722,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','23',23.88889,36.11111,30.55556,5.55556,6.66667,NaN,189.64913,1225.3441,'TABULADO','CTI',835,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','24',23.88889,36.11111,27.77778,8.33333,3.88889,NaN,100.38912,972.93789,'TABULADO','CTI',442,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','25',23.88889,38.88889,30.55556,8.33333,6.66667,NaN,148.76668,1441.7971,'TABULADO','CTI',655,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','26',26.66667,36.11111,30.55556,5.55556,3.88889,NaN,140.36307,906.90138,'TABULADO','CTI',618,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','27',26.66667,37.77778,32.22222,5.55556,5.55556,NaN,182.60826,1179.85229,'TABULADO','CTI',804,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','28',26.66667,38.88889,33.33333,5.55556,6.66667,NaN,210.31748,1358.8846,'TABULADO','CTI',926,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','29',26.66667,38.88889,30.55556,8.33333,3.88889,NaN,112.42673,1089.60239,'TABULADO','CTI',495,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','30',26.66667,41.66667,33.33333,8.33333,6.66667,NaN,166.02816,1609.08959,'TABULADO','CTI',731,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','31',29.44444,38.88889,33.33333,5.55556,3.88889,NaN,156.94317,1014.02728,'TABULADO','CTI',691,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','32',29.44444,40.55556,35,5.55556,5.55556,NaN,203.04949,1311.9253,'TABULADO','CTI',894,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','33',29.44444,41.66667,36.11111,5.55556,6.66667,NaN,233.25707,1507.09987,'TABULADO','CTI',1027,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','34',29.44444,41.66667,33.33333,8.33333,3.88889,NaN,126.05421,1221.67541,'TABULADO','CTI',555,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','35',29.44444,44.44444,36.11111,8.33333,6.66667,NaN,185.33376,1796.19303,'TABULADO','CTI',816,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','36',32.22222,41.66667,36.11111,5.55556,3.88889,NaN,175.5674,1134.36047,'TABULADO','CTI',773,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','37',32.22222,43.33333,37.77778,5.55556,5.55556,NaN,226.21621,1461.60806,'TABULADO','CTI',996,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','38',32.22222,44.44444,38.88889,5.55556,6.66667,NaN,258.69504,1671.45741,'TABULADO','CTI',1139,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','39',32.22222,44.44444,36.11111,8.33333,3.88889,NaN,141.72582,1373.55938,'TABULADO','CTI',624,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','40',32.22222,47.22222,38.88889,8.33333,6.66667,NaN,207.13773,2007.50986,'TABULADO','CTI',912,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','41',21,32,27,5,6,NaN,167.16378,972.05741,'TABULADO','CTI',736,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','42',25.55556,35,29.44444,5.55556,3.88889,NaN,134.2307,867.27948,'TABULADO','CTI',591,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','43',27,37,32,5,5,NaN,181.92689,1057.90487,'TABULADO','CTI',801,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-J','BAC','FXT-0712C-J','44',28,37,32,5,4,NaN,160.57717,933.75623,'TABULADO','CTI',707,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-K','BAC','FXT-0712C-K','41',21,32,27,5,6,NaN,182.83539,1063.18779,'TABULADO','CTI',805,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-K','BAC','FXT-0712C-K','42',25.55556,35,29.44444,5.55556,3.88889,NaN,147.17681,950.92572,'TABULADO','CTI',648,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-K','BAC','FXT-0712C-K','43',27,37,32,5,5,NaN,198.73412,1155.6389,'TABULADO','CTI',875,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-K','BAC','FXT-0712C-K','44',28,37,32,5,4,NaN,175.5674,1020.92442,'TABULADO','CTI',773,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-L','BAC','FXT-0712C-L','41',21,32,27,5,6,NaN,201.91386,1174.12912,'TABULADO','CTI',889,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-L','BAC','FXT-0712C-L','42',25.55556,35,29.44444,5.55556,3.88889,NaN,163.52979,1056.58414,'TABULADO','CTI',720,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-L','BAC','FXT-0712C-L','43',27,37,32,5,5,NaN,218.94822,1273.18389,'TABULADO','CTI',964,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-L','BAC','FXT-0712C-L','44',28,37,32,5,4,NaN,194.19162,1129.2243,'TABULADO','CTI',855,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-M','BAC','FXT-0712C-M','41',21,32,27,5,6,NaN,215.31422,1252.0522,'TABULADO','CTI',948,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-M','BAC','FXT-0712C-M','42',25.55556,35,29.44444,5.55556,3.88889,NaN,175.11315,1131.42551,'TABULADO','CTI',771,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-M','BAC','FXT-0712C-M','43',27,37,32,5,5,NaN,233.25707,1356.38989,'TABULADO','CTI',1027,'USGPM','BA-02','PDF 1';
    'BAC_FXT-0712C-M','BAC','FXT-0712C-M','44',28,37,32,5,4,NaN,207.36486,1205.82665,'TABULADO','CTI',913,'USGPM','BA-02','PDF 1';
};
P=cell2table(pc,'VariableNames',{'ID_modelo','Marca','Modelo','Ref_condicion','T_bh_C','T_entrada_C','T_salida_C','Rango_C','Aprox_C','Altitud_m','Caudal_m3h','Q_balance_kW','Estado','Tipo_dato','Caudal_original','Unidad_caudal','Fuente_ID','Pagina'});
[M,P]=normaliseCatalogue(M,P);
end
