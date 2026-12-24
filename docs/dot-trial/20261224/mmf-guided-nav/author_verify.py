"""Exact-source checks + bounding arithmetic, not C# execution or a WPF renderer.
Usage (after putting fixed Git blobs old/new into these four paths):
python3 verify.py OLD_PRODUCT OLD_SMOKE NEW_PRODUCT NEW_SMOKE
"""
import hashlib,json,sys,re,itertools
from pathlib import Path
def run(op,os,np,ns):
    def blob(s):
        b=s.encode("utf8")
        return hashlib.sha1(b"blob "+str(len(b)).encode()+b"\0"+b).hexdigest()
    def need(b,name):
        if not b: raise AssertionError(name)
        checks.append(name)
    checks=[]
    pins=["277a26a98bba065bf1599ae61f72cdbc4e9bbddb","709a4b7bb936093842d8e21bdde0ba8e45b3a580","bd0894eb33fa93e673626fc7f3663a1ed4986a68","4af8e73eeaf82cfe9a0fec495dc65e2563f75a39"]
    need([blob(v) for v in (op,os,np,ns)]==pins,"all exact source pins")
    # Actual production capture/verify/commit-isolation paths are byte-for-byte identical.
    before="        var outcome=new TextBox"; after="        DockPanel.SetDock(lower,Dock.Bottom);"
    need(op[:op.index(before)]==np[:np.index(before)],"setup and local input path unchanged")
    untouched,n=re.subn(r"SetStatus\(([^;\n]+)\);",r"status.Text=\1;",np[np.index(after):])
    need(n==9 and op[op.index(after):]==untouched,"all nine exact status values, event, source and result gates unchanged after pure display reset normalization")
    need("void SetStatus(string reason){status.Text=reason;statusView.ScrollToTop();}" in np,"new messages start at top")
    need("lower.Children.Add(buttons);lower.Children.Add(statusView);lower.Children.Add(outcome)" in np,"same order and always-visible action row")
    need("new ScrollViewer{Content=status,MaxHeight=84,Focusable=true,VerticalScrollBarVisibility=ScrollBarVisibility.Auto" in np,"all status text in keyboard-focusable capped vertical scroll")
    need("HorizontalScrollBarVisibility=ScrollBarVisibility.Disabled" in np[np.index("var statusView"):np.index(after)],"no horizontal scroll forcing a wider viewport")
    need("TextWrapping=TextWrapping.Wrap,MaxHeight=125" in np,"existing outcome cap retained")
    aa="            StackPanel Page("; ab="            Test(status.Text.StartsWith"
    need(os[os.index(aa):os.index(ab)]==ns[ns.index(aa):ns.index(ab)],"original 5-page, input, edit, rejection controls unchanged")
    need("verify.IsEnabled" in ns and "verify.ActualHeight>0" in ns and "tabs.ActualHeight>0" in ns,"three original acceptance operands present")
    check=ns[ns.index("void CheckPage"):ns.index("string held=status.Text")]
    for a in ('Bounds(tabs,"tabs")','Bounds(tab,"selected header")','Bounds(view,"selected page")','Bounds(verify,"verify")','Bounds(close,"close")','tabs.SelectedContent==view','for(int i=0;i<tabs.Items.Count;i++)CheckPage(i)'):
        need(a in check,a)
    need("form.Show();" in ns and "form.ShowDialog(" not in ns,"native modeless product loaded")
    need(ns.index("form.Width=compact.Width;form.Height=compact.Height")<ns.index("form.Show();"),"actual desired outer viewport set first")
    need("form.ShowActivated=false;form.ShowInTaskbar=false" in ns and "VirtualScreenLeft-compact.Width" in ns,"non-activating offscreen smoke")
    need("form.IsLoaded&&PresentationSource.FromVisual(dock)!=null" in ns,"real presentation source required")
    need("DispatcherPriority.Background" in ns and "CancellationToken.None,TimeSpan.FromSeconds(5)" in ns,"bounded dispatcher turn")
    need("control.IsLoaded&&control.IsVisible&&control.IsEnabled&&control.IsDescendantOf(dock)" in ns,"loaded visible enabled descendants")
    need("control.TransformToAncestor(dock).TransformBounds(new Rect(control.RenderSize))" in ns,"actual WPF geometry used")
    need("box.Right<=dock.ActualWidth+tol&&box.Bottom<=dock.ActualHeight+tol" in ns and "box.Left>=-tol&&box.Top>=-tol" in ns,"all four edges in product dock")
    need("area.Bottom<=Math.Min(submitBox.Top,closeBox.Top)+tol" in ns,"no tab/footer overlap")
    need("Require(statusView.ScrollableHeight>0" in ns and "statusView.VerticalOffset+tol>=statusView.ScrollableHeight" in ns,"long reasons can reach end, no truncation")
    need("flags.Select(f=>f.IsChecked).SequenceEqual(expectedChecks)" in ns and 'answer.Text==""' in ns,"layout does not grant validation")
    need("finally{form.Close();}" in ns,"synthetic dialog always closed")
    need('dock.InputHitTest(new Point(box.X+box.Width/2,box.Y+box.Height/2))' in ns and 'if(ReferenceEquals(hit,control))return;' in ns,"center hit must reach actual target")
    need('Require(false,label+" center is obscured")' in ns and 'control.IsHitTestVisible&&box.Width>=20&&box.Height>=16' in ns,"disabled hit or tiny control refused")
    need('CheckHit(verify,submitBox,"verify");CheckHit(close,closeBox,"close")' in ns and 'CheckHit(tab,Bounds(tab,"selected header")' in ns,"header and both buttons independently hit tested")
    need('viewport.Width>=120&&viewport.Height>=48' in ns,"usable selected viewport floor")
    t=ns[ns.index("string longReason=status.Text;"):]
    need(t.index("verify.RaiseEvent")<t.index('Require(status.Text==held&&answer.Text==""')<t.index("status.Text=longReason;Layout();")<t.index("Require(statusView.ScrollableHeight>0&&statusView.VerticalOffset==0")<t.rindex("verify.RaiseEvent"),"real HOLD → re-expanded text before layout → top of still-long extent → real HOLD again")
    need(ns.count("verify.RaiseEvent(new RoutedEventArgs(Button.ClickEvent))")==3 and "statusView.ScrollToTop();" not in ns,"no fixture-side reset to mask product behavior")
    need("WorkStore(" not in ns and "new OpenFileDialog" not in ns and "File." not in ns,"test does not introduce disk/DB/private sources")
    # Here C is the modeled effective client height after chrome and outer margins.
    # Stress under the established compact outer 464 DIPs; not an observed host DPI.
    # Text natural height uses UI-relative DIP line measurements, not private input.
    cap=int(re.search(r"Content=status,MaxHeight=(\d+)",np)[1]); outmax=int(re.search(r"IsReadOnly=true,TextWrapping=TextWrapping.Wrap,MaxHeight=(\d+)",np)[1])
    cases=list(itertools.product((382,398,414,430,444), (26,38,55), (0,22,70,outmax), (1,2,6,12,24,48), (15,18,22)))
    prior_empty=prior_usable=changed=0;newmin=float("inf");short=0
    for client,btn,ans,n,h in cases:
        natural=6+n*h
        old=max(0,client-btn-ans-natural);new=max(0,client-btn-ans-min(natural,cap))
        assert new>=old and new>0
        newmin=min(newmin,new);prior_empty+=old==0;prior_usable+=old>0;changed+=old!=new
        if natural<=cap:
            assert new==old;short+=1
    # In the old short final extent, clamp can make a missing reset indistinguishable.
    # In V2.1 restore the long final extent before layout to keep the failure observable.
    scroll_scenarios=[]
    for old_extent,new_extent in itertools.product((85,120,300,1024),(85,120,300,1024)):
        bottom=old_extent-cap
        size_after_short=0
        retained=min(bottom,new_extent-cap)
        assert min(bottom,size_after_short)==0 and retained>0
        scroll_scenarios.append(retained)
    return {"scroll_mutation_model":{"offset_pairs":len(scroll_scenarios),"without_reset_masked_by_short_extent":len(scroll_scenarios),"without_reset_detected_by_v2_1":sum(v>0 for v in scroll_scenarios),"with_reset_rejected":0},"source_checks":checks,"source_checks_passed":len(checks),"envelope":{"cases":len(cases),"old_no_tab_space":prior_empty,"old_space_remains":prior_usable,"improved_tab_allocation":changed,"short_status_unchanged":short,"new_no_tab_space":0,"minimum_remaining_tab_dip":newmin},"windows_wpf_candidate":"NOT_RUN","actual_old_windows":"Run 51340037565 failed compact navigation; per-operand values not present"}
if __name__=="__main__":
    a=[Path(p).read_bytes().decode("utf8") for p in sys.argv[1:]]
    print(json.dumps(run(*a),ensure_ascii=False,indent=2))
