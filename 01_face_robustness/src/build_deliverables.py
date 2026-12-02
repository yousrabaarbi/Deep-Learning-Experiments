"""Generate IEEE-style Word manuscript and light-theme PowerPoint from actual CSVs."""
from pathlib import Path
import argparse, subprocess, shutil
import numpy as np, pandas as pd
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION_START
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from pptx import Presentation
from pptx.util import Inches as I, Pt as P
from pptx.dml.color import RGBColor as C
from pptx.enum.shapes import MSO_SHAPE
from .reporting import collect,make_figures,PILOT,REFS

TITLE='Evaluating FaceNet and ArcFace Deep Facial Embeddings for Automatic Attendance Systems Under Pose, Illumination, Occlusion, Blur, Low-Resolution, and Compression Perturbations'
AUTHORS='Rayane Baghdad Jamai  •  Yousra Baarbi'
SEVERE=['blur_5','resolution_0.125','jpeg_10','shadow_0.9','darkening_4','occlusion_0.4']
SHORT=['Blur σ=5','Resolution 1/8','JPEG Q10','Shadow 0.9','Gamma 4','Occlusion 40%']
def pct(x):return f'{100*x:.1f}%' if pd.notna(x) else 'N/A'
def dec(x):return f'{x:.3f}' if pd.notna(x) else 'N/A'

def table(d,headers,rows):
    t=d.add_table(rows=1,cols=len(headers));t.style='Table Grid';t.autofit=False
    weights={2:[.37,.63],3:[.31,.42,.27],4:[.40,.20,.20,.20],5:[.27,.17,.19,.17,.20]}[len(headers)]
    for col,w in zip(t.columns,weights):col.width=Inches(3.42*w)
    for cell,w in zip(t.rows[0].cells,weights):cell.width=Inches(3.42*w)
    for i,h in enumerate(headers):t.rows[0].cells[i].text=str(h)
    for row in rows:
        for c,x,w in zip(t.add_row().cells,row,weights):c.text=str(x);c.width=Inches(3.42*w)
    for ri,row in enumerate(t.rows):
        for c in row.cells:
            for p in c.paragraphs:
                p.paragraph_format.space_after=Pt(1);p.paragraph_format.space_before=Pt(1)
                for r in p.runs:r.font.size=Pt(8);r.bold=ri==0
    return t

def write_paper(root,data,fig):
    d=Document();sec=d.sections[0];sec.page_width=Inches(8.5);sec.page_height=Inches(11);sec.top_margin=Inches(.75);sec.bottom_margin=Inches(.8);sec.left_margin=sec.right_margin=Inches(.65)
    normal=d.styles['Normal'];normal.font.name='Times New Roman';normal.font.size=Pt(10);normal.font.color.rgb=RGBColor(0,0,0);normal.paragraph_format.space_after=Pt(4);normal.paragraph_format.line_spacing=1.0;normal.paragraph_format.alignment=WD_ALIGN_PARAGRAPH.JUSTIFY
    def p(s):return d.add_paragraph(s)
    def heading(s):
        q=d.add_paragraph();q.alignment=WD_ALIGN_PARAGRAPH.CENTER;q.paragraph_format.space_before=Pt(7);q.paragraph_format.space_after=Pt(4);q.paragraph_format.keep_with_next=True;r=q.add_run(s);r.bold=True;r.font.size=Pt(10)
    def sub(s):
        q=d.add_paragraph();q.paragraph_format.keep_with_next=True;r=q.add_run(s);r.italic=True;r.bold=True
    def cap(s):
        q=d.add_paragraph(s);q.alignment=WD_ALIGN_PARAGRAPH.CENTER;q.paragraph_format.keep_with_next=True
        for r in q.runs:r.font.size=Pt(8)
    q=d.add_paragraph();q.alignment=WD_ALIGN_PARAGRAPH.CENTER;r=q.add_run(TITLE);r.font.size=Pt(19);r.bold=True
    q=d.add_paragraph(AUTHORS);q.alignment=WD_ALIGN_PARAGRAPH.CENTER
    q=d.add_paragraph('Al Akhawayn University, Ifrane, Morocco\nr.baghdadjamai@aui.ma  |  y.baarbi@aui.ma');q.alignment=WD_ALIGN_PARAGRAPH.CENTER
    if data is None:
        q=d.add_paragraph('DRAFT — Full Colab experiments not yet executed');q.alignment=WD_ALIGN_PARAGRAPH.CENTER;q.runs[0].bold=True
    sec=d.add_section(WD_SECTION_START.CONTINUOUS);cols=sec._sectPr.xpath('./w:cols')[0];cols.set(qn('w:num'),'2');cols.set(qn('w:space'),'288')
    if data is None: abstract='This study investigates the robustness of frozen deep facial embeddings for a simulated attendance scenario in which enrollment images are clean and probe images are degraded. The reported pilot on 200 LFW pairs and 100 identities found rank-1 accuracy of 94% on clean images, 39% under heavy blur, and 51% at one-eighth resolution. We specify a full evaluation of 6,000 official LFW pairs and 1,680 closed-set identities, comparing a FaceNet-style Inception-ResNet-v1 with an ArcFace-style ResNet-50 under 25 image-quality conditions and pose tests. Ten-fold verification, fixed clean thresholds, detector ablation, and paired uncertainty estimates are implemented in Colab-ready code. Full-run results are pending; the pilot values are not evidence of the final comparison.'
    else:
        a,diff,ab,pose,nat=data;clean=a[a.condition=='clean'].set_index('model');f=clean.loc['FaceNet-style'];arc=clean.loc['ArcFace-style'];abstract=f'This study evaluates frozen deep facial embeddings under a simulated attendance scenario with clean enrollment and degraded probe images. We compare a FaceNet-style Inception-ResNet-v1 and an ArcFace-style ResNet-50 using 6,000 official LFW pairs and 1,680 closed-set identities. Clean ten-fold accuracy is {pct(f.condition_accuracy)} and {pct(arc.condition_accuracy)}, respectively; clean rank-1 is {pct(f.rank1)} and {pct(arc.rank1)}. Twenty-five quality perturbations, pose tests, detector ablation, and paired uncertainty estimates assess robustness. The evaluation measures both recognition and detection, without claiming classroom deployment validity. The findings are limited to these pretrained checkpoints and benchmark protocol.'
    p('Abstract—'+abstract);p('Keywords—face embeddings, FaceNet, ArcFace, LFW, robustness, verification, identification, attendance.')
    heading('I. INTRODUCTION');p('A clean enrollment image and an imperfect probe create an asymmetric recognition problem. Blur, reduced resolution, compression, shadows, darkening, occlusion and pose can reduce recognition accuracy or prevent detection altogether. A high verification score does not necessarily imply correct closed-set identification among many candidates. The objective is to measure these effects in a controlled benchmark, not to deploy a student surveillance or attendance service. We ask (1) which degradations cause the largest losses, (2) whether two frozen embedding families behave differently under identical inputs, and (3) how much observed degradation is associated with detection failure.')
    heading('II. RELATED WORK');p('FaceNet [7] learns a unit-normalized Euclidean embedding with triplet loss: L = max(0, d²(a,p) − d²(a,n) + α), with α = 0.2 in the paper. Online semi-hard negative selection uses negatives farther from the anchor than the positive but within the margin. The original work reports 99.63% LFW verification accuracy (standard error 0.09 percentage points) with extra face alignment, and 98.87% with a fixed center crop. Table IV of [7] reports validation rate at FAR = 0.001 of 86.5% at JPEG quality 90 and 67.3% at quality 10 on a separate hold-out dataset, not LFW. Its image-size study reports 79.5% at 80 × 80 and 37.8% at 40 × 40 pixels. These values motivate our resolution and JPEG sweeps, but are not directly comparable to rank-1 or AUC.')
    p('ArcFace [2] adds an angular margin to the target-class logit, s cos(θ + m), to encourage compact identities and separation on the unit hypersphere. The original R100/MS1MV2 experiment reports 99.83% LFW accuracy. LFW [4] provides a standard verification protocol with unconstrained faces. MTCNN [10] uses a three-stage cascade (P-Net, R-Net, O-Net) to localize faces and landmarks; Inception-ResNet [9] combines parallel convolution paths with residual connections. VGGFace2 [1] provides training diversity across pose and age. The FaceNet-style checkpoint is distributed via [3] and [6]; the ArcFace-style checkpoint via [5]. These are substitutes, not the authors’ original checkpoints.')
    cap('TABLE I. PUBLISHED LFW VERIFICATION BASELINES');table(d,['Source','Checkpoint / setup','Accuracy'],[['FaceNet [7]','NN1, extra alignment','99.63%'],['FaceNet [7]','NN1, center crop','98.87%'],['ArcFace [2]','R100, MS1MV2','99.83%']])
    heading('III. MATERIALS AND METHODS');sub('A. Data acquisition and protocol');p('LFW-funneled is downloaded from the scikit-learn Figshare mirror [8] with SHA-256 verification. The dataset contains 13,233 images of 5,749 people. The official pairs.txt file defines 10 folds, each with 300 genuine and 300 impostor pairs. The first image remains clean; only the second is perturbed. For identification, a seeded random choice selects two distinct images for each of 1,680 identities with at least two photos: one clean gallery and one probe. The two tasks share images and are not independent datasets. Images are decoded as RGB at 250 × 250; no training, fine-tuning or test-set checkpoint selection is performed.')
    sub('B. Models and preprocessing');p('Both models use the same largest MTCNN box (thresholds 0.6, 0.7, 0.7; minimum face size 20), square crop and reflected borders. If detection fails, the fallback method uses a centered crop covering 65% of the shorter side. FaceNet-style: 160 × 160, (x − 127.5)/128, VGGFace2-pretrained Inception-ResNet-v1, 512-D. ArcFace-style: 112 × 112, (x − 127.5)/127.5, buffalo_l w600k_r50 ResNet-50 (WebFace600K), 512-D. Both embeddings are L2-normalized. Shared box-only cropping controls preprocessing but is not ArcFace’s optimized five-point alignment. Differences reflect checkpoint, training data, architecture and preprocessing, not only the loss. The original FaceNet used 128 dimensions. No model hyperparameters are tuned; thresholds alone are calibrated on training folds.')
    sub('C. Controlled degradation and pose');p('Apply one perturbation before detection, using the same deterministic seed per image across severity levels and models. All conditions keep the clean enrollment fixed. The original pilot generators were described but their source was not supplied; exact intermediate levels and crop choices are reconstructed and documented.')
    cap('TABLE II. QUALITY CONDITIONS (PLUS CLEAN)');table(d,['Perturbation','Severity levels'],[['Gaussian blur','σ = 1, 2, 3, 5 px'],['Resolution','1/2, 1/4, 1/8 (down/up)'],['JPEG quality','90, 70, 50, 30, 10'],['Side shadow','0.3, 0.5, 0.7, 0.9'],['Gamma darkening','1.5, 2, 2.5, 3, 4'],['Black occlusion','10, 20, 30, 40% of clean box']])
    p('Pose is studied separately through deterministic ±15°, ±30°, ±45° in-plane rotation and a natural landmark-asymmetry proxy: absolute projection of the nose displacement from the eye midpoint on the eye axis divided by eye distance. The proxy bins are <0.15, 0.15–<0.30 and ≥0.30. This is not a measured yaw angle; landmark availability introduces selection bias. Neither procedure simulates true 3D pose with known ground truth.')
    sub('D. Metrics and experiment order');p('Cosine similarity of unit embeddings is monotone with squared L2 distance: ||u − v||² = 2 − 2 cos(u,v). ROC-AUC measures score ranking. Verification accuracy, true accept rate (TAR), and false accept rate (FAR) are measured on each held-out fold using thresholds fitted on the other nine folds. We report both condition-calibrated and fixed-clean thresholds. A separate threshold maximizes training TAR under FAR ≤ 0.001; held-out FAR is reported, not assumed to match the target. Because each test fold has 300 negative pairs, rare FAR estimates are discrete. Rank-1 is the fraction of probes whose top gallery match is correct. Closed-set identification does not measure rejection of unknown persons.')
    p('Experiment 01 establishes clean baselines; 02 sweeps all 25 quality conditions for both models; 03 pairs the rank-1 outcomes and uses 2,000 bootstrap resamples over the 1,680 probes to estimate 95% intervals for ArcFace minus FaceNet; 04 contrasts dynamic detection with center fallback, strict rejection and diagnostic clean-box crops at severe settings; 05 evaluates pose. Strict detection failures count as rejected verification pairs and incorrect identification probes; coverage is reported alongside accuracy. The clean-box diagnostic uses unavailable-at-deployment information and is not a proposed deployment method. Common detected probes are additionally compared between dynamic and clean-box crops. Bootstrap intervals are exploratory and not adjusted for multiple comparisons.')
    heading('IV. RESULTS AND DISCUSSION');sub('A. Previously reported pilot')
    p('The progress report (200 pairs, 100 identities) is the only measured project result available before the full run. It reported 94% clean rank-1, 39% under σ = 5 blur and 51% at 1/8 resolution. At 40% occlusion, detection fell to 81.5% and rank-1 to 74%. JPEG and shadow were less damaging in this small sample; higher pilot AUC than clean can be sampling noise and does not establish improvement. The new split and generator reconstruction may produce different values.')
    cap('TABLE III. SELECTED REPORTED PILOT VALUES');table(d,['Condition','AUC','Rank-1','Detected'],[[r[0],dec(r[1]),pct(r[2]),pct(r[3])] for r in PILOT if r[0] in ['Clean','Blur σ=5','Resolution 1/8','JPEG Q10','Occlusion 40%']])
    q=d.add_paragraph();q.alignment=WD_ALIGN_PARAGRAPH.CENTER;q.add_run().add_picture(str(fig/'paper_rank1.png'),width=Inches(3.35));q.paragraph_format.space_after=Pt(1)
    q=d.add_paragraph('Fig. 1. '+('Reported pilot rank-1 accuracy.' if data is None else 'Rank-1 under severe perturbations (full run).'));q.alignment=WD_ALIGN_PARAGRAPH.CENTER;q.runs[0].font.size=Pt(8)
    if data is None:
        sub('B. Full LFW comparison (pending)');p('The full experiments have not been executed in this environment. The Colab runner will write per-condition scores, fold thresholds and metrics, detection coverage, paired rank-1 differences, and pose results; the report and slides are regenerated directly from those CSVs. No ArcFace or full-LFW metrics are claimed in this draft. The reported pilot is not a substitute for the required full experiment. No volunteer photographs were supplied or collected.')
    else:
        a,diff,ab,pose,nat=data;sub('B. Full LFW results');
        cap('TABLE IV. CLEAN TEN-FOLD VERIFICATION');table(d,['Model','Acc. ± SE','AUC','Rank-1'],[[r.model,f'{100*r.condition_accuracy:.2f} ± {100*r.condition_accuracy_se:.2f}%',dec(r.auc),pct(r.rank1)] for r in a[a.condition=='clean'].itertuples()]);
        cap('TABLE V. SEVERE CONDITIONS: RANK-1 / FIXED-CLEAN TAR');rows=[]
        for t,n in zip(SEVERE,SHORT):
            g=a[a.condition==t].set_index('model');rows.append([n,*[f'{pct(g.loc[m].rank1)} / {pct(g.loc[m].fixed_clean_far001_tar)}' for m in ['FaceNet-style','ArcFace-style']]])
        table(d,['Condition','FaceNet','ArcFace'],rows)
        for m,g in a.groupby('model'):
            base=g[g.condition=='clean'].iloc[0];worst=g.loc[g.rank1.idxmin()];p(f'{m}: the largest observed rank-1 loss is at {worst.condition} ({pct(base.rank1)} to {pct(worst.rank1)}, a {(base.rank1-worst.rank1)*100:.1f} percentage-point decline). Its fixed-clean TAR is {pct(worst.fixed_clean_far001_tar)} at observed held-out FAR {pct(worst.fixed_clean_far001_far)}. The comparison with published LFW numbers is contextual only, since training data and alignment differ.')
        g=diff[diff.condition!='clean'];w=g.loc[g.arc_minus_facenet.abs().idxmax()];p(f'The largest absolute paired model difference is at {w.condition}: ArcFace minus FaceNet = {w.arc_minus_facenet*100:.1f} pp (95% bootstrap interval {w.ci95_low*100:.1f} to {w.ci95_high*100:.1f} pp). The intervals are conditional on this gallery and benchmark; they do not establish robustness in classrooms.')
        sub('C. Detection and pose');cap('TABLE VI. OCCLUSION 40%: DETECTOR DIAGNOSTIC');g=a[a.condition=='occlusion_0.4'];rows=[]
        for r in g.itertuples():
            x=ab[(ab.condition==r.condition)&(ab.model==r.model)].set_index('mode');rows.append([r.model,pct(r.probe_detection),pct(r.rank1),pct(x.loc['strict'].rank1),pct(x.loc['oracle'].rank1)])
        table(d,['Model','Detect','Fallback','Strict','Clean box'],rows)
        p('A gap between strict and clean-box performance indicates sensitivity to the detection/cropping stage, but the clean-box condition is not an additive causal decomposition. The matched-detected comparison is saved separately. A lower strict rank-1 may coexist with better verification accuracy if missing impostor pairs are rejected; coverage is therefore essential.')
        cap('TABLE VII. POSE: RANK-1');table(d,['Rotation','FaceNet','ArcFace'],[[str(v)+'°',*[pct(pose[(pose.level==v)&(pose.model==m)].rank1.iloc[0]) for m in ['FaceNet-style','ArcFace-style']]] for v in [15,30,45]])
        p('Natural pose proxy results (bin counts and AUC) are saved with the experiment. The proxy measures landmark asymmetry rather than true yaw; low sample sizes and detection selection limit interpretation. Full curves, calibration scores, fold metrics and uncertainty intervals are in the repository.')
    sub('D. Limitations and ethical use');p('LFW is not representative of classrooms, students, multi-face scenes or camera distances. The gallery is closed-set, training identities may overlap LFW, and pretrained datasets differ. Artificial corruption is not a complete model of camera behavior. Pose angles are not available. We do not collect or publish student photos, biometric templates or identity predictions. The planned volunteer evaluation requires informed consent, university approval if applicable, a non-biometric attendance alternative, private storage, and an opt-out; no volunteer results are claimed. The InsightFace public weights are restricted to non-commercial research [5]. No operational attendance or deployment is justified by these experiments.')
    heading('V. CONCLUSION');p(('The pilot suggests strong blur and small resolution are important failure modes; the full comparison and pose/detector analyses remain to be measured. ' if data is None else 'The full benchmark quantifies robustness under controlled image changes, with model comparisons and detection diagnostics reported separately. ')+'Future work should evaluate consented, representative classroom conditions and open-set rejection, independently validate thresholds, and compare native model alignment. A human review or non-biometric alternative is essential rather than automatic attendance decisions based on these results.')
    heading('ACKNOWLEDGEMENT OF GENERATIVE AI');p('ChatGPT assisted in experiment design, code implementation, documentation, and drafting. No LLM was used for recognition, prediction or scoring. The authors must review the implementation, verify the reported metrics, and retain responsibility for all conclusions. The original pilot was supplied in the progress report.')
    heading('REFERENCES')
    for i,(_,r,url) in enumerate(REFS,1):
        q=p(f'[{i}] {r}'+(f' [Online]. Available: {url}' if i in [3,5,6,8] else ''));q.paragraph_format.space_after=Pt(2)
        for run in q.runs:run.font.size=Pt(8)
    dest=root/'documentation/IEEE_Paper.docx';d.save(dest);return dest

NAVY='14283F';BLUE='2368A0';TEAL='0B807A';GRAY='526273';LIGHT='EFF4F8';WHITE='FFFFFF'
def rgb(s):return C.from_string(s)
def make_slides(root,data,fig):
    r=Presentation();r.slide_width=I(13.333);r.slide_height=I(7.5)
    def text(sl,x,y,w,h,s,size=22,bold=False,color=NAVY):
        tf=sl.shapes.add_textbox(I(x),I(y),I(w),I(h)).text_frame;tf.word_wrap=True;tf.margin_left=I(.02);tf.margin_right=I(.02);tf.margin_top=I(.02);tf.margin_bottom=I(.02)
        for i,line in enumerate(s.split('\n')):
            p=tf.paragraphs[0] if i==0 else tf.add_paragraph();p.text=line;p.font.name='Aptos';p.font.size=P(size);p.font.bold=bold;p.font.color.rgb=rgb(color);p.space_after=P(5)
        return tf
    def box(sl,x,y,w,h,color=LIGHT):
        sh=sl.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,I(x),I(y),I(w),I(h));sh.fill.solid();sh.fill.fore_color.rgb=rgb(color);sh.line.fill.background();return sh
    def base(title,kicker,notes):
        sl=r.slides.add_slide(r.slide_layouts[6]);sl.background.fill.solid();sl.background.fill.fore_color.rgb=rgb(WHITE)
        text(sl,.55,.25,12,.3,kicker.upper(),12,True,TEAL);text(sl,.55,.68,12.15,.75,title,32,True)
        sh=sl.shapes.add_shape(MSO_SHAPE.RECTANGLE,I(.55),I(1.52),I(12.2),I(.045));sh.fill.solid();sh.fill.fore_color.rgb=rgb(TEAL);sh.line.fill.background()
        text(sl,.55,7.12,11,.25,'AUI  /  Face embedding robustness  •  '+('Full benchmark' if data is not None else 'Pilot + planned full benchmark'),10,False,GRAY);text(sl,12.1,7.08,.6,.3,str(len(r.slides)).zfill(2),11,True,GRAY)
        sl.notes_slide.notes_text_frame.text=notes;return sl
    def picture(sl,path,x,y,w,h=None):
        if h is None:sl.shapes.add_picture(str(path),I(x),I(y),width=I(w))
        else:sl.shapes.add_picture(str(path),I(x),I(y),width=I(w),height=I(h))
    def card(sl,x,y,w,h,head,body):
        box(sl,x,y,w,h);text(sl,x+.22,y+.18,w-.44,.55,head,24,True,BLUE);text(sl,x+.22,y+.88,w-.44,h-1,body,18,False,GRAY)
    s=base('How robust are facial embeddings?','Research project','We study image quality in a controlled benchmark inspired by attendance, not a deployed student identification system. The pilot was measured earlier; full-run status is shown throughout.');text(s,.65,2.15,11.9,1.3,'FaceNet vs. ArcFace under realistic image-quality perturbations',37,True);text(s,.68,3.75,11.8,.6,AUTHORS,24);text(s,.68,4.52,11.5,.55,'Al Akhawayn University  |  '+('Full benchmark results' if data else 'Full Colab evaluation pending'),19,False,GRAY);box(s,.7,5.65,11.8,.65,LIGHT);text(s,.95,5.79,11.3,.4,'Research-only evaluation  •  no student photos or deployment claims',18,True,TEAL)
    s=base('One clean enrollment, one degraded probe','Introduction','LFW gives an established benchmark. The verification and identification tasks use distinct protocols, and the 1,680-person gallery is held fixed. The full counts are target counts validated by the runner.');card(s,.65,1.85,3.85,2.2,'6,000 pairs','10 official folds\n300 genuine + 300 impostor / fold');card(s,4.73,1.85,3.85,2.2,'1,680 identities','One enrollment image\nOne different probe per identity');card(s,8.81,1.85,3.85,2.2,'26 conditions','Clean + 25 degradations\nPose tested separately');text(s,.7,4.55,11.9,.6,'Research questions',23,True);text(s,.7,5.25,11.8,1.45,'Which quality changes cause the largest losses?\nDo the two checkpoints differ under the same inputs?\nHow much of the loss is associated with detection?',21)
    s=base('Two frozen models, one shared detector','Modeling approaches','Original FaceNet uses triplet loss with a 0.2 margin; ArcFace adds angular margin during classification training. We do not retrain either model. Both actual checkpoints output 512-dimensional unit embeddings. Shared box crops control a factor but are not ArcFace-native alignment.');card(s,.65,1.85,5.9,2.3,'FaceNet-style','Inception-ResNet-v1 • VGGFace2\n160 × 160 crop • 512-D embedding\nOriginal method: triplet loss');card(s,6.78,1.85,5.9,2.3,'ArcFace-style','ResNet-50 • WebFace600K\n112 × 112 crop • 512-D embedding\nOriginal method: angular margin');text(s,.7,4.6,11.9,.55,'Shared inference pipeline',22,True);steps=['Input image','MTCNN box','Square crop','Embedding','Cosine score'];
    for i,st in enumerate(steps):
        x=.68+i*2.47;box(s,x,5.35,2.15,.95);text(s,x+.12,5.61,1.95,.52,st,17,True); 
        if i<4:text(s,x+2.17,5.54,.3,.5,'→',23,True,TEAL)
    s=base('A reproducible experimental sequence','Modeling approaches','The same probe corruption and enrollment are used for both models. Ten-fold thresholds are fitted only on nine folds. Fixed-clean thresholds model distribution shift; paired bootstrap differences are conditional on the fixed gallery.');items=[('01','Clean baseline','Both frozen models; ten-fold accuracy, AUC, rank-1'),('02','Quality sweep','Blur, resolution, JPEG, shadow, darkening, occlusion'),('03','Model comparison','Paired rank-1 differences and 95% bootstrap intervals'),('04','Detector ablation','Fallback vs. strict vs. clean-box diagnostic'),('05','Pose','In-plane rotation + natural landmark-asymmetry proxy')]
    for i,(n,h,b) in enumerate(items):
        y=1.82+i*.96;box(s,.68,y,.72,.65,TEAL);text(s,.79,y+.15,.53,.35,n,18,True,WHITE);text(s,1.65,y+.03,3.35,.5,h,21,True);text(s,5.0,y+.06,7.5,.6,b,18,False,GRAY)
    s=base('Published benchmarks are context, not our results','Related work','FaceNet reports 99.63% on LFW with extra alignment and 98.87% with a fixed crop. ArcFace reports 99.83% for R100/MS1MV2. Different checkpoints, alignment and training data prevent a direct replication claim. FaceNet Table IV uses a different hold-out dataset and FAR threshold.');card(s,.65,1.9,5.9,2.25,'99.63%','Original FaceNet, LFW accuracy\n99.63% with extra alignment\n98.87% with center crop');card(s,6.78,1.9,5.9,2.25,'99.83%','Original ArcFace, LFW accuracy\nR100 trained on MS1MV2\nNot our ResNet-50 checkpoint');text(s,.7,4.55,11.9,.55,'FaceNet Table IV: image quality',23,True);text(s,.7,5.28,11.8,1.4,'JPEG Q90 → Q10: 86.5% → 67.3% validation rate at FAR 0.001.\n80 × 80 → 40 × 40: 79.5% → 37.8%.\nMeasured on a separate hold-out set; not rank-1 or LFW AUC.',19)
    s=base('The pilot revealed sensitivity to blur and resolution','Results & discussion','These are the exact values from the progress report, not a new experiment. The sample was small and the initial checkpoint was FaceNet-style. Do not use the pilot as evidence that ArcFace is superior.');picture(s,fig/'pilot.png',.65,1.85,8.1,4.5);card(s,9.0,1.88,3.65,1.44,'94% → 39%','Heavy blur (rank-1)');card(s,9.0,3.45,3.65,1.44,'94% → 51%','1/8 resolution');card(s,9.0,5.02,3.65,1.44,'81.5%','Detection at 40% occlusion')
    if data:
        a,diff,ab,pose,nat=data
        s=base('Full benchmark: rank-1 across image quality','Results & discussion','These curves are generated from the completed run. A fixed clean enrollment and shared perturbations support paired comparisons.');picture(s,fig/'rank1_sweeps.png',1.8,1.75,9.7,5.15)
        s=base('Fixed clean thresholds reveal verification shift','Results & discussion','TAR is computed using the threshold calibrated on clean training folds at target FAR 0.001. Actual test FAR is saved in the fold CSVs; the target does not guarantee test FAR.');picture(s,fig/'tar_sweeps.png',1.8,1.75,9.7,5.15)
        s=base('Model comparison: paired differences','Results & discussion','The interval represents paired resampling of the fixed identity probes. Positive values favor ArcFace and negative values favor FaceNet; overlapping zero is not strong evidence of a difference.');picture(s,fig/'paired.png',1.0,1.85,8.8,4.8);text(s,10,2.15,2.6,3.5,'Positive:\nArcFace higher\n\nNegative:\nFaceNet higher\n\nExploratory CIs',18,True)
        s=base('Detection and pose are separate failure modes','Results & discussion','The oracle clean crop is diagnostic only and does not represent a deployable model. Rotation is in-plane; landmark proxy is not ground-truth yaw.');picture(s,fig/'ablation.png',.7,2.0,6.15,3.6);picture(s,fig/'pose.png',7.0,2.0,5.6,3.6);text(s,.8,6.02,11.9,.7,'Left: FaceNet-style detector ablation.  Right: both models under in-plane rotation.',17,False,GRAY)
    else:
        s=base('Full experiments: results still pending','Results & discussion','Explain what must be executed. Do not present these planned experiments as measured results. Colab will regenerate this slide deck using actual CSV results.');card(s,.7,1.95,3.83,3.6,'Verification','ROC-AUC\nTen-fold accuracy\nTAR and observed FAR\nClean vs. condition thresholds');card(s,4.75,1.95,3.83,3.6,'Identification','Rank-1\nPaired bootstrap intervals\nDetection coverage\nMatched detector ablation');card(s,8.8,1.95,3.83,3.6,'Pose','15°, 30°, 45° rotations\nLandmark-asymmetry bins\nMissing-landmark counts\nNot ground-truth yaw');text(s,.75,6.0,11.9,.65,'No full LFW or ArcFace metrics are claimed in this draft.',21,True,TEAL)
    s=base('What the study can and cannot establish','Conclusion','The pilot indicates blur and severe resolution are important. Full results are checkpoint-specific, not general evidence for real attendance. Student participation requires informed consent and institutional approval where appropriate; provide a non-biometric alternative.');card(s,.65,1.85,5.9,3.65,'What we evaluate','Controlled quality changes\nClosed-set rank-1 and pair verification\nDetection and embedding sensitivity\nReproducible notebook pipeline');card(s,6.78,1.85,5.9,3.65,'What remains outside scope','Real classroom distribution\nUnknown-person rejection\nTraining-data overlap and bias\nConsented student study / deployment');text(s,.75,6.05,11.8,.7,'Conclusion: benchmark robustness is not proof of safe attendance automation.',22,True,TEAL)
    s=base('References and reproducibility','References','All sources are cited in the paper and references.bib; experiment notebooks, data access scripts and results mapping are in README.md. AI helped develop code and writing, not model scoring.');text(s,.7,1.86,11.9,4.8,'Schroff, Kalenichenko & Philbin. FaceNet. CVPR, 2015.\nDeng et al. ArcFace. CVPR, 2019.\nHuang et al. Labeled Faces in the Wild. UMass, 2007.\nZhang et al. MTCNN. IEEE Signal Processing Letters, 2016.\nSzegedy et al. Inception-v4 / Inception-ResNet. AAAI, 2017.\nCao et al. VGGFace2. IEEE FG, 2018.\nSoftware: facenet-pytorch, Sandberg FaceNet, InsightFace, scikit-learn.',20);text(s,.75,6.36,11.8,.45,'Generative AI assisted code and drafting; no LLM produced model predictions.',16,False,GRAY)
    dest=root/'documentation/Presentation.pptx';r.save(dest);return dest

def build(root):
    root=Path(root);data=collect(root);fig=make_figures(root,data);paper=write_paper(root,data,fig);deck=make_slides(root,data,fig)
    # PDF export via LibreOffice, installed by the Colab master notebook.
    if shutil.which('libreoffice'):
        for p in [paper,deck]:subprocess.run(['libreoffice','-env:UserInstallation=file:///tmp/face_project_lo','--headless','--convert-to','pdf','--outdir',str(p.parent),str(p)],check=True)
    else:print('LibreOffice missing; export PDFs manually or install it.')
    print('FULL RESULTS' if data else 'DRAFT: only the reported pilot is available',paper,deck)
if __name__=='__main__':
    ap=argparse.ArgumentParser();ap.add_argument('--root',default='.');a=ap.parse_args();build(a.root)
