# BP_SP3i_WKNDR_EXT 스태틱 메쉬 컴포넌트에서
# MT_EXT_MatteEmbo_KTH048_BKL1 -> MT_EXT_MatteEmbo_KTH048_BKL 교체
#
# 실행: 언리얼 메뉴 Tools > Execute Python Script... 에서 이 파일 선택
#       (또는 Output Log 입력창을 Python으로 바꾸고 py "경로" 입력)
# 1) DRY_RUN = True 로 먼저 실행 -> 바꿀 대상 목록만 출력
# 2) 목록 확인 후 DRY_RUN = False 로 다시 실행 -> 교체 + 컴파일 (저장 안 함)
# 되돌리기: Ctrl+Z 한 번 (트랜잭션 이름: Replace_MatteEmbo_BKL1_to_BKL)

import unreal

DRY_RUN = True
BP_NAME = "BP_SP3i_WKNDR_EXT"
OLD_NAME = "MT_EXT_MatteEmbo_KTH048_BKL1"
NEW_NAME = "MT_EXT_MatteEmbo_KTH048_BKL"
# 컴포넌트 오버라이드뿐 아니라 스태틱 메쉬 에셋 기본 슬롯에 BKL1이 들어간 것도 바꿀지
FIX_MESH_ASSET_SLOTS = True

EAL = unreal.EditorAssetLibrary


def find_assets(name):
    out = []
    for p in EAL.list_assets("/Game", recursive=True, include_folder=False):
        if p.split("/")[-1].split(".")[0] == name:
            out.append(p)
    return out


def load_one(name):
    hits = find_assets(name)
    if len(hits) != 1:
        raise RuntimeError("%s: found %d -> %s" % (name, len(hits), hits))
    return EAL.load_asset(hits[0]), hits[0]


bp, bp_path = load_one(BP_NAME)
old_mat, old_path = load_one(OLD_NAME)
new_mat, new_path = load_one(NEW_NAME)
print("BP  :", bp_path)
print("OLD :", old_path)
print("NEW :", new_path)

sds = unreal.get_engine_subsystem(unreal.SubobjectDataSubsystem)
lib = unreal.SubobjectDataBlueprintFunctionLibrary
seen = {}
for h in sds.k2_gather_subobject_data_for_blueprint(bp):
    obj = lib.get_object(lib.get_data(h))
    if isinstance(obj, unreal.StaticMeshComponent):
        seen[obj.get_name()] = obj

comp_hits = []   # (component, slot index)
asset_hits = {}  # mesh path -> (mesh, [slot index])
for cname in sorted(seen):
    comp = seen[cname]
    ovr = list(comp.get_editor_property("override_materials") or [])
    for i, m in enumerate(ovr):
        if m == old_mat:
            comp_hits.append((comp, i))
    mesh = comp.get_editor_property("static_mesh")
    if mesh:
        for i, sm in enumerate(mesh.get_editor_property("static_materials")):
            if sm.get_editor_property("material_interface") == old_mat:
                ovr_i = ovr[i] if i < len(ovr) else None
                asset_hits.setdefault(mesh.get_path_name(), (mesh, set()))[1].add(i)
                if ovr_i is None:
                    print("  [asset slot] %s slot %d (mesh %s)" % (cname.replace("_GEN_VARIABLE", ""), i, mesh.get_name()))

for comp, i in comp_hits:
    print("  [override]   %s slot %d" % (comp.get_name().replace("_GEN_VARIABLE", ""), i))
print("components scanned: %d, override hits: %d, mesh assets with BKL1 slot: %d"
      % (len(seen), len(comp_hits), len(asset_hits)))

if DRY_RUN:
    print("DRY_RUN = True -> nothing changed")
elif not comp_hits and not (FIX_MESH_ASSET_SLOTS and asset_hits):
    print("no target -> nothing changed")
else:
    with unreal.ScopedEditorTransaction("Replace_MatteEmbo_BKL1_to_BKL"):
        for comp, i in comp_hits:
            comp.modify()
            ovr = list(comp.get_editor_property("override_materials"))
            ovr[i] = new_mat
            comp.set_editor_property("override_materials", ovr)
        if FIX_MESH_ASSET_SLOTS:
            for path, (mesh, idxs) in asset_hits.items():
                mesh.modify()
                mats = list(mesh.get_editor_property("static_materials"))
                for i in idxs:
                    mats[i].set_editor_property("material_interface", new_mat)
                mesh.set_editor_property("static_materials", mats)
    unreal.BlueprintEditorLibrary.compile_blueprint(bp)
    print("replaced: overrides %d, mesh assets %d -> compiled, NOT saved"
          % (len(comp_hits), len(asset_hits) if FIX_MESH_ASSET_SLOTS else 0))
