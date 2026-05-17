"""
DineWise 온톨로지 샘플 구현
참고: https://data-analysis-hagrid.tistory.com/165

owlready2로 레스토랑 도메인 온톨로지를 프로그래밍 방식으로 구축하고
추론(reasoning)을 통해 자동 분류를 시연합니다.
"""

from owlready2 import (
    get_ontology,
    Thing,
    ObjectProperty,
    DataProperty,
    FunctionalProperty,
    AllDisjoint,
    OneOf,
    sync_reasoner_hermit,
    default_world,
)


# ─────────────────────────────────────────────
# 1. 온톨로지 생성
# ─────────────────────────────────────────────
ONTO_IRI = "http://example.org/dinewise#"
onto = get_ontology(ONTO_IRI)


# ─────────────────────────────────────────────
# 2. 기본 클래스 + 프로퍼티 정의 (순서 중요)
# ─────────────────────────────────────────────
with onto:

    # ── 기본 클래스 ───────────────────────────
    class Restaurant(Thing):
        pass

    class Dish(Thing):
        pass

    class Ingredient(Thing):
        pass

    # OWA 해결책: MeatIngredient와 PlantIngredient를 명시적으로 분리
    # → 추론기가 "Plant이면 Meat이 아님"을 확실히 알 수 있음
    class MeatIngredient(Ingredient):
        """육류 재료"""
        pass

    class PlantIngredient(Ingredient):
        """식물성 재료"""
        pass

    # ── 프로퍼티 (클래스보다 먼저 선언해야 equivalent_to에서 사용 가능) ──
    class servesDish(ObjectProperty):
        domain = [Restaurant]
        range  = [Dish]

    class hasIngredient(ObjectProperty):
        domain = [Dish]
        range  = [Ingredient]

    class hasName(DataProperty, FunctionalProperty):
        range = [str]

    class hasLocation(DataProperty, FunctionalProperty):
        range = [str]

    class hasDescription(DataProperty, FunctionalProperty):
        range = [str]

    class hasPrice(DataProperty, FunctionalProperty):
        range = [float]

    # ── VegetarianDish: 모든 재료가 PlantIngredient인 요리 ──
    # PlantIngredient ⊓ MeatIngredient = ∅ (Disjoint) 이므로
    # hasIngredient.only(PlantIngredient) → 육류 포함 불가 → 채식
    class VegetarianDish(Dish):
        """모든 재료가 PlantIngredient인 요리 (추론기가 자동 분류)"""
        equivalent_to = [
            Dish & hasIngredient.only(PlantIngredient)
        ]

    # 클래스 간 분리(Disjoint) 선언
    AllDisjoint([Restaurant, Dish, Ingredient])
    AllDisjoint([PlantIngredient, MeatIngredient])


# ─────────────────────────────────────────────
# 3. 샘플 데이터(Individual) 추가
# ─────────────────────────────────────────────
with onto:

    # ── 재료 ──────────────────────────────────
    # 식물성 재료 (PlantIngredient)
    tomato     = PlantIngredient("Tomato");     tomato.hasName     = "토마토"
    mozzarella = PlantIngredient("Mozzarella"); mozzarella.hasName = "모짜렐라"
    basil      = PlantIngredient("Basil");      basil.hasName      = "바질"
    pasta_ing  = PlantIngredient("PastaBase");  pasta_ing.hasName  = "파스타 면"
    olive_oil  = PlantIngredient("OliveOil");   olive_oil.hasName  = "올리브오일"
    mushroom   = PlantIngredient("Mushroom");   mushroom.hasName   = "버섯"
    spinach    = PlantIngredient("Spinach");    spinach.hasName    = "시금치"

    # 육류 재료 (MeatIngredient → 이 재료를 쓰면 채식 아님)
    pepperoni = MeatIngredient("Pepperoni"); pepperoni.hasName = "페퍼로니"
    chicken   = MeatIngredient("Chicken");   chicken.hasName   = "닭고기"
    bacon     = MeatIngredient("Bacon");     bacon.hasName     = "베이컨"

    # ── 요리 ──────────────────────────────────
    # 클로저 공리(closure axiom): hasIngredient.only(OneOf([...]))
    # OWL Open World Assumption 해결책 — "이 목록이 재료의 전부"임을 명시
    margherita = Dish("MargheritaPizza")
    margherita.hasName        = "마르게리타 피자"
    margherita.hasDescription = "토마토·모짜렐라·바질의 클래식 조합"
    margherita.hasPrice       = 15000.0
    margherita.hasIngredient  = [tomato, mozzarella, basil]
    margherita.is_a.append(hasIngredient.only(OneOf([tomato, mozzarella, basil])))

    mushroom_pasta = Dish("MushroomPasta")
    mushroom_pasta.hasName        = "버섯 크림 파스타"
    mushroom_pasta.hasDescription = "신선한 버섯과 올리브오일 파스타"
    mushroom_pasta.hasPrice       = 13000.0
    mushroom_pasta.hasIngredient  = [pasta_ing, mushroom, olive_oil, spinach]
    mushroom_pasta.is_a.append(hasIngredient.only(OneOf([pasta_ing, mushroom, olive_oil, spinach])))

    pepperoni_pizza = Dish("PepperoniPizza")
    pepperoni_pizza.hasName        = "페퍼로니 피자"
    pepperoni_pizza.hasDescription = "페퍼로니 듬뿍 피자"
    pepperoni_pizza.hasPrice       = 17000.0
    pepperoni_pizza.hasIngredient  = [tomato, mozzarella, pepperoni]
    pepperoni_pizza.is_a.append(hasIngredient.only(OneOf([tomato, mozzarella, pepperoni])))

    chicken_pasta = Dish("ChickenPasta")
    chicken_pasta.hasName        = "치킨 파스타"
    chicken_pasta.hasDescription = "닭고기와 베이컨 파스타"
    chicken_pasta.hasPrice       = 14000.0
    chicken_pasta.hasIngredient  = [pasta_ing, chicken, bacon, olive_oil]
    chicken_pasta.is_a.append(hasIngredient.only(OneOf([pasta_ing, chicken, bacon, olive_oil])))

    # ── 레스토랑 ──────────────────────────────
    bistro = Restaurant("PythonBistro")
    bistro.hasName     = "파이썬 비스트로"
    bistro.hasLocation = "서울 강남구"
    bistro.servesDish  = [margherita, pepperoni_pizza, mushroom_pasta]

    owl_kitchen = Restaurant("OwlKitchen")
    owl_kitchen.hasName     = "아울 키친"
    owl_kitchen.hasLocation = "서울 마포구"
    owl_kitchen.servesDish  = [chicken_pasta, mushroom_pasta, margherita]


# ─────────────────────────────────────────────
# 4. 추론 전 상태 확인
# ─────────────────────────────────────────────
def is_vegetarian(dish) -> bool:
    return VegetarianDish in dish.is_a or isinstance(dish, VegetarianDish)


print("=" * 55)
print("  [추론 전] 전체 요리 목록")
print("=" * 55)
for dish in Dish.instances():
    label = "채식" if is_vegetarian(dish) else "비채식"
    print(f"  [{label}] {dish.hasName}  ({dish.hasPrice:,.0f}원)")

print()
print(f"  추론 전 VegetarianDish 인스턴스: "
      f"{[d.name for d in VegetarianDish.instances()]}")


# ─────────────────────────────────────────────
# 5. 추론기(Reasoner) 실행
# ─────────────────────────────────────────────
print()
print("  추론기(HermiT) 실행 중...")
reasoner_ok = False
try:
    with onto:
        sync_reasoner_hermit(infer_property_values=True, debug=0)
    reasoner_ok = True
    print("  추론 완료! (HermiT 자동 분류)")
except Exception as e:
    print(f"  [경고] Pellet 실패: {e}")
    print("  → 수동으로 채식 여부를 판별합니다.")
    _meat_ids = {pepperoni, chicken, bacon}
    for dish in list(Dish.instances()):
        if not set(dish.hasIngredient).intersection(_meat_ids):
            if VegetarianDish not in dish.is_a:
                dish.is_a.append(VegetarianDish)


# ─────────────────────────────────────────────
# 6. 추론 결과 조회
# ─────────────────────────────────────────────
print()
print("=" * 55)
print("  [추론 후] 채식 요리 목록 (자동 분류)")
print("=" * 55)
for d in VegetarianDish.instances():
    ings = ", ".join(i.hasName for i in d.hasIngredient if i.hasName)
    print(f"  - {d.hasName}  |  재료: {ings}  |  {d.hasPrice:,.0f}원")

print()
print("=" * 55)
print("  [전체 요리] 채식 여부 포함")
print("=" * 55)
for dish in Dish.instances():
    label = "채식  " if is_vegetarian(dish) else "비채식"
    ings = ", ".join(i.hasName for i in dish.hasIngredient if i.hasName)
    print(f"  [{label}] {dish.hasName}  ({dish.hasPrice:,.0f}원)")
    print(f"           재료: {ings}")

print()
print("=" * 55)
print("  [레스토랑별 채식 메뉴]")
print("=" * 55)
for resto in Restaurant.instances():
    veg_menu = [d.hasName for d in resto.servesDish if is_vegetarian(d)]
    non_veg  = [d.hasName for d in resto.servesDish if not is_vegetarian(d)]
    print(f"  {resto.hasName} ({resto.hasLocation})")
    print(f"    채식: {', '.join(veg_menu) if veg_menu else '없음'}")
    print(f"    비채식: {', '.join(non_veg) if non_veg else '없음'}")


# ─────────────────────────────────────────────
# 7. SPARQL 쿼리
# ─────────────────────────────────────────────
print()
print("=" * 55)
print("  [SPARQL] 가격 15,000원 이하 요리")
print("=" * 55)
graph = default_world.as_rdflib_graph()
sparql = """
PREFIX onto: <http://example.org/dinewise#>
SELECT ?name ?price WHERE {
    ?dish a onto:Dish .
    ?dish onto:hasName ?name .
    ?dish onto:hasPrice ?price .
    FILTER (?price <= 15000)
}
ORDER BY ?price
"""
results = list(graph.query(sparql))
if results:
    for row in results:
        print(f"  - {str(row.name)}  ({float(row.price):,.0f}원)")
else:
    print("  결과 없음")


# ─────────────────────────────────────────────
# 8. OWL 파일 저장
# ─────────────────────────────────────────────
output_path = "dinewise.owl"
onto.save(file=output_path, format="rdfxml")
print()
print(f"  온톨로지 저장 완료: {output_path}")
print("=" * 55)
