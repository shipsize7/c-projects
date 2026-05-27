# Python 第一课 —— 跟你学过的C对比

# 1. 不用 #include，不用 main()
print("Hello, Python!")              # C: printf("Hello\n");

# 2. 变量不需要声明类型
name = "小明"                         # C: char name[] = "小明";
age = 20                              # C: int age = 20;
score = 92.5                          # C: float score = 92.5;
print(name, "今年", age, "岁, 成绩", score)

# 3. 列表 —— C的数组加强版
scores = [92, 88, 95, 78, 90]        # C: int scores[] = {92, 88, 95, 78, 90};
print("最高分:", max(scores))
print("平均分:", sum(scores) / len(scores))

# 4. 循环 —— 不用管那个 i++
for i, s in enumerate(scores):        # C: for(int i=0; i<5; i++)
    print(f"  第{i+1}个: {s}分")

# 5. 函数 —— def 就是 C 的函数
def 评级(分数):                        # C: char* 评级(int 分数)
    if 分数 >= 90:
        return "优秀"
    elif 分数 >= 80:
        return "良好"
    else:
        return "加油"

print(f"{name}的评级: {评级(score)}")
