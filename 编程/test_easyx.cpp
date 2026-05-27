#include<iostream>
#include<string>
using namespace std;
class student{
    private:
    string classname;
    int english,math;
    public:
    void setData(string c,int e,int m){
        classname=c;
        english=e;
        math=m;
    }
    double getAvg(){
        return(english+math)/2;
    }
    void show(){
        cout<<"classname:"<<classname<<endl;
        cout<<"english:"<<english<<endl;
        cout<<"math:"<<math<<endl;
        cout<<"average:"<<getAvg()<<endl;
    }

};
int main(){
    student s;
    s.setData("class1",90,80);
    s.show();
    return 0;
}