#include <iostream>
using namespace std;

struct Node {
    int data;
    Node* next;
    Node(int val) : data(val), next(nullptr) {}
};

class LinkedList {
private:
    Node* head;

public:
    LinkedList() : head(nullptr) {}

    void push_front(int val) {
        Node* node = new Node(val);
        node->next = head;
        head = node;
    }

    void push_back(int val) {
        Node* node = new Node(val);
        if (!head) {
            head = node;
            return;
        }
        Node* cur = head;
        while (cur->next) cur = cur->next;
        cur->next = node;
    }

    void remove(int val) {
        if (!head) return;
        if (head->data == val) {
            Node* tmp = head;
            head = head->next;
            delete tmp;
            return;
        }
        Node* cur = head;
        while (cur->next && cur->next->data != val) cur = cur->next;
        if (cur->next) {
            Node* tmp = cur->next;
            cur->next = cur->next->next;
            delete tmp;
        }
    }

    bool contains(int val) {
        Node* cur = head;
        while (cur) {
            if (cur->data == val) return true;
            cur = cur->next;
        }
        return false;
    }

    void print() {
        Node* cur = head;
        while (cur) {
            cout << cur->data;
            if (cur->next) cout << " -> ";
            cur = cur->next;
        }
        cout << endl;
    }

    ~LinkedList() {
        while (head) {
            Node* tmp = head;
            head = head->next;
            delete tmp;
        }
    }
};

int main() {
    LinkedList list;

    list.push_back(1);
    list.push_back(2);
    list.push_back(3);
    list.push_front(0);

    list.print();

    list.remove(2);
    list.print();

    cout << boolalpha;
    cout << "contains 3: " << list.contains(3) << endl;
    cout << "contains 2: " << list.contains(2) << endl;

    return 0;
}
