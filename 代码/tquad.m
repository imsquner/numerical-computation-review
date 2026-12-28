function I=tquad(x,y)
% 复合梯形求积公式
% 输入：x - 被积函数自变量等距节点向量，y - 被积函数在节点处的函数值向量
% 输出：I - 定积分近似值
n=length(x); m=length(y);
if n~=m, error('x 和 y 的长度必须相同'); end
h=(x(n)-x(1))/(n-1);
I=h/2*(y(1)+2*sum(y(2:n-1))+y(n));
end
