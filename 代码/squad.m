function I=squad(x,y)
% 复合 Simpson 求积公式
% 输入：x - 被积函数自变量等距节点向量(区间数必须为偶数)，
%       y - 被积函数在节点处的函数值向量
% 输出：I - 定积分近似值
N=length(x); m=length(y);
if N~=m, error('x 和 y 的长度必须相同'); end
if mod(N-1,2)~=0, error('squad: 区间数必须为偶数'); end
h=(x(N)-x(1))/(N-1);
I=h/3*(y(1)+4*sum(y(2:2:N-1))+2*sum(y(3:2:N-2))+y(N));
end
