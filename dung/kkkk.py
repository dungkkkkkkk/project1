# ======================================
# 1. Cài thư viện
# ======================================


import time
import torch
from torch import nn, optim
from torchvision import datasets, transforms
from torch.utils.data import DataLoader
import os
from roboflow import Roboflow

# ======================================
# 2. Load dataset từ Roboflow
# ======================================
rf = Roboflow(api_key="eofwCoUN2bjOgkgYsEgs")
project = rf.workspace("wanglin-ufven").project("flower-classification-gcu9b")
version = project.version(1)
dataset = version.download("folder")

# ======================================
# 3. Transform dữ liệu
# Resize xuống 128x128 để:
# - CNN chạy nhanh hơn
# - MLP không bị input quá lớn
# - Batch size có thể tăng
# ======================================
train_transform = transforms.Compose([
    transforms.Resize((128, 128)),
    transforms.RandomRotation(20),              # Xoay ngẫu nhiên ±20 độ
    transforms.RandomHorizontalFlip(),          # Lật ngang ngẫu nhiên
    transforms.ColorJitter(0.2, 0.2, 0.2),      # Thay đổi màu sắc
    transforms.ToTensor(),
])

val_transform = transforms.Compose([
    transforms.Resize((128, 128)),
    transforms.ToTensor(),
])

train_dir = os.path.join(dataset.location, 'train')
val_dir = os.path.join(dataset.location, 'valid')

train_data = datasets.ImageFolder(train_dir, transform=train_transform)
val_data = datasets.ImageFolder(val_dir, transform=val_transform)

# Batch size tăng lên 128 để train nhanh hơn
train_loader = DataLoader(train_data, batch_size=128, shuffle=True, num_workers=4, pin_memory=True)
val_loader = DataLoader(val_data, batch_size=128, num_workers=4, pin_memory=True)

num_classes = len(train_data.classes)
device = torch.device('cuda' if torch.cuda.is_available() else 'cpu')

# ======================================
# 4. Định nghĩa model
# ======================================
class MLP(nn.Module):
    def __init__(self, img_size=128, num_classes=10):
        super(MLP, self).__init__()
        self.flatten = nn.Flatten()
        input_features = img_size * img_size * 3
        self.fc1 = nn.Linear(input_features, 512)
        self.fc2 = nn.Linear(512, 256)
        self.fc3 = nn.Linear(256, num_classes)

    def forward(self, x):
        x = self.flatten(x)
        x = torch.relu(self.fc1(x))
        x = torch.relu(self.fc2(x))
        return self.fc3(x)

class CNN(nn.Module):
    def __init__(self, num_classes=10):
        super(CNN, self).__init__()
        self.conv1 = nn.Conv2d(3, 32, kernel_size=3, padding=1)
        self.pool1 = nn.MaxPool2d(2, 2)
        self.conv2 = nn.Conv2d(32, 64, kernel_size=3, padding=1)
        self.pool2 = nn.MaxPool2d(2, 2)
        self.conv3 = nn.Conv2d(64, 128, kernel_size=3, padding=1)
        self.pool3 = nn.AdaptiveAvgPool2d((4, 4))
        self.flatten = nn.Flatten()
        self.fc1 = nn.Linear(128*4*4, 128)
        self.fc2 = nn.Linear(128, num_classes)

    def forward(self, x):
        x = torch.relu(self.conv1(x))
        x = self.pool1(x)
        x = torch.relu(self.conv2(x))
        x = self.pool2(x)
        x = torch.relu(self.conv3(x))
        x = self.pool3(x)
        x = self.flatten(x)
        x = torch.relu(self.fc1(x))
        return self.fc2(x)

# ======================================
# 5. Hàm huấn luyện
# ======================================
def train_model(model, train_loader, val_loader, epochs=30, name="Model"):
    model = model.to(device)
    criterion = nn.CrossEntropyLoss()
    optimizer = optim.AdamW(model.parameters(), lr=0.0005)  # AdamW giúp regularization tốt hơn

    best_val_loss = float('inf')
    patience, trigger_times = 5, 0  # Early stopping

    for epoch in range(epochs):
        start_time = time.time()

        # Training
        model.train()
        total_loss, correct = 0, 0
        for inputs, labels in train_loader:
            inputs, labels = inputs.to(device, non_blocking=True), labels.to(device, non_blocking=True)
            optimizer.zero_grad()
            outputs = model(inputs)
            loss = criterion(outputs, labels)
            loss.backward()
            optimizer.step()
            total_loss += loss.item()
            correct += (outputs.argmax(1) == labels).sum().item()

        train_loss = total_loss / len(train_loader)
        train_acc = correct / len(train_loader.dataset)

        # Validation
        model.eval()
        val_loss_total, val_correct = 0, 0
        with torch.no_grad():
            for inputs, labels in val_loader:
                inputs, labels = inputs.to(device, non_blocking=True), labels.to(device, non_blocking=True)
                outputs = model(inputs)
                loss = criterion(outputs, labels)
                val_loss_total += loss.item()
                val_correct += (outputs.argmax(1) == labels).sum().item()

        val_loss = val_loss_total / len(val_loader)
        val_acc = val_correct / len(val_loader.dataset)
        epoch_time = time.time() - start_time

        print(f"[{name}] Epoch {epoch+1}/{epochs} | Time: {epoch_time:.2f}s | "
              f"Train Loss: {train_loss:.4f} | Val Loss: {val_loss:.4f} | "
              f"Train Acc: {train_acc:.4f} | Val Acc: {val_acc:.4f}")

        # Early stopping
        if val_loss < best_val_loss:
            best_val_loss = val_loss
            trigger_times = 0
            torch.save(model.state_dict(), f"{name}_best.pth")
        else:
            trigger_times += 1
            if trigger_times >= patience:
                print(f"Early stopping at epoch {epoch+1}")
                break

# ======================================
# 6. Chạy huấn luyện
# ======================================
train_model(CNN(num_classes=num_classes), train_loader, val_loader, epochs=30, name="CNN")
train_model(MLP(img_size=128, num_classes=num_classes), train_loader, val_loader, epochs=30, name="MLP")
